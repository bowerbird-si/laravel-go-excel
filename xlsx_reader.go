package excel

import (
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"iter"
	"math"
	"path"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"time"
)

// XLSXReader streams an OOXML workbook like OpenSpout's XLSX Reader.
type XLSXReader struct {
	zip      *guardedZip
	options  XLSXReaderOptions
	sheets   []*XLSXSheet
	strings  []string
	formats  []string
	date1904 bool
	closer   io.Closer
	closed   atomic.Bool
	cellMu   sync.Mutex
	cells    int
}

// XLSXSheet exposes OpenSpout-style worksheet metadata and streaming rows.
type XLSXSheet struct {
	reader          *XLSXReader
	name, part      string
	index           int
	visible, active bool
	cells           int // Largest prefix charged for this sheet. Protected by reader.cellMu.
}

// OpenXLSXFile opens a regular file for OpenSpout-style XLSX streaming.
func OpenXLSXFile(path string, options ...XLSXReaderOptions) (*XLSXReader, error) {
	return openXLSXFile(path, false, options)
}

// OpenXLSXFileNoFollow opens an XLSX upload and rejects a symlink at path.
func OpenXLSXFileNoFollow(path string, options ...XLSXReaderOptions) (*XLSXReader, error) {
	return openXLSXFile(path, true, options)
}

func openXLSXFile(path string, noFollow bool, options []XLSXReaderOptions) (*XLSXReader, error) {
	f, err := openRegularFile(path, noFollow)
	if err != nil {
		return nil, err
	}
	info, err := f.Stat()
	if err != nil {
		f.Close()
		return nil, err
	}
	reader, err := NewXLSXReader(f, info.Size(), options...)
	if err != nil {
		f.Close()
		return nil, err
	}
	reader.closer = f
	return reader, nil
}

// NewXLSXReader opens an OOXML workbook from a ReaderAt. The caller owns r.
func NewXLSXReader(r io.ReaderAt, size int64, options ...XLSXReaderOptions) (*XLSXReader, error) {
	if len(options) > 1 {
		return nil, ErrInvalidOption
	}
	var opt XLSXReaderOptions
	if len(options) == 1 {
		opt = options[0]
	}
	if err := opt.Limits.Validate(); err != nil {
		return nil, err
	}
	opt.Limits = opt.Limits.withDefaults()
	z, err := openGuardedZip(r, size, opt.Limits)
	if err != nil {
		return nil, err
	}
	x := &XLSXReader{zip: z, options: opt}
	if err = x.readWorkbook(); err != nil {
		return nil, err
	}
	return x, nil
}

// Sheets returns the worksheets in workbook order, like OpenSpout Reader::getSheetIterator.
func (r *XLSXReader) Sheets() []*XLSXSheet { return append([]*XLSXSheet(nil), r.sheets...) }

// Date1904 reports whether workbook serial dates use the 1904 epoch.
func (r *XLSXReader) Date1904() bool { return r.date1904 }

// Close closes any owned backing file, like OpenSpout Reader::close.
func (r *XLSXReader) Close() error {
	if r == nil || r.closed.Swap(true) || r.closer == nil {
		return nil
	}
	return r.closer.Close()
}

// Name returns the tab name, like OpenSpout Sheet::getName.
func (s *XLSXSheet) Name() string { return s.name }

// Index returns the one-based tab position, like OpenSpout Sheet::getIndex with Go API indexing.
func (s *XLSXSheet) Index() int { return s.index }

// IsVisible reports whether the tab is visible, like OpenSpout Sheet::isVisible.
func (s *XLSXSheet) IsVisible() bool { return s.visible }

// IsActive reports whether the tab is active, like OpenSpout Sheet::isActive.
func (s *XLSXSheet) IsActive() bool { return s.active }

func (r *XLSXReader) walk(part, root string, visit func(xml.Token, int) error) error {
	data, err := r.zip.open(part)
	if err != nil {
		return err
	}
	defer data.Close()
	err = newXMLGuard(data, r.options.Limits).walk(root, visit)
	if err != nil {
		return fmt.Errorf("XLSX %s: %w", part, err)
	}
	return nil
}

type partRelationship struct{ id, kind, target string }

func (r *XLSXReader) relationships(rels, base string) ([]partRelationship, error) {
	var result []partRelationship
	seen := make(map[string]bool)
	err := r.walk(rels, "Relationships", func(tok xml.Token, depth int) error {
		el, ok := tok.(xml.StartElement)
		if !ok || depth != 2 || el.Name.Local != "Relationship" {
			return nil
		}
		id := attr(el, "Id")
		if id == "" || seen[id] {
			return fmt.Errorf("%w: missing or repeated relationship ID", ErrInvalidArchive)
		}
		seen[id] = true
		if len(seen) > r.options.Limits.MaxZipEntries {
			return ErrLimitExceeded
		}
		if mode := attr(el, "TargetMode"); mode != "" && mode != "Internal" {
			return fmt.Errorf("%w: external XML part target", ErrInvalidArchive)
		}
		target, err := resolveRelationshipTarget(base, attr(el, "Target"))
		if err != nil {
			return err
		}
		kind := path.Base(attr(el, "Type"))
		result = append(result, partRelationship{id, kind, target})
		return nil
	})
	return result, err
}

// A single leading slash in an OPC relationship URI refers to the package
// root. Resolve it in the ZIP namespace, never as a filesystem absolute path.
func resolveRelationshipTarget(base, target string) (string, error) {
	if strings.HasPrefix(target, "/") {
		return archivePath(strings.TrimPrefix(target, "/"))
	}
	clean, err := archivePath(target)
	if err != nil {
		return "", err
	}
	return path.Join(base, clean), nil
}

func (r *XLSXReader) readWorkbook() error {
	root, err := r.relationships("_rels/.rels", ".")
	if err != nil {
		return err
	}
	var workbook string
	for _, rel := range root {
		if rel.kind == "officeDocument" {
			if workbook != "" {
				return ErrInvalidArchive
			}
			workbook = rel.target
		}
	}
	if workbook == "" {
		return fmt.Errorf("%w: missing workbook relationship", ErrInvalidArchive)
	}
	base := path.Dir(workbook)
	rels, err := r.relationships(path.Join(base, "_rels", path.Base(workbook)+".rels"), base)
	if err != nil {
		return err
	}
	targets := make(map[string]partRelationship)
	var styles, shared string
	for _, rel := range rels {
		targets[rel.id] = rel
		switch rel.kind {
		case "styles":
			styles = rel.target
		case "sharedStrings":
			shared = rel.target
		}
	}
	active := 0
	haveView := false
	inSheets := false
	names := make(map[string]bool)
	seenParts := make(map[string]bool)
	err = r.walk(workbook, "workbook", func(tok xml.Token, depth int) error {
		switch el := tok.(type) {
		case xml.EndElement:
			if depth == 2 && el.Name.Local == "sheets" {
				inSheets = false
			}
		case xml.StartElement:
			switch {
			case depth == 2 && el.Name.Local == "workbookPr":
				r.date1904 = xmlBool(attr(el, "date1904"))
			case depth == 3 && el.Name.Local == "workbookView" && !haveView:
				active, _ = strconv.Atoi(attr(el, "activeTab"))
				haveView = true
			case depth == 2 && el.Name.Local == "sheets":
				inSheets = true
			case depth == 3 && inSheets && el.Name.Local == "sheet":
				if len(r.sheets) >= r.options.Limits.MaxSheets {
					return ErrLimitExceeded
				}
				name := decodeOOXMLText(attr(el, "name"))
				if err := ValidateSheetName(name); err != nil {
					return err
				}
				key := strings.ToLower(name)
				if names[key] {
					return ErrInvalidSheetName
				}
				names[key] = true
				target, ok := targets[attr(el, "id")]
				targetKey := strings.ToLower(target.target)
				if !ok || target.kind != "worksheet" || r.zip.files[targetKey] == nil {
					return fmt.Errorf("%w: invalid worksheet relationship for %q", ErrInvalidArchive, name)
				}
				if seenParts[targetKey] {
					return fmt.Errorf("%w: duplicate worksheet target %q", ErrInvalidArchive, target.target)
				}
				seenParts[targetKey] = true
				state := attr(el, "state")
				r.sheets = append(r.sheets, &XLSXSheet{reader: r, name: name, part: target.target, index: len(r.sheets) + 1, visible: state != "hidden" && state != "veryHidden"})
			}
		}
		return nil
	})
	if err != nil {
		return err
	}
	if len(r.sheets) == 0 {
		return fmt.Errorf("%w: workbook contains no sheets", ErrInvalidArchive)
	}
	if active < 0 || active >= len(r.sheets) {
		active = 0
	}
	r.sheets[active].active = true
	if styles != "" {
		if err := r.readFormats(styles); err != nil {
			return err
		}
	}
	if shared != "" {
		return r.readSharedStrings(shared)
	}
	return nil
}

func (r *XLSXReader) readFormats(part string) error {
	custom := make(map[int]string)
	var ids []int
	section := ""
	err := r.walk(part, "styleSheet", func(tok xml.Token, depth int) error {
		switch el := tok.(type) {
		case xml.StartElement:
			if depth == 2 {
				section = el.Name.Local
			}
			if depth != 3 {
				return nil
			}
			id, _ := strconv.Atoi(attr(el, "numFmtId"))
			switch {
			case section == "numFmts" && el.Name.Local == "numFmt":
				if _, exists := custom[id]; exists {
					return fmt.Errorf("%w: duplicate numFmtId %d", ErrInvalidArchive, id)
				}
				if len(custom)+len(ids) >= r.options.Limits.MaxStyles {
					return ErrLimitExceeded
				}
				format := decodeOOXMLText(attr(el, "formatCode"))
				if !validNumberFormat(format) {
					return fmt.Errorf("%w: oversized number format", ErrInvalidArchive)
				}
				if !isDateFormat(format) {
					format = ""
				}
				custom[id] = format
			case section == "cellXfs" && el.Name.Local == "xf":
				if len(custom)+len(ids) >= r.options.Limits.MaxStyles {
					return ErrLimitExceeded
				}
				ids = append(ids, id)
			}
		case xml.EndElement:
			if depth == 2 {
				section = ""
			}
		}
		return nil
	})
	if err != nil {
		return err
	}
	for _, id := range ids {
		format := builtinDateFormats[id]
		if customFormat, ok := custom[id]; ok {
			format = customFormat
		}
		r.formats = append(r.formats, format)
	}
	return nil
}

func (r *XLSXReader) readSharedStrings(part string) error {
	var builder strings.Builder
	var total int64
	inString := false
	rich := false
	textDepth := 0
	return r.walk(part, "sst", func(tok xml.Token, depth int) error {
		switch el := tok.(type) {
		case xml.StartElement:
			switch {
			case depth == 2 && el.Name.Local == "si":
				if len(r.strings) >= r.options.Limits.MaxSharedStrings {
					return ErrLimitExceeded
				}
				inString = true
			case inString && depth == 3 && el.Name.Local == "r":
				rich = true
			case inString && el.Name.Local == "t" && (depth == 3 || depth == 4 && rich):
				textDepth = depth
			}
		case xml.CharData:
			if textDepth != 0 && depth == textDepth {
				return appendCellText(&builder, el, r.options.Limits.MaxCellBytes)
			}
		case xml.EndElement:
			if depth == textDepth {
				textDepth = 0
			}
			if depth == 3 {
				rich = false
			}
			if depth == 2 && inString {
				value := decodeOOXMLText(builder.String())
				if int64(len(value)) > r.options.Limits.MaxSharedStringsBytes-total {
					return ErrLimitExceeded
				}
				total += int64(len(value))
				r.strings = append(r.strings, value)
				builder.Reset()
				inString = false
			}
		}
		return nil
	})
}

func appendCellText(b *strings.Builder, text []byte, maxBytes int) error {
	if len(text) > maxBytes-b.Len() {
		return fmt.Errorf("%w: %w: cell text size", ErrUnsafeXML, ErrLimitExceeded)
	}
	b.Write(text)
	return nil
}

var errStopReading = errors.New("stop reading worksheet")

// ColumnWidths returns declared column widths, like OpenSpout Sheet::getColumnWidths.
// Errors while reading the sheet are reported by Rows.
func (s *XLSXSheet) ColumnWidths() []ColumnWidth {
	if s.reader.closed.Load() {
		return nil
	}
	var result []ColumnWidth
	inCols := false
	err := s.reader.walk(s.part, "worksheet", func(tok xml.Token, depth int) error {
		switch el := tok.(type) {
		case xml.StartElement:
			if depth == 2 && el.Name.Local == "sheetData" {
				return errStopReading
			}
			if depth == 2 && el.Name.Local == "cols" {
				inCols = true
			}
			if depth == 3 && inCols && el.Name.Local == "col" {
				lo, e1 := strconv.Atoi(attr(el, "min"))
				hi, e2 := strconv.Atoi(attr(el, "max"))
				width, e3 := strconv.ParseFloat(attr(el, "width"), 64)
				if e1 == nil && e2 == nil && e3 == nil && lo >= 1 && hi >= lo && hi <= maxExcelColumns && width >= 0 && width <= 255 {
					result = append(result, ColumnWidth{Min: lo, Max: hi, Width: width})
				}
				if len(result) > maxExcelColumns {
					return ErrLimitExceeded
				}
			}
		case xml.EndElement:
			if depth == 2 && el.Name.Local == "cols" {
				inCols = false
			}
		}
		return nil
	})
	if err != nil && !errors.Is(err, errStopReading) {
		return nil
	}
	return result
}

// Rows streams worksheet rows, like OpenSpout Sheet::getRowIterator.
// Each iteration starts at the beginning of the worksheet.
func (s *XLSXSheet) Rows() iter.Seq2[IndexedRow, error] {
	return func(yield func(IndexedRow, error) bool) {
		if s == nil || s.reader == nil || s.reader.closed.Load() {
			yield(IndexedRow{}, ErrReaderNotOpened)
			return
		}
		state := worksheetRead{reader: s.reader, sheet: s, yield: yield}
		if err := s.reader.walk(s.part, "worksheet", state.visit); err != nil && !errors.Is(err, errStopReading) {
			yield(IndexedRow{}, err)
		}
	}
}

type worksheetRead struct {
	sheet                                                       *XLSXSheet
	cells                                                       int
	reader                                                      *XLSXReader
	yield                                                       func(IndexedRow, error) bool
	inData, inRow, inCell, inInline, rich, hasFormula, hasValue bool
	row                                                         Row
	rowIndex, lastIndex, col, textDepth                         int
	textKind, cellType                                          string
	styleIndex                                                  int
	value, formula, inline                                      strings.Builder
}

func (w *worksheetRead) visit(tok xml.Token, depth int) error {
	switch el := tok.(type) {
	case xml.StartElement:
		return w.start(el, depth)
	case xml.CharData:
		if w.textDepth == 0 || depth != w.textDepth {
			return nil
		}
		b := &w.value
		switch w.textKind {
		case "f":
			b = &w.formula
		case "t":
			b = &w.inline
		}
		return appendCellText(b, el, w.reader.options.Limits.MaxCellBytes)
	case xml.EndElement:
		if depth == w.textDepth {
			w.textDepth = 0
		}
		switch {
		case depth == 2 && el.Name.Local == "sheetData":
			w.inData = false
		case depth == 3 && w.inRow:
			return w.endRow()
		case depth == 4 && w.inCell:
			return w.endCell()
		case depth == 5 && el.Name.Local == "is":
			w.inInline = false
		case depth == 6 && el.Name.Local == "r":
			w.rich = false
		}
	}
	return nil
}

func (w *worksheetRead) start(el xml.StartElement, depth int) error {
	limits := w.reader.options.Limits
	switch {
	case depth == 2 && el.Name.Local == "sheetData":
		w.inData = true
	case depth == 3 && w.inData && el.Name.Local == "row":
		w.inRow = true
		w.rowIndex = w.lastIndex + 1
		if ref := attr(el, "r"); ref != "" {
			index, err := strconv.Atoi(ref)
			if err != nil || index <= w.lastIndex || index > maxExcelRows {
				return ErrInvalidColumnRef
			}
			w.rowIndex = index
		}
		if w.rowIndex > limits.MaxRows {
			return ErrLimitExceeded
		}
		height, _ := strconv.ParseFloat(attr(el, "ht"), 64)
		level, _ := strconv.Atoi(attr(el, "outlineLevel"))
		w.row = Row{Height: height, Hidden: xmlBool(attr(el, "hidden")), Collapsed: xmlBool(attr(el, "collapsed")), OutlineLevel: level}
	case depth == 4 && w.inRow && el.Name.Local == "c":
		w.inCell = true
		w.col = len(w.row.Cells) + 1
		if ref := attr(el, "r"); ref != "" {
			col, row, err := ParseCellRef(ref)
			if err != nil || row != w.rowIndex || col < w.col {
				return ErrInvalidColumnRef
			}
			w.col = col
		}
		if w.col > limits.MaxColumns {
			return ErrLimitExceeded
		}
		w.cellType = attr(el, "t")
		w.styleIndex, _ = strconv.Atoi(attr(el, "s"))
		w.value.Reset()
		w.formula.Reset()
		w.inline.Reset()
		w.hasFormula, w.hasValue = false, false
	case depth == 5 && w.inCell:
		switch el.Name.Local {
		case "v", "f":
			w.textDepth = depth
			w.textKind = el.Name.Local
			if w.textKind == "f" {
				w.hasFormula = true
			} else {
				w.hasValue = true
			}
		case "is":
			w.inInline = true
		}
	case depth == 6 && w.inInline && el.Name.Local == "r":
		w.rich = true
	case w.inInline && el.Name.Local == "t" && (depth == 6 || depth == 7 && w.rich):
		w.textDepth = depth
		w.textKind = "t"
	}
	return nil
}

func (w *worksheetRead) endCell() error {
	w.inCell = false
	if err := w.chargeCells(w.col - len(w.row.Cells)); err != nil {
		return err
	}
	var cell Cell
	if !w.hasFormula || w.hasValue {
		var err error
		cell, err = w.decodeCell()
		if err != nil {
			return err
		}
	}
	if w.hasFormula {
		cell = FormulaCell("="+w.formula.String(), cellValue(cell))
		cell.imported = true
	}
	if w.styleIndex >= 0 && w.styleIndex < len(w.reader.formats) && w.reader.formats[w.styleIndex] != "" {
		cell.Style = &Style{DateFormat: w.reader.formats[w.styleIndex]}
	}
	for len(w.row.Cells) < w.col-1 {
		w.row.Cells = append(w.row.Cells, EmptyCell())
	}
	w.row.Cells = append(w.row.Cells, cell)
	return nil
}

func (w *worksheetRead) endRow() error {
	w.inRow = false
	if w.reader.options.ShouldPreserveEmptyRows {
		// Charge one logical cell for each emitted zero-width row.
		emptyRows := w.rowIndex - w.lastIndex - 1
		if len(w.row.Cells) == 0 {
			emptyRows++
		}
		if err := w.chargeCells(emptyRows); err != nil {
			return err
		}
		for i := w.lastIndex + 1; i < w.rowIndex; i++ {
			if !w.yield(IndexedRow{Index: i}, nil) {
				return errStopReading
			}
		}
	}
	w.lastIndex = w.rowIndex
	if w.reader.options.ShouldPreserveEmptyRows || !rowIsEmpty(w.row) {
		if !w.yield(IndexedRow{Index: w.rowIndex, Row: w.row}, nil) {
			return errStopReading
		}
	}
	return nil
}

func (w *worksheetRead) chargeCells(n int) error {
	r := w.reader
	r.cellMu.Lock()
	defer r.cellMu.Unlock()
	if n > r.options.Limits.MaxCells-w.cells {
		return ErrLimitExceeded
	}
	used := w.cells + n
	increase := max(0, used-w.sheet.cells)
	if increase > r.options.Limits.MaxCells-r.cells {
		return ErrLimitExceeded
	}
	w.cells = used
	w.sheet.cells = max(w.sheet.cells, used)
	r.cells += increase
	return nil
}

func rowIsEmpty(row Row) bool {
	for _, cell := range row.Cells {
		if cell.Kind != CellEmpty && (cell.Kind != CellString || cell.Value != "") {
			return false
		}
	}
	return true
}

func (w *worksheetRead) decodeCell() (Cell, error) {
	raw := w.value.String()
	value := strings.TrimSpace(raw)
	switch w.cellType {
	case "inlineStr":
		return StringCell(decodeOOXMLText(w.inline.String())), nil
	case "str":
		return StringCell(decodeOOXMLText(raw)), nil
	case "s":
		i, err := strconv.Atoi(value)
		if err != nil || i < 0 || i >= len(w.reader.strings) {
			return Cell{}, fmt.Errorf("%w: invalid shared string index", ErrInvalidArchive)
		}
		return StringCell(w.reader.strings[i]), nil
	case "b":
		switch value {
		case "0", "false":
			return BoolCell(false), nil
		case "1", "true":
			return BoolCell(true), nil
		case "":
			return EmptyCell(), nil
		}
	case "e":
		return ErrorCell(raw), nil
	case "d":
		if value == "" {
			return EmptyCell(), nil
		}
		for _, layout := range []string{time.RFC3339Nano, "2006-01-02T15:04:05", "2006-01-02"} {
			if t, err := time.Parse(layout, value); err == nil {
				if w.reader.options.ShouldFormatDates {
					format := w.dateFormat()
					if format == "" {
						format = "yyyy-mm-dd hh:mm:ss"
					}
					return StringCell(formatExcelDate(t, TimeToExcelSerial(t, w.reader.date1904), w.reader.date1904, format)), nil
				}
				return DateTimeCell(t), nil
			}
		}
	case "", "n":
		if value == "" {
			return EmptyCell(), nil
		}
		format := w.dateFormat()
		if format == "" {
			if n, err := strconv.ParseInt(value, 10, 64); err == nil {
				return IntCell(n), nil
			}
			if n, err := strconv.ParseUint(value, 10, 64); err == nil {
				return Cell{Kind: CellNumeric, Value: n}, nil
			}
		}
		n, err := strconv.ParseFloat(value, 64)
		if err != nil || math.IsNaN(n) || math.IsInf(n, 0) {
			break
		}
		if format == "" {
			return NumericCell(n), nil
		}
		if n < -4_000_000 || n > 4_000_000 {
			break
		}
		t := ExcelSerialToTime(n, w.reader.date1904)
		// OpenSpout reads 1900-system dates from 1899-12-30 even before
		// Excel's fictitious leap day. Keep ExcelSerialToTime's Excel mapping
		// for callers that work with serials directly.
		if !w.reader.date1904 && n < 60 && !isElapsedFormat(format) {
			t = t.AddDate(0, 0, -1)
		}
		if w.reader.options.ShouldFormatDates {
			return StringCell(formatExcelDate(t, n, w.reader.date1904, format)), nil
		}
		if isElapsedFormat(format) {
			nanos := math.Round(n * float64(24*time.Hour))
			if nanos >= float64(math.MinInt64) && nanos < float64(math.MaxInt64) {
				return DateIntervalCell(time.Duration(nanos)), nil
			}
			break
		}
		return DateTimeCell(t), nil
	}
	return Cell{}, fmt.Errorf("%w: invalid cell type or value (%q)", ErrInvalidArchive, w.cellType)
}

func (w *worksheetRead) dateFormat() string {
	if w.styleIndex >= 0 && w.styleIndex < len(w.reader.formats) {
		return w.reader.formats[w.styleIndex]
	}
	return ""
}
