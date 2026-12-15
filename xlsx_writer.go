package excel

import (
	"archive/zip"
	"bufio"
	"compress/flate"
	"errors"
	"fmt"
	"io"
	"math"
	"os"
	"path/filepath"
	"strings"
	"time"
)

const (
	sheetNS      = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
	officeRelNS  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	packageRelNS = "http://schemas.openxmlformats.org/package/2006/relationships"
	xmlHeader    = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
)

// XLSXWriter streams worksheet rows to temporary files before packaging them,
// like OpenSpout's XLSX Writer. Close finalizes the ZIP and removes temporary files.
type XLSXWriter struct {
	output       io.Writer
	closer       io.Closer
	opt          XLSXWriterOptions
	temp         string
	rows         *os.File
	rowXML       *xmlOutput
	sheets       []*XLSXWriteSheet
	styles       styleTable
	shared       []string
	sharedIDs    map[string]int
	stringCount  int64
	scratchBytes int64
	closed       bool
	err          error
}

// XLSXWriteSheet configures an OpenSpout-style output worksheet.
type XLSXWriteSheet struct {
	owner      *XLSXWriter
	name, path string
	count      int
	options    SheetOptions
	links      []sheetLink
	comments   []sheetComment
}

type sheetLink struct {
	ref  string
	link Hyperlink
}
type sheetComment struct {
	ref      string
	col, row int
	comment  Comment
}

type xmlOutput struct {
	w   io.Writer
	err error
}

func (w *xmlOutput) raw(value string) {
	if w.err == nil {
		_, w.err = io.WriteString(w.w, value)
	}
}

func (w *xmlOutput) printf(format string, args ...any) {
	if w.err == nil {
		_, w.err = fmt.Fprintf(w.w, format, args...)
	}
}

func (w *xmlOutput) attribute(name, value string) { w.printf(` %s="%s"`, name, escapeXML(value)) }
func (w *xmlOutput) boolAttribute(name string, value bool) {
	if value {
		w.attribute(name, "1")
	}
}
func (w *xmlOutput) textElement(name, value string) {
	w.printf("<%s>%s</%s>", name, escapeXML(value), name)
}

// NewXLSXWriter opens an OpenSpout-style XLSX writer. The caller owns w.
func NewXLSXWriter(w io.Writer, options ...XLSXWriterOptions) (*XLSXWriter, error) {
	if w == nil || len(options) > 1 {
		return nil, ErrInvalidOption
	}
	opt := DefaultXLSXWriterOptions()
	if len(options) == 1 {
		opt = options[0]
	}
	if err := validateXLSXWriterOptions(opt); err != nil {
		return nil, err
	}
	if opt.MaxScratchBytes == 0 {
		opt.MaxScratchBytes = defaultMaxScratchBytes
	}
	dir, err := os.MkdirTemp(opt.TempDir, "excel-xlsx-")
	if err != nil {
		return nil, err
	}
	x := &XLSXWriter{output: w, temp: dir, opt: opt}
	if !opt.ShouldUseInlineStrings {
		x.sharedIDs = make(map[string]int)
	}
	return x, nil
}

func validateXLSXWriterOptions(opt XLSXWriterOptions) error {
	if opt.MaxScratchBytes < 0 || opt.CompressionLevel < flate.DefaultCompression || opt.CompressionLevel > flate.BestCompression {
		return ErrInvalidOption
	}
	return nil
}

// CreateXLSXFile creates or truncates a file for an OpenSpout-style workbook.
func CreateXLSXFile(path string, options ...XLSXWriterOptions) (*XLSXWriter, error) {
	writer, err := NewXLSXWriter(io.Discard, options...)
	if err != nil {
		return nil, err
	}
	f, err := os.OpenFile(path, os.O_CREATE|os.O_TRUNC|os.O_WRONLY, 0600)
	if err != nil {
		return nil, writer.fail(err)
	}
	writer.output = f
	writer.closer = f
	return writer, nil
}

// AddSheet adds a new current worksheet, like OpenSpout Writer::addNewSheetAndMakeItCurrent.
// An empty name chooses an available "SheetN".
func (w *XLSXWriter) AddSheet(name string, options ...SheetOptions) (*XLSXWriteSheet, error) {
	if err := w.openError(); err != nil {
		return nil, err
	}
	if len(options) > 1 {
		return nil, w.fail(ErrInvalidOption)
	}
	name, err := w.resolveSheetName(name)
	if err != nil {
		return nil, w.fail(err)
	}
	if err := w.finishRows(); err != nil {
		return nil, w.fail(err)
	}
	filename := filepath.Join(w.temp, fmt.Sprintf("sheet%d.xml", len(w.sheets)+1))
	f, err := os.OpenFile(filename, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0600)
	if err != nil {
		return nil, w.fail(err)
	}
	sheet := &XLSXWriteSheet{owner: w, name: name, path: filename, options: w.sheetDefaults()}
	if len(options) > 0 {
		sheet.options = overlaySheetOptions(sheet.options, options[0])
	}
	w.rows = f
	w.rowXML = &xmlOutput{w: &scratchWriter{owner: w, buffer: bufio.NewWriterSize(f, 32<<10)}}
	w.sheets = append(w.sheets, sheet)
	return sheet, nil
}

func (w *XLSXWriter) resolveSheetName(name string) (string, error) {
	if name == "" {
		for i := len(w.sheets) + 1; ; i++ {
			name = fmt.Sprintf("Sheet%d", i)
			if !w.hasSheetName(name, nil) {
				break
			}
		}
	}
	if err := ValidateSheetName(name); err != nil {
		return "", err
	}
	if w.hasSheetName(name, nil) {
		return "", fmt.Errorf("%w: %q", ErrInvalidSheetName, name)
	}
	return name, nil
}

func (w *XLSXWriter) sheetDefaults() SheetOptions {
	o := w.opt
	return overlaySheetOptions(o.SheetOptions, SheetOptions{
		View: o.SheetView, AutoFilter: o.AutoFilter, MergeCells: o.MergeCells, ColumnWidths: o.ColumnWidths,
		ColumnHidden: o.ColumnHidden, ColumnCollapsed: o.ColumnCollapsed, ColumnOutlineLevel: o.ColumnOutlineLevel,
		SummaryRowsBelowDetail: o.SummaryRowsBelowDetail, SummaryColumnsRightOfDetail: o.SummaryColumnsRightOfDetail,
		PageSetup: o.PageSetup, PageMargin: o.PageMargin, HeaderFooter: o.HeaderFooter, Protection: o.SheetProtection,
	})
}

func overlaySheetOptions(a, b SheetOptions) SheetOptions {
	a.Hidden = a.Hidden || b.Hidden
	a.VeryHidden = a.VeryHidden || b.VeryHidden
	a.Active = a.Active || b.Active
	if b.View != nil {
		a.View = b.View
	}
	if b.AutoFilter != nil {
		a.AutoFilter = b.AutoFilter
	}
	if b.MergeCells != nil {
		a.MergeCells = append(append([]MergeCell(nil), a.MergeCells...), b.MergeCells...)
	}
	if b.ColumnWidths != nil {
		a.ColumnWidths = append(append([]ColumnWidth(nil), a.ColumnWidths...), b.ColumnWidths...)
	}
	if b.ColumnHidden != nil {
		a.ColumnHidden = append(append([]ColumnHidden(nil), a.ColumnHidden...), b.ColumnHidden...)
	}
	if b.ColumnCollapsed != nil {
		a.ColumnCollapsed = append(append([]ColumnCollapsed(nil), a.ColumnCollapsed...), b.ColumnCollapsed...)
	}
	if b.ColumnOutlineLevel != nil {
		a.ColumnOutlineLevel = append(append([]ColumnOutlineLevel(nil), a.ColumnOutlineLevel...), b.ColumnOutlineLevel...)
	}
	if b.SummaryRowsBelowDetail != nil {
		a.SummaryRowsBelowDetail = b.SummaryRowsBelowDetail
	}
	if b.SummaryColumnsRightOfDetail != nil {
		a.SummaryColumnsRightOfDetail = b.SummaryColumnsRightOfDetail
	}
	if b.PageSetup != nil {
		a.PageSetup = b.PageSetup
	}
	if b.PageMargin != nil {
		a.PageMargin = b.PageMargin
	}
	if b.HeaderFooter != nil {
		a.HeaderFooter = b.HeaderFooter
	}
	if b.Protection != nil {
		a.Protection = b.Protection
	}
	return a
}

func (w *XLSXWriter) hasSheetName(name string, except *XLSXWriteSheet) bool {
	for _, sheet := range w.sheets {
		if sheet != except && strings.EqualFold(name, sheet.name) {
			return true
		}
	}
	return false
}

// CurrentSheet returns the current OpenSpout-style worksheet, creating Sheet1 on demand.
func (w *XLSXWriter) CurrentSheet() (*XLSXWriteSheet, error) {
	if err := w.openError(); err != nil {
		return nil, err
	}
	if len(w.sheets) == 0 {
		return w.AddSheet("")
	}
	return w.sheets[len(w.sheets)-1], nil
}

// Name returns the output sheet name, like OpenSpout Sheet::getName.
func (s *XLSXWriteSheet) Name() string { return s.name }

// SetName renames the worksheet, like OpenSpout Sheet::setName.
func (s *XLSXWriteSheet) SetName(name string) error {
	if err := s.owner.openError(); err != nil {
		return err
	}
	if err := ValidateSheetName(name); err != nil {
		return err
	}
	if s.owner.hasSheetName(name, s) {
		return ErrInvalidSheetName
	}
	s.name = name
	return nil
}

// Configure edits the output worksheet's options before the writer closes.
func (s *XLSXWriteSheet) Configure(configure func(*SheetOptions)) error {
	if err := s.owner.openError(); err != nil {
		return err
	}
	if configure == nil {
		return ErrInvalidOption
	}
	configure(&s.options)
	return nil
}

// WriteRow writes one OpenSpout-style row to the current worksheet.
func (w *XLSXWriter) WriteRow(row Row) error {
	sheet, err := w.CurrentSheet()
	if err != nil {
		return err
	}
	if len(row.Cells) > maxExcelColumns {
		return w.fail(ErrLimitExceeded)
	}
	if sheet.count >= maxExcelRows {
		if !w.opt.ShouldCreateNewSheetsAutomatically {
			return w.fail(ErrLimitExceeded)
		}
		sheet, err = w.AddSheet("")
		if err != nil {
			return err
		}
	}
	if row.OutlineLevel < 0 || row.OutlineLevel > 7 || !validNonnegative(row.Height) {
		return w.fail(ErrInvalidOption)
	}
	sheet.count++
	x := w.rowXML
	x.printf(`<row r="%d"`, sheet.count)
	if row.Height > 0 {
		x.printf(` ht="%g" customHeight="1"`, row.Height)
	}
	x.boolAttribute("hidden", row.Hidden)
	x.boolAttribute("collapsed", row.Collapsed)
	if row.OutlineLevel > 0 {
		x.printf(` outlineLevel="%d"`, row.OutlineLevel)
	}
	style := row.Style
	if style == nil {
		style = w.opt.FallbackStyle
	}
	if style != nil {
		id, err := w.styles.register(*style)
		if err != nil {
			return w.fail(err)
		}
		x.printf(` s="%d" customFormat="1"`, id)
	}
	x.raw(">")
	for col, cell := range row.Cells {
		if !w.opt.PreserveImportedFormulas {
			cell = cell.withoutImportedFormula()
		}
		if cell.Kind == CellEmpty && cell.Style == nil && cell.Comment == nil && cell.Hyperlink == nil && style == nil {
			continue
		}
		ref, _ := FormatCellRef(col+1, sheet.count)
		if err := w.writeCell(x, cell, style, ref); err != nil {
			return w.fail(err)
		}
		if cell.Hyperlink != nil {
			sheet.links = append(sheet.links, sheetLink{ref, *cell.Hyperlink})
		}
		if cell.Comment != nil {
			sheet.comments = append(sheet.comments, sheetComment{ref, col, sheet.count - 1, *cell.Comment})
		}
	}
	x.raw("</row>")
	if x.err != nil {
		return w.fail(x.err)
	}
	return nil
}

func (w *XLSXWriter) writeCell(x *xmlOutput, c Cell, fallback *Style, ref string) error {
	style := fallback
	if c.Style != nil {
		style = c.Style
	}
	var effective Style
	if style != nil {
		effective = *style
	}
	if effective.DateFormat == "" && effective.NumberFormat == "" {
		switch c.Kind {
		case CellDateTime:
			effective.DateFormat = "yyyy-mm-dd hh:mm:ss"
		case CellDateInterval:
			effective.NumberFormat = "[h]:mm:ss"
		case CellFormula:
			switch c.ComputedValue.(type) {
			case time.Time:
				effective.DateFormat = "yyyy-mm-dd hh:mm:ss"
			case time.Duration:
				effective.NumberFormat = "[h]:mm:ss"
			}
		}
	}
	id, err := w.styles.register(effective)
	if err != nil {
		return err
	}
	x.printf(`<c r="%s"`, ref)
	if id != 0 {
		x.printf(` s="%d"`, id)
	}
	var kind, value string
	switch c.Kind {
	case CellEmpty:
	case CellString:
		text := textValue(c.Value)
		if w.opt.ShouldUseInlineStrings {
			x.printf(` t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>`, escapeOOXMLText(text))
			return x.err
		}
		id, ok := w.sharedIDs[text]
		if !ok {
			id = len(w.shared)
			w.sharedIDs[text] = id
			w.shared = append(w.shared, text)
		}
		w.stringCount++
		kind, value = "s", fmt.Sprint(id)
	case CellFormula:
		if c.ComputedValue != nil {
			cached := CellFromValue(c.ComputedValue)
			kind, value, err = w.serialValue(cached)
			if err != nil {
				return err
			}
			if kind == "str" {
				value = escapeOOXMLText(value)
			} else {
				value = escapeXML(value)
			}
		}
		if kind != "" {
			x.attribute("t", kind)
		}
		x.raw(">")
		x.textElement("f", strings.TrimPrefix(textValue(c.Value), "="))
		if c.ComputedValue != nil {
			x.printf("<v>%s</v>", value)
		}
		x.raw("</c>")
		return x.err
	default:
		kind, value, err = w.serialValue(c)
		if err != nil {
			return err
		}
	}
	if kind != "" {
		x.attribute("t", kind)
	}
	if value == "" {
		x.raw("/>")
	} else {
		x.printf("><v>%s</v></c>", escapeXML(value))
	}
	return x.err
}

func (w *XLSXWriter) serialValue(c Cell) (string, string, error) {
	switch c.Kind {
	case CellEmpty:
		return "", "", nil
	case CellString:
		return "str", textValue(c.Value), nil
	case CellError:
		return "e", textValue(c.Value), nil
	case CellBoolean:
		if value, ok := c.Value.(bool); ok {
			if value {
				return "b", "1", nil
			}
			return "b", "0", nil
		}
	case CellNumeric:
		switch v := c.Value.(type) {
		case float64:
			if math.IsNaN(v) || math.IsInf(v, 0) {
				break
			}
			return "", fmt.Sprint(v), nil
		case float32:
			if math.IsNaN(float64(v)) || math.IsInf(float64(v), 0) {
				break
			}
			return "", fmt.Sprint(v), nil
		case int, int8, int16, int32, int64, uint, uint8, uint16, uint32, uint64, uintptr:
			return "", fmt.Sprint(v), nil
		}
	case CellDateTime:
		if t, ok := c.Value.(time.Time); ok {
			return "", fmt.Sprint(TimeToExcelSerial(t, w.opt.Date1904)), nil
		}
	case CellDateInterval:
		if duration, ok := c.Value.(time.Duration); ok {
			return "", fmt.Sprint(float64(duration) / float64(24*time.Hour)), nil
		}
	}
	return "", "", fmt.Errorf("%w: value %T for cell kind %d", ErrInvalidOption, c.Value, c.Kind)
}

func validNonnegative(value float64) bool { return value >= 0 && !math.IsInf(value, 0) }

func (w *XLSXWriter) openError() error {
	if w == nil || w.output == nil {
		return ErrWriterNotOpened
	}
	if w.err != nil {
		return w.err
	}
	if w.closed {
		return ErrWriterNotOpened
	}
	return nil
}

type scratchWriter struct {
	owner  *XLSXWriter
	buffer *bufio.Writer
}

func (s *scratchWriter) charge(n int) error {
	if int64(n) > s.owner.opt.MaxScratchBytes-s.owner.scratchBytes {
		return ErrLimitExceeded
	}
	s.owner.scratchBytes += int64(n)
	return nil
}

func (s *scratchWriter) Write(p []byte) (int, error) {
	if err := s.charge(len(p)); err != nil {
		return 0, err
	}
	return s.buffer.Write(p)
}

func (s *scratchWriter) WriteString(p string) (int, error) {
	if err := s.charge(len(p)); err != nil {
		return 0, err
	}
	return s.buffer.WriteString(p)
}

func (w *XLSXWriter) finishRows() error {
	if w.rows == nil {
		return nil
	}
	err := errors.Join(w.rowXML.err, w.rowXML.w.(*scratchWriter).buffer.Flush(), w.rows.Close())
	w.rows = nil
	w.rowXML = nil
	return err
}

func (w *XLSXWriter) cleanup() error {
	var err error
	if w.rows != nil {
		err = w.rows.Close()
		w.rows = nil
	}
	if w.closer != nil {
		err = errors.Join(err, w.closer.Close())
		w.closer = nil
	}
	if w.temp != "" {
		err = errors.Join(err, os.RemoveAll(w.temp))
		w.temp = ""
	}
	return err
}

func (w *XLSXWriter) fail(err error) error {
	w.closed = true
	w.err = errors.Join(err, w.cleanup())
	return w.err
}

// Close finalizes the XLSX archive and removes temporary files, like OpenSpout Writer::close.
func (w *XLSXWriter) Close() (err error) {
	if w == nil || w.output == nil {
		return nil
	}
	if w.closed {
		return w.err
	}
	defer func() { w.err = errors.Join(err, w.cleanup()); err = w.err }()
	if _, err := w.CurrentSheet(); err != nil {
		return err
	}
	if err := w.finishRows(); err != nil {
		return w.fail(err)
	}
	w.closed = true
	z := zip.NewWriter(w.output)
	z.RegisterCompressor(zip.Deflate, func(out io.Writer) (io.WriteCloser, error) { return flate.NewWriter(out, w.opt.CompressionLevel) })
	return errors.Join(w.writePackage(z), z.Close())
}

func writeZipXML(z *zip.Writer, name string, write func(*xmlOutput) error) error {
	part, err := z.Create(name)
	if err != nil {
		return err
	}
	x := &xmlOutput{w: part}
	x.raw(xmlHeader)
	return errors.Join(write(x), x.err)
}

func (w *XLSXWriter) writePackage(z *zip.Writer) error {
	active := w.activeSheet()
	if active < 0 {
		return fmt.Errorf("%w: workbook requires a visible sheet", ErrInvalidOption)
	}
	entries := []struct {
		name  string
		write func(*xmlOutput) error
	}{
		{"[Content_Types].xml", w.writeContentTypes},
		{"_rels/.rels", w.writeRootRelationships},
		{"xl/workbook.xml", func(x *xmlOutput) error { return w.writeWorkbook(x, active) }},
		{"xl/_rels/workbook.xml.rels", w.writeWorkbookRelationships},
		{"xl/styles.xml", w.styles.write},
		{"docProps/core.xml", w.opt.Properties.writeCore},
		{"docProps/app.xml", w.opt.Properties.writeApp},
	}
	if len(w.opt.Properties.Custom) > 0 {
		entries = append(entries, struct {
			name  string
			write func(*xmlOutput) error
		}{"docProps/custom.xml", w.opt.Properties.writeCustom})
	}
	if !w.opt.ShouldUseInlineStrings {
		entries = append(entries, struct {
			name  string
			write func(*xmlOutput) error
		}{"xl/sharedStrings.xml", w.writeSharedStrings})
	}
	for _, entry := range entries {
		if err := writeZipXML(z, entry.name, entry.write); err != nil {
			return err
		}
	}
	for i, sheet := range w.sheets {
		if err := sheet.writeParts(z, i+1, i == active); err != nil {
			return err
		}
	}
	return nil
}

func (w *XLSXWriter) activeSheet() int {
	first := -1
	for i, s := range w.sheets {
		if s.options.Hidden || s.options.VeryHidden {
			continue
		}
		if s.options.Active {
			return i
		}
		if first < 0 {
			first = i
		}
	}
	return first
}

func (w *XLSXWriter) writeSharedStrings(x *xmlOutput) error {
	x.printf(`<sst xmlns="%s" count="%d" uniqueCount="%d">`, sheetNS, w.stringCount, len(w.shared))
	for _, value := range w.shared {
		x.printf(`<si><t xml:space="preserve">%s</t></si>`, escapeOOXMLText(value))
	}
	x.raw("</sst>")
	return nil
}
