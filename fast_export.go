package excel

import (
	"errors"
	"fmt"
	"io"
	"iter"
	"maps"
	"math"
	"os"
	"path/filepath"
	"reflect"
	"slices"
	"strconv"
	"strings"
	"time"
	"unicode/utf8"
)

// Export writes FastExcel data to a spreadsheet and returns its absolute path.
func (f *FastExcel) Export(path string) (string, error) { return f.ExportWithCallback(path, nil) }

type exportByteCounter struct {
	w io.Writer
	n int64
}

func (c *exportByteCounter) Write(p []byte) (int, error) {
	n, err := c.w.Write(p)
	c.n += int64(n)
	return n, err
}

// ExportWithCallback applies a callback before writing, like FastExcel::export(path, callback).
// For example, func(row Record) (Record, bool) can transform or skip a row.
func (f *FastExcel) ExportWithCallback(path string, fn any) (string, error) {
	format := extensionFormat(path)
	if format != FormatXLSX && format != FormatCSV {
		return "", ErrUnsupportedFormat
	}
	absolute, err := filepath.Abs(path)
	if err != nil {
		return "", err
	}
	out, err := os.CreateTemp(filepath.Dir(absolute), ".excel-export-*")
	if err != nil {
		return "", err
	}
	temporary := out.Name()
	defer os.Remove(temporary)
	defer out.Close()
	counter := &exportByteCounter{w: out}
	exportErr := f.ExportToWriterWithCallback(counter, format, fn)
	if exportErr == nil && f.writerFactory != nil && counter.n == 0 {
		exportErr = fmt.Errorf("%w: custom writer did not write to the export destination", ErrInvalidOption)
	}
	err = errors.Join(exportErr, out.Close())
	if err != nil {
		return "", err
	}
	if err = os.Rename(temporary, absolute); err != nil {
		return "", err
	}
	return absolute, nil
}

// ExportToWriter streams FastExcel data to an io.Writer using the specified format.
func (f *FastExcel) ExportToWriter(w io.Writer, format Format) error {
	return f.ExportToWriterWithCallback(w, format, nil)
}

// ExportToWriterWithCallback transforms each source row before writing it.
// A callback may return a row, (row, keep), (row, error), or (row, keep, error).
func (f *FastExcel) ExportToWriterWithCallback(w io.Writer, format Format, fn any) error {
	if w == nil {
		return ErrInvalidOption
	}
	plan, err := f.planExport(format, fn)
	if err != nil {
		return err
	}
	return f.writeExport(w, format, plan)
}

// PrepareExport validates a FastExcel::export or FastExcel::download operation
// and returns a writer function. It neither consumes row sources nor runs the
// callback. For example, an HTTP handler can return an error before streaming.
// Row, callback, and I/O errors can still surface when the writer runs.
func (f *FastExcel) PrepareExport(format Format, fn any) (func(io.Writer) error, error) {
	if f == nil {
		return nil, ErrInvalidOption
	}
	snapshot := *f
	plan, err := snapshot.planExport(format, fn)
	if err != nil {
		return nil, err
	}
	if snapshot.writerFactory == nil {
		if err := snapshot.validateExportOptions(format, plan); err != nil {
			return nil, err
		}
	}
	for _, sheet := range plan.sheets {
		if err := validateExportSource(sheet.Data, plan.callback); err != nil {
			return nil, err
		}
	}
	return func(w io.Writer) error {
		if w == nil {
			return ErrInvalidOption
		}
		return snapshot.writeExport(w, format, plan)
	}, nil
}

type exportPlan struct {
	sheets   SheetCollection
	callback rowCallback
	xlsx     XLSXWriterOptions
}

func (f *FastExcel) planExport(format Format, fn any) (exportPlan, error) {
	f.init()
	if format != FormatXLSX && format != FormatCSV {
		return exportPlan{}, ErrUnsupportedFormat
	}
	if f.rowLimit != nil && *f.rowLimit < 0 {
		return exportPlan{}, ErrInvalidOption
	}
	cb, err := newRowCallback(fn, false)
	if err != nil {
		return exportPlan{}, err
	}
	sheets, ok := f.data.(SheetCollection)
	if !ok {
		sheets = SheetCollection{{Data: f.data}}
	}
	if format == FormatCSV && len(sheets) > 1 {
		return exportPlan{}, ErrMultipleSheetsUnsupported
	}
	if format == FormatXLSX && f.autoSize && (!validNonnegative(f.minWidth) || !validNonnegative(f.maxWidth) || f.maxWidth <= 0 || f.maxWidth > 255 || f.minWidth > f.maxWidth) {
		return exportPlan{}, ErrInvalidOption
	}
	options := f.options.XLSXWriter
	if f.rtl != nil {
		view := options.SheetView
		if view == nil {
			view = options.SheetOptions.View
		}
		options.SheetView = withRTL(view, *f.rtl)
	}
	return exportPlan{sheets: sheets, callback: cb, xlsx: options}, nil
}

func (f *FastExcel) validateExportOptions(format Format, plan exportPlan) error {
	if format == FormatCSV {
		_, err := csvWriterOptions([]CSVWriterOptions{f.options.CSVWriter})
		return err
	}
	if err := validateXLSXWriterOptions(plan.xlsx); err != nil {
		return err
	}
	if plan.xlsx.TempDir != "" {
		info, err := os.Stat(plan.xlsx.TempDir)
		if err != nil {
			return err
		}
		if !info.IsDir() {
			return fmt.Errorf("%w: XLSX temporary path must be a directory", ErrInvalidOption)
		}
	}

	w := &XLSXWriter{opt: plan.xlsx}
	sheets := plan.sheets
	if len(sheets) == 0 {
		sheets = SheetCollection{{}}
	}
	for _, sheet := range sheets {
		name, err := w.resolveSheetName(sheet.Name)
		if err != nil {
			return err
		}
		opts := overlaySheetOptions(w.sheetDefaults(), f.exportSheetOptions(sheet.Options))
		w.sheets = append(w.sheets, &XLSXWriteSheet{name: name, options: opts})
	}
	active := w.activeSheet()
	if active < 0 {
		return fmt.Errorf("%w: workbook requires a visible sheet", ErrInvalidOption)
	}
	for i, sheet := range w.sheets {
		if err := sheet.writeSheet(&xmlOutput{w: io.Discard}, i == active, func(*xmlOutput) error { return nil }); err != nil {
			return err
		}
	}
	return nil
}

func (f *FastExcel) exportSheetOptions(options SheetOptions) SheetOptions {
	if f.rtl != nil && options.View != nil {
		options.View = withRTL(options.View, *f.rtl)
	}
	return options
}

func (f *FastExcel) writeExport(w io.Writer, format Format, plan exportPlan) error {
	sheets, cb := plan.sheets, plan.callback
	options := f.options
	options.XLSXWriter = plan.xlsx
	if f.writerFactory != nil {
		writer, err := f.writerFactory(w, &options, format)
		if err != nil {
			return err
		}
		if writer != nil {
			if xlsx, ok := writer.(*XLSXWriter); ok {
				return f.writeXLSXExport(xlsx, options.XLSXWriter, plan)
			}
			return f.writeCustomExport(writer, format, options.XLSXWriter, plan)
		}
	}
	if format == FormatCSV {
		csv, err := NewCSVWriter(w, options.CSVWriter)
		if err != nil {
			return err
		}
		if len(sheets) > 0 {
			_, err = f.exportRows(sheets[0].Data, cb, csv.WriteRow)
		}
		if err != nil {
			return err
		}
		return csv.Close()
	}
	xlsx, err := NewXLSXWriter(w, options.XLSXWriter)
	if err != nil {
		return err
	}
	return f.writeXLSXExport(xlsx, options.XLSXWriter, plan)
}

func (f *FastExcel) writeXLSXExport(xlsx *XLSXWriter, options XLSXWriterOptions, plan exportPlan) error {
	defer xlsx.cleanup()
	for _, sheet := range plan.sheets {
		tab, err := xlsx.AddSheet(sheet.Name, f.exportSheetOptions(sheet.Options))
		if err != nil {
			return err
		}
		var widths []float64
		write := func(row Row) error {
			if err := xlsx.WriteRow(row); err != nil {
				return err
			}
			if f.autoSize {
				current := xlsx.sheets[len(xlsx.sheets)-1]
				if current != tab {
					f.assignWidths(tab, widths)
					tab = current
					widths = nil
				}
				widths = measureRow(widths, row, options.FallbackStyle)
			}
			return nil
		}
		count, err := f.exportRows(sheet.Data, plan.callback, write)
		if err != nil {
			return xlsx.fail(err)
		}
		if count == 0 && len(plan.sheets) > 1 {
			if err = xlsx.WriteRow(RowFromValues([]any{" "})); err != nil {
				return err
			}
		}
		if f.autoSize {
			f.assignWidths(tab, widths)
		}
	}
	return xlsx.Close()
}

func withRTL(source *SheetView, enable bool) *SheetView {
	var view SheetView
	if source != nil {
		view = *source
	}
	view.RightToLeft = enable
	return &view
}

func (f *FastExcel) writeCustomExport(writer RowWriter, format Format, options XLSXWriterOptions, plan exportPlan) (err error) {
	defer func() { err = errors.Join(err, writer.Close()) }()
	if len(plan.sheets) > 1 {
		return ErrMultipleSheetsUnsupported
	}
	write := writer.WriteRow
	if format == FormatXLSX && !options.PreserveImportedFormulas {
		write = func(row Row) error {
			for i, cell := range row.Cells {
				row.Cells[i] = cell.withoutImportedFormula()
			}
			return writer.WriteRow(row)
		}
	}
	if len(plan.sheets) > 0 {
		if _, err := f.exportRows(plan.sheets[0].Data, plan.callback, write); err != nil {
			return err
		}
	}
	return nil
}

func (f *FastExcel) exportRows(data any, cb rowCallback, write func(Row) error) (int, error) {
	if f.rowLimit != nil && *f.rowLimit == 0 {
		return 0, nil
	}
	source := sourceRows(data)
	if f.transpose {
		var err error
		source, err = f.transposeSource(source, cb)
		if err != nil {
			return 0, err
		}
		cb = rowCallback{}
	}
	count := 0
	var columns []string
	var positional bool
	for item, err := range source {
		if err != nil {
			return count, err
		}
		value, keep, err := cb.call("", item)
		if err != nil {
			return count, err
		}
		if !keep {
			continue
		}
		fields, err := fieldsFromValue(value)
		if err != nil {
			return count, err
		}
		if len(fields) > maxExcelColumns {
			return count, ErrLimitExceeded
		}
		if count == 0 {
			positional = isPositional(value)
			columns = f.visibleColumns(fields, positional)
			if !f.noHeaders {
				header := Row{Cells: make([]Cell, len(columns)), Style: f.headerStyle}
				for i, name := range columns {
					if f.transpose {
						header.Cells[i] = IntCell(int64(i))
					} else {
						header.Cells[i] = StringCell(name)
					}
					header.Cells[i].Style = inheritStyle(f.headerColumnStyles[i], header.Style)
				}
				if err := write(header); err != nil {
					return count, err
				}
			}
		}
		row := f.exportRow(value, fields, columns, positional)
		if err := write(row); err != nil {
			return count, err
		}
		count++
		if f.rowLimit != nil && count >= *f.rowLimit {
			break
		}
	}
	return count, nil
}

func (f *FastExcel) visibleColumns(fields OrderedRow, positional bool) []string {
	keys := make([]string, 0, len(fields))
	for _, field := range fields {
		if !positional && slices.ContainsFunc(f.hidden, func(prefix string) bool { return prefix != "" && strings.HasPrefix(field.Name, prefix) }) {
			continue
		}
		keys = append(keys, field.Name)
	}
	return keys
}

func (f *FastExcel) exportRow(value any, fields OrderedRow, columns []string, positional bool) Row {
	var result Row
	if raw, ok := value.(Row); ok {
		result = raw
	}
	if result.Style == nil {
		result.Style = f.rowsStyle
	}
	if positional {
		columns = make([]string, len(fields))
		for i, field := range fields {
			columns[i] = field.Name
		}
	}
	byName := make(map[string]any, len(fields))
	for _, field := range fields {
		byName[field.Name] = field.Value
	}
	result.Cells = make([]Cell, len(columns))
	for i, name := range columns {
		v := byName[name]
		cell, explicit := v.(Cell)
		if !explicit {
			cell = CellFromValue(f.coerce(name, v), WithDetectFormulas(!f.escapeFormulas))
		}
		if !explicit {
			cell.Style = f.columnStyles[i]
		}
		cell.Style = inheritStyle(cell.Style, result.Style)
		result.Cells[i] = cell
	}
	return result
}

func (f *FastExcel) coerce(name string, value any) any {
	mode := f.formats[name]
	if mode == "" && f.strings {
		mode = ColumnString
	}
	switch mode {
	case ColumnString:
		if CellFromValue(value).Kind == CellNumeric {
			return textValue(value)
		}
	case ColumnNumber:
		if s, ok := value.(string); ok {
			s = strings.TrimSpace(s)
			if n, err := strconv.ParseInt(s, 10, 64); err == nil {
				return n
			}
			if n, err := strconv.ParseUint(s, 10, 64); err == nil {
				return n
			}
			if n, err := strconv.ParseFloat(s, 64); err == nil && !math.IsNaN(n) && !math.IsInf(n, 0) {
				return n
			}
		}
	}
	return value
}

func sourceRows(source any) iter.Seq2[any, error] {
	return func(yield func(any, error) bool) {
		if source == nil {
			return
		}
		r := reflect.ValueOf(source)
		switch r.Kind() {
		case reflect.Slice, reflect.Array:
			for i := 0; i < r.Len(); i++ {
				if !yield(r.Index(i).Interface(), nil) {
					return
				}
			}
		case reflect.Func:
			eachIterator(r, yield)
		default:
			yield(nil, fmt.Errorf("%w: unsupported row source %T", ErrInvalidOption, source))
		}
	}
}

func validateExportSource(source any, cb rowCallback) error {
	if source == nil {
		return nil
	}
	v := reflect.ValueOf(source)
	var rowType reflect.Type
	switch v.Kind() {
	case reflect.Slice, reflect.Array:
		if v.Len() == 0 {
			return nil
		}
		rowType = v.Type().Elem()
	case reflect.Func:
		callback, err := iteratorCallbackType(v)
		if err != nil {
			return err
		}
		rowType = callback.In(0)
	default:
		return fmt.Errorf("%w: unsupported row source %T", ErrInvalidOption, source)
	}
	// An interface element can hold a compatible concrete value at runtime.
	if cb.fn.IsValid() && rowType.Kind() != reflect.Interface && !rowType.AssignableTo(cb.fn.Type().In(0)) {
		return fmt.Errorf("%w: callback expects %s, got %s", ErrInvalidOption, cb.fn.Type().In(0), rowType)
	}
	return nil
}

func iteratorCallbackType(iterator reflect.Value) (reflect.Type, error) {
	t := iterator.Type()
	if iterator.IsNil() || t.IsVariadic() || t.NumIn() != 1 || t.NumOut() != 0 || t.In(0).Kind() != reflect.Func {
		return nil, ErrInvalidOption
	}
	callback := t.In(0)
	if callback.IsVariadic() || callback.NumIn() < 1 || callback.NumIn() > 2 || callback.NumOut() != 1 ||
		callback.Out(0) != callbackBoolType || callback.NumIn() == 2 && callback.In(1) != callbackErrorType {
		return nil, ErrInvalidOption
	}
	return callback, nil
}

func eachIterator(iterator reflect.Value, yield func(any, error) bool) {
	callback, err := iteratorCallbackType(iterator)
	if err != nil {
		yield(nil, err)
		return
	}
	next := reflect.MakeFunc(callback, func(values []reflect.Value) []reflect.Value {
		keep := false
		if len(values) == 2 && !values[1].IsNil() {
			yield(nil, values[1].Interface().(error))
		} else {
			keep = yield(values[0].Interface(), nil)
		}
		return []reflect.Value{reflect.ValueOf(keep)}
	})
	iterator.Call([]reflect.Value{next})
}

func fieldsFromValue(value any) (OrderedRow, error) {
	switch row := value.(type) {
	case OrderedRow:
		return row, nil
	case Row:
		fields := make(OrderedRow, len(row.Cells))
		for i, c := range row.Cells {
			fields[i] = Field{strconv.Itoa(i), c}
		}
		return fields, nil
	case Record:
		fields := make(OrderedRow, 0, len(row))
		for _, key := range slices.Sorted(maps.Keys(row)) {
			fields = append(fields, Field{key, row[key]})
		}
		return fields, nil
	}
	r := reflect.ValueOf(value)
	for r.Kind() == reflect.Pointer {
		if r.IsNil() {
			return nil, nil
		}
		r = r.Elem()
	}
	switch r.Kind() {
	case reflect.Slice, reflect.Array:
		fields := make(OrderedRow, r.Len())
		for i := range fields {
			fields[i] = Field{strconv.Itoa(i), r.Index(i).Interface()}
		}
		return fields, nil
	case reflect.Struct:
		fields := make(OrderedRow, 0, r.NumField())
		for i := 0; i < r.NumField(); i++ {
			field := r.Type().Field(i)
			if !field.IsExported() {
				continue
			}
			tag, ok := field.Tag.Lookup("excel")
			if !ok {
				tag = field.Tag.Get("json")
			}
			name, _, _ := strings.Cut(tag, ",")
			if name == "-" {
				continue
			}
			if name == "" {
				name = field.Name
			}
			fields = append(fields, Field{name, r.Field(i).Interface()})
		}
		return fields, nil
	case reflect.Map:
		if r.Type().Key().Kind() != reflect.String {
			break
		}
		keys := r.MapKeys()
		slices.SortFunc(keys, func(a, b reflect.Value) int { return strings.Compare(a.String(), b.String()) })
		fields := make(OrderedRow, 0, len(keys))
		for _, key := range keys {
			fields = append(fields, Field{key.String(), r.MapIndex(key).Interface()})
		}
		return fields, nil
	}
	return nil, fmt.Errorf("%w: unsupported row %T", ErrInvalidOption, value)
}

func isPositional(value any) bool {
	if _, ok := value.(OrderedRow); ok {
		return false
	}
	if _, ok := value.(Row); ok {
		return true
	}
	kind := reflect.ValueOf(value).Kind()
	return kind == reflect.Slice || kind == reflect.Array
}

func (f *FastExcel) transposeSource(source iter.Seq2[any, error], cb rowCallback) (iter.Seq2[any, error], error) {
	var pivot recordPivot
	for item, err := range source {
		if err != nil {
			return nil, err
		}
		item, keep, err := cb.call("", item)
		if err != nil {
			return nil, err
		}
		if !keep {
			continue
		}
		fields, err := fieldsFromValue(item)
		if err != nil {
			return nil, err
		}
		if pivot.row == maxExcelColumns {
			return nil, ErrLimitExceeded
		}
		keys := f.visibleColumns(fields, isPositional(item))
		values := make(Record, len(fields))
		for _, field := range fields {
			values[field.Name] = field.Value
		}
		if err := pivot.add(values, keys, nil); err != nil {
			return nil, err
		}
		if len(pivot.columns) > maxExcelRows {
			return nil, ErrLimitExceeded
		}
	}
	return func(yield func(any, error) bool) {
		for _, column := range pivot.columns {
			row := make([]any, pivot.row)
			for i := range row {
				row[i] = column[strconv.Itoa(i)]
			}
			if !yield(row, nil) {
				return
			}
		}
	}, nil
}

func measureRow(widths []float64, row Row, fallback *Style) []float64 {
	if len(widths) < len(row.Cells) {
		widths = append(widths, make([]float64, len(row.Cells)-len(widths))...)
	}
	for i, cell := range row.Cells {
		style := cell.Style
		if style == nil {
			style = row.Style
		}
		if style == nil {
			style = fallback
		}
		if (row.Style != nil && row.Style.WrapText) || (style != nil && style.WrapText) {
			continue
		}
		length := cellDisplayLength(cell)
		if length == 0 {
			continue
		}
		factor := 1.0
		if style != nil {
			if style.FontBold {
				factor *= 1.08
			}
			if style.FontSize > 0 {
				// FastExcel scales point sizes against OpenSpout's 12 pt baseline.
				factor *= style.FontSize / defaultXLSXFontSize
			}
		}
		widths[i] = max(widths[i], float64(length)*factor+2)
	}
	return widths
}

func cellDisplayLength(cell Cell) int {
	switch cell.Kind {
	case CellEmpty:
		return 0
	case CellBoolean:
		if cell.Value == true {
			return 4
		}
		return 5
	case CellDateInterval:
		return 8
	case CellDateTime:
		if t, ok := cell.Value.(time.Time); ok && t.Hour() == 0 && t.Minute() == 0 && t.Second() == 0 && t.Nanosecond() == 0 {
			return 10
		}
		return 19
	}
	maxLength := 0
	text := textValue(cell.Value)
	for line := range strings.SplitSeq(text, "\n") {
		maxLength = max(maxLength, utf8.RuneCountInString(strings.TrimSuffix(line, "\r")))
	}
	return maxLength
}

func (f *FastExcel) assignWidths(sheet *XLSXWriteSheet, widths []float64) {
	values := append([]ColumnWidth(nil), sheet.options.ColumnWidths...)
	for i, width := range widths {
		if width == 0 {
			continue
		}
		width = math.Round(min(f.maxWidth, max(f.minWidth, width))*100) / 100
		values = append(values, ColumnWidth{Min: i + 1, Max: i + 1, Width: width})
	}
	sheet.options.ColumnWidths = values
}
