package excel

import (
	"fmt"
	"io"
	"maps"
	"reflect"
	"slices"
)

// DefaultEscapeFormulas keeps implicit XLSX formulas as text by default.
const DefaultEscapeFormulas = true

// Record is a named data row, like an associative array used by FastExcel.
type Record = map[string]any

// Field is one named value in an OrderedRow.
type Field struct {
	// Name is the column header.
	Name string
	// Value is the cell value.
	Value any
}

// OrderedRow preserves the column order of a FastExcel associative row.
type OrderedRow []Field

// SheetData is a workbook tab and its row source.
type SheetData struct {
	// Name is the optional tab name. Empty names get a generated name.
	Name string
	// Data is a slice or row iterator.
	Data any
	// Options supplies optional worksheet-specific settings.
	Options SheetOptions
}

// SheetCollection holds named or unnamed row sources in workbook order,
// like FastExcel's SheetCollection.
type SheetCollection []SheetData

// ImportedSheet holds the results of importing one FastExcel worksheet.
type ImportedSheet[T any] struct {
	// Name contains the worksheet name when WithSheetsNames is enabled.
	Name string
	// Index is the one-based worksheet index.
	Index int
	// Rows contains the imported records or callback results.
	Rows []T
}

// ColumnType is a coercion rule for FastExcel::setColumnFormat.
type ColumnType string

const (
	// ColumnString converts numeric values to text.
	ColumnString ColumnType = "string"
	// ColumnNumber converts numeric strings to numbers.
	ColumnNumber ColumnType = "number"
)

// RowWriter writes export rows and finalizes the output when closed.
// CSVWriter and XLSXWriter implement it.
type RowWriter interface {
	// WriteRow writes one export row.
	WriteRow(Row) error
	// Close finalizes the output.
	Close() error
}

// FastExcel imports and exports CSV and XLSX, like rap2hpoutre/fast-excel.
// Use New().HeaderRow(1).StartRow(2) to import with headers.
type FastExcel struct {
	data                                           any
	options                                        Options
	writerFactory                                  func(io.Writer, *Options, Format) (RowWriter, error)
	initialized                                    bool
	noHeaders, sheetNames, sheetContext, transpose bool
	sheet, start, header                           int
	sheetName                                      string
	byName                                         bool
	rowLimit                                       *int
	maxColumn                                      int
	only                                           []int
	limitColumnErr, onlyColumnsErr                 error
	headerStyle, rowsStyle                         *Style
	headerColumnStyles, columnStyles               map[int]*Style
	strings                                        bool
	escapeFormulas                                 bool
	formats                                        map[string]ColumnType
	hidden                                         []string
	rtl                                            *bool
	autoSize                                       bool
	maxWidth, minWidth                             float64
}

// New creates a FastExcel instance with an optional export row source.
func New(data ...any) *FastExcel {
	f := &FastExcel{}
	f.init()
	if len(data) > 0 {
		f.data = data[0]
	}
	return f
}

func (f *FastExcel) init() {
	if f.initialized {
		return
	}
	f.options = Options{CSVReader: DefaultCSVReaderOptions(), CSVWriter: DefaultCSVWriterOptions(), XLSXWriter: DefaultXLSXWriterOptions()}
	f.escapeFormulas = DefaultEscapeFormulas
	f.options.CSVWriter.EscapeFormulas = DefaultEscapeFormulas
	f.start = 1
	f.sheet = 1
	f.maxWidth = 60
	f.initialized = true
}

// Data sets the export row source, like FastExcel::data.
func (f *FastExcel) Data(data any) *FastExcel { f.init(); f.data = data; return f }

// Sheet selects a one-based worksheet, like FastExcel::sheet.
func (f *FastExcel) Sheet(index int) *FastExcel {
	f.init()
	f.sheet = index
	f.byName = false
	return f
}

// SheetByName selects a worksheet by name, like FastExcel::sheet with a string.
func (f *FastExcel) SheetByName(name string) *FastExcel {
	f.init()
	f.sheetName = name
	f.byName = true
	return f
}

// WithoutHeaders disables reading and writing headers, like FastExcel::withoutHeaders.
func (f *FastExcel) WithoutHeaders() *FastExcel { return f.WithHeaders(false) }

// WithHeaders toggles FastExcel's default header handling.
func (f *FastExcel) WithHeaders(enabled bool) *FastExcel { f.init(); f.noHeaders = !enabled; return f }

// WithSheetsNames includes names in the imported sheets, like FastExcel::withSheetsNames.
func (f *FastExcel) WithSheetsNames() *FastExcel { f.init(); f.sheetNames = true; return f }

// WithSheetContext passes the worksheet name first to import callbacks, like FastExcel::withSheetContext.
func (f *FastExcel) WithSheetContext() *FastExcel { f.init(); f.sheetContext = true; return f }

// StartRow sets the one-based first import row, like FastExcel::startRow.
func (f *FastExcel) StartRow(row int) *FastExcel { f.init(); f.start = row; return f }

// HeaderRow overrides the import header row, like FastExcel::headerRow.
func (f *FastExcel) HeaderRow(row int) *FastExcel { f.init(); f.header = row; return f }

// ClearHeaderRow restores StartRow as the default header position, like FastExcel::headerRow(null).
func (f *FastExcel) ClearHeaderRow() *FastExcel { return f.HeaderRow(0) }

// LimitRows limits the number of data rows per sheet, like FastExcel::limitRows.
func (f *FastExcel) LimitRows(count int) *FastExcel { f.init(); f.rowLimit = &count; return f }

// ClearLimitRows removes the row limit, like FastExcel::limitRows(null).
func (f *FastExcel) ClearLimitRows() *FastExcel { f.init(); f.rowLimit = nil; return f }

// LimitColumns keeps columns through a one-based index or letter, like FastExcel::limitColumns.
func (f *FastExcel) LimitColumns(column any) *FastExcel {
	f.init()
	f.maxColumn, f.limitColumnErr = 0, nil
	if column != nil {
		f.maxColumn, f.limitColumnErr = columnNumber(column)
		f.only, f.onlyColumnsErr = nil, nil
	}
	return f
}

// OnlyColumns picks one-based indexes or letters in order, like FastExcel::onlyColumns.
func (f *FastExcel) OnlyColumns(columns ...any) *FastExcel {
	f.init()
	f.only, f.onlyColumnsErr = nil, nil
	if len(columns) == 1 && columns[0] == nil {
		return f
	}
	if len(columns) == 1 {
		list := reflect.ValueOf(columns[0])
		if list.Kind() == reflect.Slice || list.Kind() == reflect.Array {
			columns = make([]any, list.Len())
			for i := range columns {
				columns[i] = list.Index(i).Interface()
			}
		}
	}
	if len(columns) == 0 {
		f.onlyColumnsErr = ErrInvalidColumnRef
		return f
	}
	f.maxColumn, f.limitColumnErr = 0, nil
	seen := make(map[int]bool)
	for _, column := range columns {
		index, err := columnNumber(column)
		if err != nil {
			f.onlyColumnsErr = err
			return f
		}
		if seen[index] {
			f.onlyColumnsErr = ErrInvalidColumnRef
			return f
		}
		f.only = append(f.only, index)
		seen[index] = true
	}
	return f
}

func columnNumber(value any) (int, error) {
	if ref, ok := value.(string); ok {
		return ColumnIndex(ref)
	}
	v := reflect.ValueOf(value)
	var n uint64
	switch v.Kind() {
	case reflect.Int, reflect.Int8, reflect.Int16, reflect.Int32, reflect.Int64:
		if v.Int() > 0 {
			n = uint64(v.Int())
		}
	case reflect.Uint, reflect.Uint8, reflect.Uint16, reflect.Uint32, reflect.Uint64, reflect.Uintptr:
		n = v.Uint()
	}
	if n < 1 || n > maxExcelColumns {
		return 0, ErrInvalidColumnRef
	}
	return int(n), nil
}

// Transpose pivots imported or exported rows and columns, like FastExcel::transpose.
func (f *FastExcel) Transpose() *FastExcel { f.init(); f.transpose = true; return f }

// ConfigureCSV sets CSV delimiter, enclosure, import encoding and export BOM, like FastExcel::configureCsv.
func (f *FastExcel) ConfigureCSV(delimiter, enclosure rune, encoding string, bom bool) *FastExcel {
	f.init()
	f.options.CSVReader.FieldDelimiter = delimiter
	f.options.CSVReader.FieldEnclosure = enclosure
	f.options.CSVReader.Encoding = encoding
	f.options.CSVWriter.FieldDelimiter = delimiter
	f.options.CSVWriter.FieldEnclosure = enclosure
	f.options.CSVWriter.ShouldAddBOM = bom
	return f
}

// ConfigureOptions edits active engine options, like FastExcel::configureOptionsUsing.
func (f *FastExcel) ConfigureOptions(configure func(*Options)) *FastExcel {
	f.init()
	if configure != nil {
		configure(&f.options)
	}
	return f
}

// ConfigureWriter registers a writer factory, like FastExcel::configureWriterUsing.
// The factory receives the export destination w and can edit the export options for
// this operation. Returning nil, nil selects the default writer.
func (f *FastExcel) ConfigureWriter(fn func(w io.Writer, options *Options, format Format) (RowWriter, error)) *FastExcel {
	f.init()
	f.writerFactory = fn
	return f
}

// ConfigureXLSXReader edits OpenSpout-style XLSX reader options for FastExcel imports.
func (f *FastExcel) ConfigureXLSXReader(configure func(*XLSXReaderOptions)) *FastExcel {
	f.init()
	if configure != nil {
		configure(&f.options.XLSXReader)
	}
	return f
}

// ConfigureXLSXWriter edits OpenSpout-style XLSX writer options for FastExcel exports.
func (f *FastExcel) ConfigureXLSXWriter(configure func(*XLSXWriterOptions)) *FastExcel {
	f.init()
	if configure != nil {
		configure(&f.options.XLSXWriter)
	}
	return f
}

// WithLimits applies the same input resource limits to XLSX and CSV imports.
func (f *FastExcel) WithLimits(limits Limits) *FastExcel {
	f.init()
	f.options.XLSXReader.Limits = limits
	f.options.CSVReader.Limits = limits
	return f
}

// HeaderStyle sets the default header style, like FastExcel::headerStyle.
func (f *FastExcel) HeaderStyle(style *Style) *FastExcel { f.init(); f.headerStyle = style; return f }

// RowsStyle sets the default data row style, like FastExcel::rowsStyle.
func (f *FastExcel) RowsStyle(style *Style) *FastExcel { f.init(); f.rowsStyle = style; return f }

// HeaderColumnStyles sets zero-based header styles, like FastExcel::setHeaderColumnStyles.
func (f *FastExcel) HeaderColumnStyles(styles map[int]*Style) *FastExcel {
	f.init()
	f.headerColumnStyles = maps.Clone(styles)
	return f
}

// ColumnStyles sets zero-based data cell styles, like FastExcel::setColumnStyles.
func (f *FastExcel) ColumnStyles(styles map[int]*Style) *FastExcel {
	f.init()
	f.columnStyles = maps.Clone(styles)
	return f
}

func flag(enabled []bool) bool { return len(enabled) == 0 || enabled[0] }

// StringValues enables text conversion of numeric exports, like FastExcel::stringValues.
func (f *FastExcel) StringValues(enabled ...bool) *FastExcel {
	f.init()
	f.strings = flag(enabled)
	return f
}

// EscapeFormulas controls whether formula-like strings are escaped on export,
// like FastExcel::escapeFormulas. Defaults to true for both XLSX (writes string
// scalars as text cells, never <f>) and CSV (prefixes string values whose first
// character or first non-whitespace character is =, +, -, @, \t, or \r with ',
// leaving numeric cells raw). Call EscapeFormulas(false) to opt out.
func (f *FastExcel) EscapeFormulas(enabled ...bool) *FastExcel {
	f.init()
	v := flag(enabled)
	f.escapeFormulas = v
	f.options.CSVWriter.EscapeFormulas = v
	return f
}

// EscapeCSVFormulas controls apostrophe escaping for formula-leading CSV text.
func (f *FastExcel) EscapeCSVFormulas(enabled ...bool) *FastExcel {
	f.init()
	f.options.CSVWriter.EscapeFormulas = flag(enabled)
	return f
}

// ColumnFormat overrides export value types by name, like FastExcel::setColumnFormat.
func (f *FastExcel) ColumnFormat(formats map[string]ColumnType) *FastExcel {
	f.init()
	f.formats = maps.Clone(formats)
	return f
}

// HideColumnsPrefixedWith drops named export columns, like FastExcel::hideColumnsPrefixedWith.
// With no arguments it hides column names beginning with "_".
func (f *FastExcel) HideColumnsPrefixedWith(prefixes ...string) *FastExcel {
	f.init()
	f.hidden = slices.Clone(prefixes)
	if len(prefixes) == 0 {
		f.hidden = []string{"_"}
	}
	return f
}

// RightToLeft controls right-to-left worksheet display for XLSX exports.
func (f *FastExcel) RightToLeft(enabled ...bool) *FastExcel {
	f.init()
	v := flag(enabled)
	f.rtl = &v
	return f
}

// AutoSize estimates column widths using FastExcel's default autoSizeColumns bounds.
func (f *FastExcel) AutoSize() *FastExcel { return f.AutoSizeColumns(true, 60, 0) }

// AutoSizeColumns sizes columns within the given Excel width bounds, like FastExcel::autoSizeColumns.
func (f *FastExcel) AutoSizeColumns(enabled bool, maxWidth, minWidth float64) *FastExcel {
	f.init()
	f.autoSize = enabled
	f.maxWidth = maxWidth
	f.minWidth = minWidth
	return f
}

func (f *FastExcel) validateImport() error {
	if f.start < 1 || f.start > maxExcelRows || f.header < 0 || f.header > maxExcelRows || f.rowLimit != nil && *f.rowLimit < 0 {
		return ErrInvalidOption
	}
	if f.limitColumnErr != nil {
		return f.limitColumnErr
	}
	return f.onlyColumnsErr
}

var callbackErrorType = reflect.TypeFor[error]()
var callbackBoolType = reflect.TypeFor[bool]()

type rowCallback struct {
	fn      reflect.Value
	context bool
}

func newRowCallback(fn any, context bool) (rowCallback, error) {
	if fn == nil {
		return rowCallback{}, nil
	}
	value := reflect.ValueOf(fn)
	if value.Kind() != reflect.Func || value.IsNil() {
		return rowCallback{}, ErrInvalidOption
	}
	t := value.Type()
	wanted := 1
	if context {
		wanted = 2
	}
	if t.IsVariadic() || t.NumIn() != wanted || t.NumOut() > 3 {
		return rowCallback{}, ErrInvalidOption
	}
	if context && !reflect.TypeFor[string]().AssignableTo(t.In(0)) {
		return rowCallback{}, ErrInvalidOption
	}
	if t.NumOut() > 1 {
		second := t.Out(1)
		if second != callbackBoolType && second != callbackErrorType || t.NumOut() == 3 && (second != callbackBoolType || t.Out(2) != callbackErrorType) {
			return rowCallback{}, ErrInvalidOption
		}
	}
	return rowCallback{fn: value, context: context}, nil
}

func (c rowCallback) call(name string, row any) (any, bool, error) {
	if !c.fn.IsValid() {
		return row, true, nil
	}
	v := reflect.ValueOf(row)
	index := 0
	var args []reflect.Value
	if c.context {
		args = append(args, reflect.ValueOf(name))
		index = 1
	}
	target := c.fn.Type().In(index)
	if !v.IsValid() {
		switch target.Kind() {
		case reflect.Interface, reflect.Pointer, reflect.Map, reflect.Slice, reflect.Chan, reflect.Func:
			v = reflect.Zero(target)
		default:
			return nil, false, fmt.Errorf("%w: nil callback argument for %s", ErrInvalidOption, target)
		}
	}
	if !v.Type().AssignableTo(target) {
		return nil, false, fmt.Errorf("%w: callback expects %s, got %s", ErrInvalidOption, target, v.Type())
	}
	out := c.fn.Call(append(args, v))
	for i, value := range out {
		if value.Type() == callbackErrorType {
			if !value.IsNil() {
				return nil, false, value.Interface().(error)
			}
			if i == 0 {
				return nil, false, nil
			}
		}
	}
	if len(out) == 0 || len(out) > 1 && out[1].Type() == callbackBoolType && !out[1].Bool() {
		return nil, false, nil
	}
	result := out[0].Interface()
	if isNilValue(result) {
		return nil, false, nil
	}
	if keep, ok := result.(bool); ok && !keep {
		return nil, false, nil
	}
	return result, true, nil
}

func isNilValue(value any) bool {
	if value == nil {
		return true
	}
	v := reflect.ValueOf(value)
	switch v.Kind() {
	case reflect.Pointer, reflect.Map, reflect.Slice, reflect.Chan, reflect.Func, reflect.Interface:
		return v.IsNil()
	default:
		return false
	}
}
