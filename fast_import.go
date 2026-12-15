package excel

import (
	"errors"
	"fmt"
	"io"
	"iter"
	"strconv"
)

type importSheet struct {
	name  string
	index int
	rows  iter.Seq2[IndexedRow, error]
}
type importWorkbook struct {
	sheets []importSheet
	close  func() error
}

func (f *FastExcel) openImportPath(path, filename, mime string, noFollow bool) (importWorkbook, error) {
	file, err := openRegularFile(path, noFollow)
	if err != nil {
		return importWorkbook{}, err
	}
	info, err := file.Stat()
	if err != nil {
		file.Close()
		return importWorkbook{}, err
	}
	format := DetectFormatReader(file, info.Size(), filename, mime)
	if noFollow && format != FormatODS {
		// Treat ZIP and OLE signatures as binary even when metadata claims CSV.
		switch detected := DetectFormatReader(file, info.Size(), "", ""); detected {
		case FormatXLSX, FormatODS:
			format = detected
		}
	}
	workbook, err := f.openImport(file, info.Size(), format)
	if err != nil {
		file.Close()
		return importWorkbook{}, err
	}
	closeReader := workbook.close
	workbook.close = func() error { return errors.Join(closeReader(), file.Close()) }
	return workbook, nil
}

func (f *FastExcel) openImport(r io.ReaderAt, size int64, format Format) (importWorkbook, error) {
	if r == nil || size < 0 {
		return importWorkbook{}, ErrInvalidOption
	}
	if format == FormatAuto {
		format = DetectFormatReader(r, size, "", "")
	}
	switch format {
	case FormatCSV:
		return f.openImportCSV(io.NewSectionReader(r, 0, size))
	case FormatXLSX:
		x, err := NewXLSXReader(r, size, f.options.XLSXReader)
		if err != nil {
			return importWorkbook{}, err
		}
		sheets := make([]importSheet, len(x.sheets))
		for i, s := range x.sheets {
			sheets[i] = importSheet{s.Name(), s.Index(), s.Rows()}
		}
		return importWorkbook{sheets: sheets, close: x.Close}, nil
	default:
		return importWorkbook{}, ErrUnsupportedFormat
	}
}

func (f *FastExcel) openImportCSV(r io.Reader) (importWorkbook, error) {
	csv, err := NewCSVReader(r, f.options.CSVReader)
	if err != nil {
		return importWorkbook{}, err
	}
	return importWorkbook{sheets: []importSheet{{"Sheet1", 1, csv.Rows()}}, close: csv.Close}, nil
}

func (f *FastExcel) selectSheet(workbook importWorkbook) (importSheet, error) {
	for _, s := range workbook.sheets {
		if f.byName && s.name == f.sheetName || !f.byName && s.index == f.sheet {
			return s, nil
		}
	}
	if f.byName {
		return importSheet{}, fmt.Errorf("%w: %q", ErrSheetNotFound, f.sheetName)
	}
	return importSheet{}, fmt.Errorf("%w: %d", ErrSheetNotFound, f.sheet)
}

// Import reads the selected worksheet, like FastExcel::import.
func (f *FastExcel) Import(path string) ([]Record, error) {
	f.init()
	if err := f.validateImport(); err != nil {
		return nil, err
	}
	workbook, err := f.openImportPath(path, path, "", false)
	if err != nil {
		return nil, err
	}
	return f.readWorkbook(workbook)
}

// ImportFileNoFollow imports an uploaded file using its original filename and MIME type for detection.
func (f *FastExcel) ImportFileNoFollow(path, filename, mime string) ([]Record, error) {
	f.init()
	if err := f.validateImport(); err != nil {
		return nil, err
	}
	workbook, err := f.openImportPath(path, filename, mime, true)
	if err != nil {
		return nil, err
	}
	return f.readWorkbook(workbook)
}

// ImportReader imports the selected sheet from an in-memory or seekable spreadsheet.
func (f *FastExcel) ImportReader(r io.ReaderAt, size int64, format Format) ([]Record, error) {
	f.init()
	if err := f.validateImport(); err != nil {
		return nil, err
	}
	workbook, err := f.openImport(r, size, format)
	if err != nil {
		return nil, err
	}
	return f.readWorkbook(workbook)
}

// ImportCSVReader imports delimited data directly from an io.Reader.
func (f *FastExcel) ImportCSVReader(r io.Reader) ([]Record, error) {
	f.init()
	if err := f.validateImport(); err != nil {
		return nil, err
	}
	workbook, err := f.openImportCSV(r)
	if err != nil {
		return nil, err
	}
	return f.readWorkbook(workbook)
}

func (f *FastExcel) readWorkbook(workbook importWorkbook) (rows []Record, err error) {
	defer func() { err = errors.Join(err, workbook.close()) }()
	sheet, err := f.selectSheet(workbook)
	if err != nil {
		return nil, err
	}
	return f.collectSheet(sheet)
}

func (f *FastExcel) collectSheet(sheet importSheet) ([]Record, error) {
	var rows []Record
	var pivot recordPivot
	for row, err := range f.records(sheet) {
		if err != nil {
			return nil, err
		}
		if f.transpose {
			pivot.add(row.values, row.keys)
		} else {
			rows = append(rows, row.values)
		}
	}
	if f.transpose {
		return pivot.columns, nil
	}
	return rows, nil
}

// ImportLazy streams records and closes the workbook when iteration stops, like FastExcel::importLazy.
func (f *FastExcel) ImportLazy(path string) iter.Seq2[Record, error] {
	return f.importFileLazy(path, path, "", false)
}

// ImportLazyWithCallback streams transformed rows like FastExcel::importLazy(path, callback).
// For example, func(row Record) any can return nil or false to skip a row.
func (f *FastExcel) ImportLazyWithCallback(path string, fn any) iter.Seq2[any, error] {
	f.init()
	config := *f
	return func(yield func(any, error) bool) {
		cb, err := newRowCallback(fn, config.sheetContext)
		if err != nil {
			yield(nil, err)
			return
		}
		for row, err := range config.lazyRecords(path, path, "", false) {
			if err != nil {
				yield(nil, err)
				return
			}
			value, keep, err := cb.call(row.sheetName, row.values)
			if err != nil {
				yield(nil, err)
				return
			}
			if keep && !yield(value, nil) {
				return
			}
		}
	}
}

// ImportFileLazyNoFollow streams an uploaded file like FastExcel::importLazy.
// It opens path without following its final symlink and uses filename and mime only for format detection.
func (f *FastExcel) ImportFileLazyNoFollow(path, filename, mime string) iter.Seq2[Record, error] {
	return f.importFileLazy(path, filename, mime, true)
}

func (f *FastExcel) importFileLazy(path, filename, mime string, noFollow bool) iter.Seq2[Record, error] {
	records := f.lazyRecords(path, filename, mime, noFollow)
	return func(yield func(Record, error) bool) {
		for row, err := range records {
			if !yield(row.values, err) {
				return
			}
		}
	}
}

func (f *FastExcel) lazyRecords(path, filename, mime string, noFollow bool) iter.Seq2[normalizedRecord, error] {
	f.init()
	config := *f
	return func(yield func(normalizedRecord, error) bool) {
		if config.transpose {
			yield(normalizedRecord{}, ErrTransposeLazyUnsupported)
			return
		}
		if err := config.validateImport(); err != nil {
			yield(normalizedRecord{}, err)
			return
		}
		workbook, err := config.openImportPath(path, filename, mime, noFollow)
		if err != nil {
			yield(normalizedRecord{}, err)
			return
		}
		defer workbook.close()
		sheet, err := config.selectSheet(workbook)
		if err != nil {
			yield(normalizedRecord{}, err)
			return
		}
		for row, err := range config.records(sheet) {
			if !yield(row, err) || err != nil {
				return
			}
		}
	}
}

// ImportSheets reads all sheets in workbook order, like FastExcel::importSheets.
func (f *FastExcel) ImportSheets(path string) ([]ImportedSheet[Record], error) {
	return f.importFileSheets(path, path, "", false)
}

// ImportFileSheetsNoFollow imports all sheets of an uploaded file like FastExcel::importSheets.
// It opens path without following its final symlink and uses filename and mime only for format detection.
func (f *FastExcel) ImportFileSheetsNoFollow(path, filename, mime string) ([]ImportedSheet[Record], error) {
	return f.importFileSheets(path, filename, mime, true)
}

func (f *FastExcel) importFileSheets(path, filename, mime string, noFollow bool) (result []ImportedSheet[Record], err error) {
	f.init()
	if err = f.validateImport(); err != nil {
		return nil, err
	}
	workbook, err := f.openImportPath(path, filename, mime, noFollow)
	if err != nil {
		return nil, err
	}
	defer func() { err = errors.Join(err, workbook.close()) }()
	for _, sheet := range workbook.sheets {
		rows, err := f.collectSheet(sheet)
		if err != nil {
			return nil, err
		}
		entry := ImportedSheet[Record]{Index: sheet.index, Rows: rows}
		if f.sheetNames {
			entry.Name = sheet.name
		}
		result = append(result, entry)
	}
	return result, nil
}

// ImportWithCallback transforms each record, like FastExcel::import(path, callback).
// For example, func(row Record) any can return nil for side-effect-only processing.
func (f *FastExcel) ImportWithCallback(path string, fn any) ([]any, error) {
	return f.importFileWithCallback(path, path, "", false, fn)
}

// ImportFileNoFollowWithCallback maps uploaded rows like FastExcel::import(path, callback).
// It opens path without following its final symlink and uses filename and mime only for format detection.
func (f *FastExcel) ImportFileNoFollowWithCallback(path, filename, mime string, fn any) ([]any, error) {
	return f.importFileWithCallback(path, filename, mime, true, fn)
}

func (f *FastExcel) importFileWithCallback(path, filename, mime string, noFollow bool, fn any) (result []any, err error) {
	f.init()
	if err = f.validateImport(); err != nil {
		return nil, err
	}
	cb, err := newRowCallback(fn, f.sheetContext)
	if err != nil {
		return nil, err
	}
	workbook, err := f.openImportPath(path, filename, mime, noFollow)
	if err != nil {
		return nil, err
	}
	defer func() { err = errors.Join(err, workbook.close()) }()
	sheet, err := f.selectSheet(workbook)
	if err != nil {
		return nil, err
	}
	return f.collectCallback(sheet, cb)
}

// ImportSheetsWithCallback transforms records from every sheet, like FastExcel::importSheets(path, callback).
// WithSheetContext allows func(sheet string, row Record) any.
func (f *FastExcel) ImportSheetsWithCallback(path string, fn any) ([]ImportedSheet[any], error) {
	return f.importFileSheetsWithCallback(path, path, "", false, fn)
}

// ImportFileSheetsNoFollowWithCallback maps every uploaded sheet like FastExcel::importSheets(path, callback).
// It opens path without following its final symlink and uses filename and mime only for format detection.
func (f *FastExcel) ImportFileSheetsNoFollowWithCallback(path, filename, mime string, fn any) ([]ImportedSheet[any], error) {
	return f.importFileSheetsWithCallback(path, filename, mime, true, fn)
}

func (f *FastExcel) importFileSheetsWithCallback(path, filename, mime string, noFollow bool, fn any) (result []ImportedSheet[any], err error) {
	f.init()
	if err = f.validateImport(); err != nil {
		return nil, err
	}
	cb, err := newRowCallback(fn, f.sheetContext)
	if err != nil {
		return nil, err
	}
	workbook, err := f.openImportPath(path, filename, mime, noFollow)
	if err != nil {
		return nil, err
	}
	defer func() { err = errors.Join(err, workbook.close()) }()
	for _, sheet := range workbook.sheets {
		rows, err := f.collectCallback(sheet, cb)
		if err != nil {
			return nil, err
		}
		entry := ImportedSheet[any]{Index: sheet.index, Rows: rows}
		if f.sheetNames {
			entry.Name = sheet.name
		}
		result = append(result, entry)
	}
	return result, nil
}

func (f *FastExcel) collectCallback(sheet importSheet, cb rowCallback) ([]any, error) {
	var result []any
	var pivot recordPivot
	for row, err := range f.records(sheet) {
		if err != nil {
			return nil, err
		}
		value, keep, err := cb.call(sheet.name, row.values)
		if err != nil {
			return nil, err
		}
		if !keep {
			continue
		}
		if !f.transpose {
			result = append(result, value)
			continue
		}
		fields, err := fieldsFromValue(value)
		if err != nil {
			return nil, err
		}
		keys := make([]string, len(fields))
		values := make(Record, len(fields))
		for i, field := range fields {
			keys[i] = field.Name
			values[field.Name] = field.Value
		}
		if !cb.fn.IsValid() {
			keys = row.keys
		}
		pivot.add(values, keys)
	}
	if f.transpose {
		for _, column := range pivot.columns {
			result = append(result, column)
		}
	}
	return result, nil
}

// ImportTransposed reads a sheet and pivots it, like FastExcel::transpose()->import.
func (f *FastExcel) ImportTransposed(path string) ([]Record, error) {
	f.init()
	copy := *f
	copy.transpose = true
	return copy.Import(path)
}

type recordPivot struct {
	index   map[string]int
	columns []Record
	row     int
}

func (p *recordPivot) add(record Record, keys []string) {
	if p.index == nil {
		p.index = make(map[string]int)
	}
	key := strconv.Itoa(p.row)
	p.row++
	for _, name := range keys {
		index, ok := p.index[name]
		if !ok {
			index = len(p.columns)
			p.index[name] = index
			p.columns = append(p.columns, make(Record))
		}
		p.columns[index][key] = record[name]
	}
}

type normalizedRecord struct {
	values    Record
	keys      []string
	sheetName string
}

func (f *FastExcel) records(sheet importSheet) iter.Seq2[normalizedRecord, error] {
	return func(yield func(normalizedRecord, error) bool) {
		if f.rowLimit != nil && *f.rowLimit == 0 {
			return
		}
		header := f.header
		if header == 0 {
			header = f.start
		}
		dataStart := f.start
		if !f.noHeaders {
			dataStart = max(dataStart, header+1)
		}
		var keys []string
		count := 0
		for indexed, err := range sheet.rows {
			if err != nil {
				yield(normalizedRecord{}, err)
				return
			}
			if !f.noHeaders && indexed.Index == header {
				keys = uniqueHeaders(toStrings(f.project(indexed.Row)), f.only)
				continue
			}
			if indexed.Index < dataStart {
				continue
			}
			values := f.project(indexed.Row)
			rowKeys := keys
			if f.noHeaders {
				rowKeys = make([]string, len(values))
				for i := range rowKeys {
					rowKeys[i] = strconv.Itoa(i)
				}
			}
			record := make(Record, len(rowKeys))
			for i, key := range rowKeys {
				if i < len(values) {
					record[key] = values[i]
				} else {
					record[key] = nil
				}
			}
			count++
			if !yield(normalizedRecord{record, rowKeys, sheet.name}, nil) || f.rowLimit != nil && count >= *f.rowLimit {
				return
			}
		}
	}
}

func (f *FastExcel) project(row Row) []any {
	if len(f.only) > 0 {
		values := make([]any, len(f.only))
		for i, col := range f.only {
			if col <= len(row.Cells) {
				values[i] = cellValue(row.Cells[col-1])
			}
		}
		return values
	}
	columns := len(row.Cells)
	if f.maxColumn > 0 {
		columns = min(columns, f.maxColumn)
	}
	values := make([]any, columns)
	for i := range values {
		values[i] = cellValue(row.Cells[i])
	}
	return values
}

func toStrings(values []any) []string {
	result := make([]string, len(values))
	for i, value := range values {
		if b, ok := value.(bool); ok {
			if b {
				result[i] = "1"
			}
		} else {
			result[i] = textValue(value)
		}
	}
	return result
}

func uniqueHeaders(headers []string, original []int) []string {
	result := make([]string, len(headers))
	used := make(map[string]bool, len(headers))
	suffixes := make(map[string]int)
	for i, base := range headers {
		if base == "" {
			index := i + 1
			if i < len(original) {
				index = original[i]
			}
			base = "column_" + strconv.Itoa(index)
		}
		candidate := base
		if used[candidate] {
			n := max(suffixes[base], 2)
			for {
				candidate = base + "_" + strconv.Itoa(n)
				n++
				if !used[candidate] {
					break
				}
			}
			suffixes[base] = n
		}
		result[i] = candidate
		used[candidate] = true
	}
	return result
}
