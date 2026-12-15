package excel

import (
	"errors"
	"fmt"
	"io"
	"iter"
	"reflect"
	"slices"
	"strconv"
)

type importSheet struct {
	name   string
	index  int
	rows   iter.Seq2[IndexedRow, error]
	limits Limits
}
type importWorkbook struct {
	sheets []importSheet
	close  func() error
	limits Limits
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
	limits := f.options.XLSXReader.Limits
	format := DetectFormatReaderWithLimits(file, info.Size(), filename, mime, limits)
	if noFollow && format != FormatODS {
		// Treat ZIP and OLE signatures as binary even when metadata claims CSV.
		switch detected := DetectFormatReaderWithLimits(file, info.Size(), "", "", limits); detected {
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
		format = DetectFormatReaderWithLimits(r, size, "", "", f.options.XLSXReader.Limits)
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
			sheets[i] = importSheet{s.Name(), s.Index(), s.Rows(), x.options.Limits}
		}
		return importWorkbook{sheets: sheets, close: x.Close, limits: x.options.Limits}, nil
	default:
		return importWorkbook{}, ErrUnsupportedFormat
	}
}

func (f *FastExcel) openImportCSV(r io.Reader) (importWorkbook, error) {
	csv, err := NewCSVReader(r, f.options.CSVReader)
	if err != nil {
		return importWorkbook{}, err
	}
	return importWorkbook{sheets: []importSheet{{"Sheet1", 1, csv.Rows(), csv.opt.Limits}}, close: csv.Close, limits: csv.opt.Limits}, nil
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
	budget := materialBudget(workbook.limits.MaxMaterializedBytes)
	return f.collectSheet(sheet, &budget)
}

func (f *FastExcel) collectSheet(sheet importSheet, budget *materialBudget) ([]Record, error) {
	var rows []Record
	var pivot recordPivot
	for row, err := range f.records(sheet, budget) {
		if err != nil {
			return nil, err
		}
		if f.transpose {
			if err := pivot.add(row.values, row.keys, budget); err != nil {
				return nil, err
			}
		} else {
			if err := budget.charge(collectionSlotBytes); err != nil {
				return nil, err
			}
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
		for row, err := range config.records(sheet, nil) {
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
	budget := materialBudget(workbook.limits.MaxMaterializedBytes)
	for _, sheet := range workbook.sheets {
		rows, err := f.collectSheet(sheet, &budget)
		if err != nil {
			return nil, err
		}
		entry := ImportedSheet[Record]{Index: sheet.index, Rows: rows}
		if f.sheetNames {
			entry.Name = sheet.name
		}
		if err := budget.charge(96 + int64(len(entry.Name))); err != nil {
			return nil, err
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
	budget := materialBudget(workbook.limits.MaxMaterializedBytes)
	return f.collectCallback(sheet, cb, &budget)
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
	budget := materialBudget(workbook.limits.MaxMaterializedBytes)
	for _, sheet := range workbook.sheets {
		rows, err := f.collectCallback(sheet, cb, &budget)
		if err != nil {
			return nil, err
		}
		entry := ImportedSheet[any]{Index: sheet.index, Rows: rows}
		if f.sheetNames {
			entry.Name = sheet.name
		}
		if err := budget.charge(96 + int64(len(entry.Name))); err != nil {
			return nil, err
		}
		result = append(result, entry)
	}
	return result, nil
}

func (f *FastExcel) collectCallback(sheet importSheet, cb rowCallback, budget *materialBudget) ([]any, error) {
	var result []any
	var pivot recordPivot
	for row, err := range f.records(sheet, budget) {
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
		if cb.fn.IsValid() {
			if err := budget.chargeCallbackValue(reflect.ValueOf(value), 0); err != nil {
				return nil, err
			}
		}
		if !f.transpose {
			if err := budget.charge(collectionSlotBytes); err != nil {
				return nil, err
			}
			result = append(result, value)
			continue
		}
		if !cb.fn.IsValid() {
			if err := pivot.add(row.values, row.keys, budget); err != nil {
				return nil, err
			}
			continue
		}
		fields, err := fieldsFromValue(value)
		if err != nil {
			return nil, err
		}
		if err := budget.charge(recordBaseBytes); err != nil {
			return nil, err
		}
		for _, field := range fields {
			if err := budget.chargeField(field.Name, field.Value); err != nil {
				return nil, err
			}
		}
		keys := make([]string, len(fields))
		values := make(Record, len(fields))
		for i, field := range fields {
			keys[i] = field.Name
			values[field.Name] = field.Value
		}
		if err := pivot.add(values, keys, budget); err != nil {
			return nil, err
		}
	}
	for _, column := range pivot.columns {
		if err := budget.charge(collectionSlotBytes); err != nil {
			return nil, err
		}
		result = append(result, column)
	}
	return result, nil
}

// ImportTransposed pivots the selected worksheet into columns keyed by its normalized header labels.
func (f *FastExcel) ImportTransposed(path string) (columns map[string][]any, err error) {
	f.init()
	if err := f.validateImport(); err != nil {
		return nil, err
	}
	workbook, err := f.openImportPath(path, path, "", false)
	if err != nil {
		return nil, err
	}
	defer func() { err = errors.Join(err, workbook.close()) }()
	sheet, err := f.selectSheet(workbook)
	if err != nil {
		return nil, err
	}
	budget := materialBudget(workbook.limits.MaxMaterializedBytes)
	if err := budget.charge(recordBaseBytes); err != nil {
		return nil, err
	}
	columns = make(map[string][]any)
	rowIndex := 0
	for row, err := range f.records(sheet, &budget) {
		if err != nil {
			return nil, err
		}
		for _, name := range row.keys {
			column, exists := columns[name]
			if !exists {
				if err := budget.charge(recordFieldBytes + int64(len(name))); err != nil {
					return nil, err
				}
			}
			value := row.values[name]
			if err := budget.chargeField("", value); err != nil {
				return nil, err
			}
			column, err = extendColumn(column, rowIndex+1, &budget)
			if err != nil {
				return nil, err
			}
			column[rowIndex] = value
			columns[name] = column
		}
		rowIndex++
	}
	for name, column := range columns {
		column, err = extendColumn(column, rowIndex, &budget)
		if err != nil {
			return nil, err
		}
		columns[name] = column
	}
	return columns, nil
}

func extendColumn(column []any, length int, budget *materialBudget) ([]any, error) {
	extra := length - len(column)
	if err := budget.charge(collectionSlotBytes * int64(extra)); err != nil {
		return nil, err
	}
	return slices.Grow(column, extra)[:length], nil
}

type recordPivot struct {
	index   map[string]int
	columns []Record
	row     int
}

func (p *recordPivot) add(record Record, keys []string, budget *materialBudget) error {
	if p.index == nil {
		if err := budget.charge(recordBaseBytes); err != nil {
			return err
		}
		p.index = make(map[string]int)
	}
	key := strconv.Itoa(p.row)
	p.row++
	for _, name := range keys {
		value := record[name]
		if err := budget.chargeField(key, value); err != nil {
			return err
		}
		index, ok := p.index[name]
		if !ok {
			if err := budget.charge(recordBaseBytes + recordFieldBytes + collectionSlotBytes + int64(len(name))); err != nil {
				return err
			}
			index = len(p.columns)
			p.index[name] = index
			p.columns = append(p.columns, make(Record))
		}
		p.columns[index][key] = value
	}
	return nil
}

// These estimates include map storage, boxed scalars and spare slice capacity.
// Referenced key and value bytes are charged per occurrence even when shared.
const (
	recordBaseBytes     = 320
	recordFieldBytes    = 64
	collectionSlotBytes = 32
)

type materialBudget int64

func (b *materialBudget) charge(size int64) error {
	if b == nil {
		return nil
	}
	if size > int64(*b) {
		return ErrLimitExceeded
	}
	*b -= materialBudget(size)
	return nil
}

func (b *materialBudget) chargeField(key string, value any) error {
	if err := b.charge(recordFieldBytes + int64(len(key))); err != nil {
		return err
	}
	switch v := value.(type) {
	case string:
		return b.charge(int64(len(v)))
	case []byte:
		return b.charge(int64(len(v)))
	}
	return nil
}

func (b *materialBudget) chargeCallbackValue(value reflect.Value, depth int) error {
	if !value.IsValid() {
		return nil
	}
	// Callbacks can return application-owned graphs. Charge traversed collections
	// and cap traversal depth, including for self-referential maps or slices.
	if depth > 64 {
		return ErrLimitExceeded
	}
	if err := b.charge(collectionSlotBytes); err != nil {
		return err
	}
	switch value.Kind() {
	case reflect.Interface, reflect.Pointer:
		return b.chargeCallbackValue(value.Elem(), depth+1)
	case reflect.Struct:
		for i := range value.NumField() {
			if value.Type().Field(i).IsExported() {
				if err := b.chargeCallbackValue(value.Field(i), depth+1); err != nil {
					return err
				}
			}
		}
	case reflect.String:
		return b.charge(int64(value.Len()))
	case reflect.Slice:
		if value.Type().Elem().Kind() == reflect.Uint8 {
			return b.charge(int64(value.Len()))
		}
		fallthrough
	case reflect.Array:
		for i := range value.Len() {
			if err := b.chargeCallbackValue(value.Index(i), depth+1); err != nil {
				return err
			}
		}
	case reflect.Map:
		if err := b.charge(recordBaseBytes); err != nil {
			return err
		}
		for it := value.MapRange(); it.Next(); {
			if err := b.chargeCallbackValue(it.Key(), depth+1); err != nil {
				return err
			}
			if err := b.chargeCallbackValue(it.Value(), depth+1); err != nil {
				return err
			}
		}
	}
	return nil
}

type normalizedRecord struct {
	values    Record
	keys      []string
	sheetName string
}

func (f *FastExcel) records(sheet importSheet, budget *materialBudget) iter.Seq2[normalizedRecord, error] {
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
				var err error
				keys, err = uniqueHeaders(toStrings(f.project(indexed.Row)), f.only, sheet.limits.MaxHeaderBytes)
				if err != nil {
					yield(normalizedRecord{}, err)
					return
				}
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
			rowBudget := budget
			if rowBudget == nil {
				// Lazy imports retain a single record at a time.
				available := materialBudget(sheet.limits.MaxMaterializedBytes)
				rowBudget = &available
			}
			if err := chargeRecord(rowBudget, rowKeys, values); err != nil {
				yield(normalizedRecord{}, err)
				return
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

func chargeRecord(budget *materialBudget, keys []string, values []any) error {
	if err := budget.charge(recordBaseBytes); err != nil {
		return err
	}
	for i, key := range keys {
		var value any
		if i < len(values) {
			value = values[i]
		}
		if err := budget.chargeField(key, value); err != nil {
			return err
		}
	}
	return nil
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

func uniqueHeaders(headers []string, original []int, remaining int) ([]string, error) {
	// Check minimum final key bytes before allocating result slices or maps.
	// Empty headers expand to at least "column_N" (8+ bytes).
	available := remaining
	for _, header := range headers {
		minLen := max(len(header), 8)
		if minLen > available {
			return nil, ErrLimitExceeded
		}
		available -= minLen
	}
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
				suffix := strconv.Itoa(n)
				if len(base) >= remaining || len(suffix) > remaining-len(base)-1 {
					return nil, ErrLimitExceeded
				}
				candidate = base + "_" + suffix
				n++
				if !used[candidate] {
					break
				}
			}
			suffixes[base] = n
		}
		if len(candidate) > remaining {
			return nil, ErrLimitExceeded
		}
		remaining -= len(candidate)
		result[i] = candidate
		used[candidate] = true
	}
	return result, nil
}
