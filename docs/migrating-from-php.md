# Migrating from PHP

Map `rap2hpoutre/fast-excel` v5.18.0 and `openspout/openspout` v5.16.0 calls, options, and Laravel integrations to Go, and review every deliberate difference before switching.

## Side-by-side examples

### Export and download from a controller

PHP:

```php
use Rap2hpoutre\FastExcel\FastExcel;

return (new FastExcel($users))
    ->headerStyle((new Style())->setFontBold())
    ->autoSizeColumns()
    ->download('users.xlsx', function ($user) {
        return $user->active ? ['Name' => $user->name, 'Email' => $user->email] : null;
    });
```

Go:

```go
return laravelexcel.DownloadWithCallback(
	r.Context(),
	"users.xlsx",
	users,
	func(user User) (excel.OrderedRow, bool) {
		if !user.Active {
			return nil, false
		}
		return excel.OrderedRow{
			{Name: "Name", Value: user.Name},
			{Name: "Email", Value: user.Email},
		}, true
	},
	func(fx *excel.FastExcel) {
		fx.HeaderStyle(&excel.Style{FontBold: true}).AutoSize()
	},
)
```

### Chunked import with headers

PHP:

```php
$chunk = (new FastExcel)
    ->headerRow(1)
    ->startRow(2 + ($page * 1000))
    ->limitRows(1000)
    ->import('users.xlsx');
```

Go:

```go
chunk, err := excel.New().
	HeaderRow(1).
	StartRow(2 + page*1000).
	LimitRows(1000).
	Import("users.xlsx")
```

## API mapping

| PHP (`rap2hpoutre/fast-excel` / `openspout`) | Go (`excel` / `laravelexcel`) |
| --- | --- |
| `FastExcelServiceProvider` | `laravelexcel.New(configure...)` in `laravel.Options.Packages` |
| `fastexcel($data)` / `FastExcel::data($data)` | `laravelexcel.From(ctx)`, `laravelexcel.Data(ctx, data)`, or `excel.New(data)` |
| `(new FastExcel($rows))->export($path, $cb)` | `excel.New(rows).Export(path)` / `ExportWithCallback(path, fn)` |
| `(new FastExcel($rows))->download($name, $cb)` | `laravelexcel.Download(ctx, name, rows)` / `DownloadWithCallback` |
| `(new FastExcel)->import($uploadedFile)` | `laravelexcel.ImportUpload(ctx, form.File)` |
| `(new FastExcel)->importLazy($path, $cb)` | `fx.ImportLazy(path)` / `fx.ImportLazyWithCallback(path, fn)` |
| `(new FastExcel)->importSheets($path, $cb)` | `fx.ImportSheets(path)` / `fx.ImportSheetsWithCallback(path, fn)` |
| `SheetCollection` | `excel.SheetCollection` (`[]excel.SheetData`) |
| `sheet(3)` / `sheet('Users')` | `fx.Sheet(3)` / `fx.SheetByName("Users")` |
| `withoutHeaders()` | `fx.WithoutHeaders()` |
| `withSheetsNames()` / `withSheetContext()` | `fx.WithSheetsNames()` / `fx.WithSheetContext()` |
| `startRow($n)` / `headerRow($n)` / `limitRows($n)` | `fx.StartRow(n)` / `fx.HeaderRow(n)` / `fx.LimitRows(n)` |
| `limitColumns('H')` / `onlyColumns(['A', 3])` | `fx.LimitColumns("H")` / `fx.OnlyColumns("A", 3)` |
| `transpose()` | `fx.Transpose()` (`ImportTransposed` for transposed import) |
| `configureCsv($delim, $enc, $charset, $bom)` | `fx.ConfigureCSV(delim, enc, charset, bom)` |
| `configureWriterUsing($cb)` | `fx.ConfigureWriter(fn)` |
| `configureOptionsUsing($cb)` | `fx.ConfigureOptions(fn)` / `ConfigureXLSXReader` / `ConfigureXLSXWriter` |
| `headerStyle` / `rowsStyle` | `fx.HeaderStyle(s)` / `fx.RowsStyle(s)` |
| `setHeaderColumnStyles` / `setColumnStyles` | `fx.HeaderColumnStyles(m)` / `fx.ColumnStyles(m)` |
| `hideColumnsPrefixedWith('_')` | `fx.HideColumnsPrefixedWith("_")` |
| `stringValues()` / `setColumnFormat(...)` | `fx.StringValues()` / `fx.ColumnFormat(m)` |
| `escapeFormulas()` | Enabled by default; `fx.EscapeFormulas(false)` opts out |
| `rightToLeft()` / `autoSizeColumns()` | `fx.RightToLeft()` / `fx.AutoSize()` / `fx.AutoSizeColumns(true, max, min)` |
| `OpenSpout\Reader\XLSX\Reader` / `Writer` | `excel.OpenXLSXFile` / `excel.NewXLSXReader` / `excel.NewXLSXWriter` |
| `OpenSpout\Reader\CSV\Reader` / `Writer` | `excel.OpenCSVFile` / `excel.NewCSVReader` / `excel.NewCSVWriter` |

## Deliberate differences from PHP

Every `diverged` ability recorded in [`parity.toml`](../parity.toml):

1. **`fastexcel.facade`:** Go has no global static facades. Call `laravelexcel.From(ctx)`, `laravelexcel.Data(ctx, data)`, `laravelexcel.Download`, and `laravelexcel.ImportUpload` instead.
2. **`export.escape_formulas_default`:** `FastExcel` escapes formulas by default (`EscapeFormulas` defaults to `true`, unlike PHP's `false`): XLSX writes string scalars as text cells (never `<f>`), and CSV prefixes string values whose first character or first non-whitespace character is `=`, `+`, `-`, `@`, `\t`, or `\r` with `'` while leaving numeric cells raw. Pass `EscapeFormulas(false)` or explicit `excel.FormulaCell` values when live formulas are intentional.
3. **`export.ods` and `import.ods`:** OpenDocument Spreadsheet (`.ods`) files are detected by format sniffing and return `excel.ErrUnsupportedFormat`. ODS support is deferred to a future release.
4. **`import.configure_reader_deprecated`:** PHP's deprecated `configureReaderUsing()` no-op is omitted. Use `ConfigureXLSXReader` or `ConfigureOptions` instead.
5. **`engine.xlsx_encryption`:** Password-encrypted OOXML/CFB workbooks are detected and return `excel.ErrEncryptedFile`. Encryption and decryption are deferred to a future release.
6. **`engine.xlsx_data_validation_and_comments`:** XLSX cell comments are supported on write (`excel.Comment` / `excel.TextRun`); XLSX data validation rules and embedded images (`ImageCell`) are deferred to a future release.

### CSV and XLSX normalization

- CSV uses RFC 4180 minimal quoting. Fields containing the delimiter, enclosure, CR, or LF are quoted. A single empty field is quoted to distinguish it from a blank row. Spaces alone leave a field unquoted, whereas PHP's `fputcsv` quotes fields with spaces.
- UTF-16LE CSV imports treat a final record separator as the end of the last row. PHP's `fgetcsv` can report an extra empty record. Explicit blank records are available when `ShouldPreserveEmptyRows` is enabled.
- An XLSX formula without a cached `<v>` has a `nil` computed value. PHP can return `0` or `""`. On export, imported XLSX formulas write their cached values by default. Set `XLSXWriterOptions.PreserveImportedFormulas` for trusted workbooks.
- Trailing empty XLSX cells may be omitted. An XLSX row extends through its last encoded cell, with empty cells inserted for gaps before it. FastExcel fills missing fields under the selected headers with `nil`.
- `Transpose().Import(path)` returns `[]Record` keyed by stringified row index (`"0"`, `"1"`, …). Use `ImportTransposed(path)` to retain the original header labels as keys in a `map[string][]any`.

## Migration traps

- **Go map iteration order:** PHP associative arrays preserve insertion order, whereas Go `map[string]any` (`excel.Record`) does not. `FastExcel` sorts map keys alphabetically for determinism; use `excel.OrderedRow` or Go structs when you need an exact column order.
- **Upload lifetime:** Consume `laravelexcel.ImportUploadLazy` before the HTTP handler returns; Laravel deletes the temporary upload file once the response finishes.
- **Resource limits on huge workbooks:** `excel.DefaultLimits()` caps archives at 50 MiB, entries at 100 MiB, total uncompressed size at 250 MiB, and shared strings at 64 MiB. Raise limits explicitly via `WithLimits` or `EXCEL_MAX_*` environment variables only for trusted large files.
