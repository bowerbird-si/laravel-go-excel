# Migrating from PHP

This page lists each rap2hpoutre/fast-excel call and its Go equivalent, for code moving from PHP.

| PHP | Go |
| --- | --- |
| `fastexcel($data)` | `laravelexcel.Data(ctx, data)` |
| `Facades\FastExcel` | `laravelexcel.From(ctx)` resolves a fresh instance from the app. |
| `configureReaderUsing()` | `ConfigureXLSXReader` and `ConfigureOptions` apply reader options. |

## File and formula behavior

ODS import and export return `ErrUnsupportedFormat`. Opening an encrypted XLSX
workbook returns `ErrEncryptedFile`. XLSX export writes cell comments. Data
validation rules and embedded images are deferred.

XLSX strings beginning with `=` stay as text by default. CSV export prefixes
formula-like strings with an apostrophe. Use `EscapeFormulas(false)` for raw
output or `FormulaCell` to write an explicit XLSX formula.

The XLSX reader follows OpenSpout's 1900 date conversion before Excel's
fictitious leap day, so serial 59 reads as 1900-02-27. The standalone
`ExcelSerialToTime` helper maps serial 59 to Excel's 1900-02-28.
