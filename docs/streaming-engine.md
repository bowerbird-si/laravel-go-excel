# Streaming engine

Use the low-level OpenSpout-style `XLSXReader`, `XLSXWriter`, `CSVReader`, and `CSVWriter` types directly when you need cell-level control over styles, borders, hyperlinks, comments, sheet views, filters, or merged ranges.

## Cells and rows

`excel.Cell` holds a `Kind` (`CellEmpty`, `CellString`, `CellNumeric`, `CellBoolean`, `CellDateTime`, `CellDateInterval`, `CellFormula`, or `CellError`), its `Value`, optional `ComputedValue` (cached formula result on read), and optional `Style`, `Comment`, and `Hyperlink`.

Construct cells with typed helpers or `CellFromValue`:

```go
row := excel.Row{
	Cells: []excel.Cell{
		excel.StringCell("Total"),
		excel.FormulaCell("=SUM(B2:B10)").WithStyle(&excel.Style{
			FontBold:     true,
			NumberFormat: "#,##0.00",
		}),
	},
	Height:       22,
	OutlineLevel: 1,
}
```

`CellFromValue` keeps strings starting with `=` as `CellString` by default (`WithDetectFormulas(false)`). Pass `excel.WithDetectFormulas(true)` or construct `excel.FormulaCell` directly when you want a live formula cell.

## Streaming XLSX writer

`NewXLSXWriter(w, opts)` and `CreateXLSXFile(path, opts)` stream worksheet `<row>` XML into private `0600` temporary files and assemble the ZIP archive on `Close()`. `MaxScratchBytes` bounds worksheet scratch files across all sheets.

Start from `excel.DefaultXLSXWriterOptions()` to preserve defaults (`ShouldUseInlineStrings: true`, `ShouldCreateNewSheetsAutomatically: true`, `CompressionLevel: flate.DefaultCompression`).

- **Strings storage:** `ShouldUseInlineStrings: true` writes `<c t="inlineStr">`. Set `ShouldUseInlineStrings: false` to emit `xl/sharedStrings.xml` (recommended when targeting Apple Numbers or iOS previewers). Shared-string mode retains distinct strings in memory until `Close()`.
- **Workbook metadata and layout:** configure `Properties` (title, creator, subject, custom properties), `FallbackStyle`, `Date1904`, `PageSetup`, `PageMargin`, `HeaderFooter`, `WorkbookProtection`, and `SheetProtection`.
- **Per-sheet features:** call `AddSheet(name, sheetOpts)` or methods on the active `*excel.XLSXWriteSheet`:
  - `SetName` (validates <= 31 characters, unique case-insensitively, no `\ / ? * : [ ]`, no leading/trailing `'`, and not `"History"`).
  - Set `View` and `AutoFilter` in the `excel.SheetOptions` passed to `AddSheet`. For an existing sheet, use the `sheet.Configure(func(o *excel.SheetOptions) { ... })` callback to set those fields. Views support freeze rows and columns, `RightToLeft`, zoom, gridlines, headers, and zero values. Filters use zero-based columns and one-based rows.
  - `MergeCells` via `XLSXWriterOptions.MergeCells` or `SheetOptions.MergeCells`.
  - Column widths, hidden, collapsed, and outline levels (`0..7`), plus `SummaryRowsBelowDetail` and `SummaryColumnsRightOfDetail`.
- **Styles, borders, hyperlinks, and comments:** attach `*excel.Style` (fonts, colors, fills, borders, horizontal/vertical alignment, text wrap, text rotation, shrink-to-fit, Excel number/date formats), `*excel.Hyperlink` (`HyperlinkToURL`, `HyperlinkToCell`, `HyperlinkToSheet` with `WithTooltip`), and `*excel.Comment` (`TextRun` spans) to individual cells.

## Streaming XLSX reader

`OpenXLSXFile(path, opts)`, `OpenXLSXFileNoFollow(path, opts)`, and `NewXLSXReader(r, size, opts)` validate the ZIP archive and workbook metadata upfront, then stream each sheet's rows lazily via `sheet.Rows() iter.Seq2[excel.IndexedRow, error]`.

- Sheet metadata: `sheet.Name()`, `sheet.Index()` (1-based), `sheet.IsVisible()`, `sheet.IsActive()`, and `sheet.ColumnWidths()`.
- Date handling: `reader.Date1904()` reflects `workbookPr/@date1904`. By default date-formatted numeric cells decode to `time.Time` (UTC); set `XLSXReaderOptions{ShouldFormatDates: true}` to receive formatted date strings instead.
- Empty rows: `ShouldPreserveEmptyRows: false` (default) skips blank and missing sparse rows; set `true` to receive them.
- Phonetic runs (`<rPh>`) inside shared and inline strings are skipped so East Asian spreadsheets decode cleanly.

## Streaming CSV reader and writer

`NewCSVReader(r, opts)`, `OpenCSVFile(path, opts)`, and `OpenCSVFileNoFollow(path, opts)` stream RFC 4180 records via `Rows() iter.Seq2[excel.IndexedRow, error]`. They support arbitrary single-rune `FieldDelimiter` and `FieldEnclosure`, strip UTF-8 and UTF-16 BOMs, and decode `UTF-8`, `UTF-16LE`, `UTF-16BE`, `ISO-8859-1` (`LATIN1`), `ISO-8859-15`, `WINDOWS-1252` (`CP1252`), `GBK`, `GB18030`, `SHIFT-JIS`, `EUC-JP`, `EUC-KR`, and `BIG5`.

`NewCSVWriter(w, opts)` and `CreateCSVFile(path, opts)` default to comma delimiter, double-quote enclosure, UTF-8 BOM enabled (`ShouldAddBOM: true`), and LF (`"\n"`) line endings. Set `EOL: "\r\n"` for RFC 4180 CRLF output and `EscapeFormulas: true` to prefix formula-leading string cells with `'`.
