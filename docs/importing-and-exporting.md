# Importing and exporting

Use `excel.FastExcel` for high-level XLSX and CSV imports and exports: streaming row iterators, multi-sheet workbooks, column filtering, header normalization, styling, and column auto-sizing.

## Export row sources

`excel.New(data)` and `fx.Data(data)` accept several Go row sources:

- `[]excel.OrderedRow` (`[]excel.Field`): preserves exact column order in the header row and every data row.
- Struct slices (for example `[]OrderRow`): reads exported fields in declaration order, honoring `excel:"Header"` or `json:"header"` tags and skipping `"-"` tags.
- `[]excel.Record` (`[]map[string]any`): sorts header names alphabetically so exports remain deterministic.
- `[][]any` or `[][]excel.Cell`: writes positional rows.
- `iter.Seq[T]` and `iter.Seq2[T, error]`: streams rows one at a time without materializing the full dataset.
- `excel.SheetCollection`: writes multiple named or unnamed sheets to an XLSX workbook. Passing more than one sheet to CSV returns `excel.ErrMultipleSheetsUnsupported`.

```go
rows := []excel.OrderedRow{
	{{Name: "SKU", Value: "A-100"}, {Name: "Qty", Value: 5}},
	{{Name: "SKU", Value: "B-200"}, {Name: "Qty", Value: 12}},
}
absPath, err := excel.New(rows).Export("inventory.xlsx")
```

Use `ExportWithCallback` or `ExportToWriterWithCallback` to transform or skip rows. A callback may return `row`, `(row, keep)`, `(row, error)`, or `(row, keep, error)`. Returning `keep == false` or `nil` omits the row from the output.

## Export formatting, styles, and layout

- **Hide internal columns:** `HideColumnsPrefixedWith()` drops string keys starting with `"_"` (or custom prefixes such as `HideColumnsPrefixedWith("tmp_")`) from headers and data rows while keeping them available to callbacks.
- **Force text or numbers:** `StringValues()` writes numeric scalars as text cells (preserving leading zeros or long IDs). `ColumnFormat(map[string]excel.ColumnType{"id": excel.ColumnNumber, "phone": excel.ColumnString})` overrides `StringValues()` per column.
- **Formula escaping:** `EscapeFormulas` defaults to `true` for both XLSX (writing string scalars as text cells, never `<f>`) and CSV (prefixing formula-leading string values with `'`, leaving numeric cells raw). Call `EscapeFormulas(false)` to opt out, or pass an explicit `excel.FormulaCell("=SUM(A2:A10)")`.
- **Styles:** `HeaderStyle`, `RowsStyle`, `HeaderColumnStyles`, and `ColumnStyles` style rows and zero-based columns on XLSX exports. Raw `excel.Cell` values pass through with their own styles and inherit unset row-style properties.
- **Auto-size columns:** `AutoSize()` (or `AutoSizeColumns(true, 60, 0)`) measures the widest value per column in O(columns) memory while streaming and writes `<cols>` widths on close. Wrapped columns and empty columns are left untouched.
- **Right-to-left and transpose:** `RightToLeft()` sets `rightToLeft="true"` on every XLSX sheet view. `Transpose()` pivots rows and columns (requires buffering the dataset).
- **CSV options:** `ConfigureCSV(delimiter, enclosure, encoding, bom)` sets delimiter, quote character, import encoding, and export UTF-8 BOM. Use `ConfigureOptions` to adjust `CSVWriter.EOL` (`"\n"` or `"\r\n"`), `XLSXWriter.ShouldUseInlineStrings`, or workbook options.

`ConfigureWriter(fn)` supplies a custom `excel.RowWriter` for exports. The factory receives the export destination `w`, the active options, and the selected format, and FastExcel calls the writer's `Close()`. Returning an `*excel.XLSXWriter` preserves multi-sheet boundaries and sheet names; returning any other `excel.RowWriter` for more than one sheet returns `excel.ErrMultipleSheetsUnsupported`. Return `nil, nil` to use the normal CSV or XLSX writer with the factory’s options.

## Importing files, streams, and multiple sheets

`Import(path)` detects `.xlsx` and `.csv` by extension, MIME type, or content sniffing (`PK` ZIP archives inspect the `mimetype` entry to distinguish ODS from XLSX; plain text falls back to CSV). ODS returns `excel.ErrUnsupportedFormat`.

- **Header normalization:** by default row 1 provides map keys. Empty headers become `column_N` (using the 1-based sheet column index), duplicate headers receive numeric suffixes (`Name`, `Name_2`, `Name_3`), `time.Time` headers format as `2006-01-02 15:04:05`, and short/long rows are padded with `nil` or truncated to match the header length. Formula cells return their cached computed value.
- **Without headers:** `WithoutHeaders()` returns records keyed by `"0"`, `"1"`, and so on.
- **Sheet selection:** `Sheet(2)` selects by 1-based position; `SheetByName("Users")` selects by exact tab name.
- **All sheets:** `ImportSheets(path)` returns `[]excel.ImportedSheet[excel.Record]`. Combine `WithSheetsNames()` to populate tab names and `WithSheetContext()` to pass `(sheetName, row)` to `ImportSheetsWithCallback`.
- **Row and column slicing:**
  - `HeaderRow(1).StartRow(102).LimitRows(100)` reads headers from row 1 and imports 100 data rows starting at row 102 (chunked import).
  - `LimitColumns("H")` or `LimitColumns(8)` truncates each row after column 8 (useful when formatting creates trailing empty columns).
  - `OnlyColumns("A", "B", 8)` keeps only the listed columns in the given order and rejects empty lists or duplicate columns with `excel.ErrInvalidColumnRef`. Setting `OnlyColumns` clears `LimitColumns`, and vice versa.
- **Streaming lazy imports:** `ImportLazy(path)` returns `iter.Seq2[excel.Record, error]`. `ImportLazyWithCallback(path, fn)` returns `iter.Seq2[any, error]`. Both yield one result at a time and close the underlying file when iteration ends or breaks early. `Transpose()` with `ImportLazy` yields `excel.ErrTransposeLazyUnsupported`.

## Error handling

Match failures with `errors.Is` against the exported sentinels in [Configuration](configuration.md#sentinel-errors) and [Troubleshooting](troubleshooting.md).
