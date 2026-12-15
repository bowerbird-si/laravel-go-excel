# Troubleshooting

Diagnose and resolve common `laravel-go-excel` errors: archive and XML rejections, resource limits, formula escaping, encoding mismatches, download validation, and startup failures.

## Archive and XML errors

### `excel.ErrZipBomb` on a large legitimate workbook

- **Cause:** The `.xlsx` file exceeded one of `Limits.MaxArchiveBytes` (50 MiB), `MaxZipEntries` (1,000), `MaxEntryBytes` (100 MiB), `MaxTotalUncompressedBytes` (250 MiB), or `MaxCompressionRatio` (100x above 1 MiB). Very repetitive spreadsheets can exceed 100x DEFLATE compression.
- **Fix:** For trusted inputs, raise the specific limit with `fx.WithLimits(limits)` or the matching `EXCEL_MAX_*` environment variable. Keep default limits for untrusted uploads.

### `excel.ErrUnsafeXML` when importing an XLSX file

- **Cause:** An XML part inside the workbook contained an XML directive (`<!DOCTYPE>` or `<!ENTITY>`), exceeded `MaxXMLDepth` (64), or had a text/attribute token larger than `MaxCellBytes` (1 MiB).
- **Fix:** Reject untrusted files with directives. If a trusted spreadsheet has a very large text cell, raise `Limits.MaxCellBytes`.

### `excel.ErrInvalidArchive` on import

- **Cause:** The file is not a valid ZIP archive, is missing required OOXML relationships (`_rels/.rels`, workbook, or sheet parts), contains duplicate or traversal paths (`..`, leading `/`, `\`), or uses `TargetMode="External"` on a workbook relationship.
- **Fix:** Verify the file opens in Excel or LibreOffice and is actually `.xlsx` (not legacy binary `.xls` or HTML renamed to `.xlsx`).

### `excel.ErrEncryptedFile`

- **Cause:** The workbook is an OLE2/CFB password-encrypted `.xlsx` file or contains encrypted ZIP entries.
- **Fix:** Decrypt the file before importing; OOXML encryption is not yet supported in v0.1.0.

## Format, sheet, and column errors

### `excel.ErrUnsupportedFormat` on import or download

- **Cause:** The input or download filename uses `.ods` or an unrecognized extension.
- **Fix:** Use `.xlsx` or `.csv`. For `laravelexcel.Download`, ensure the filename ends with `.xlsx` or `.csv`.

### `excel.ErrMultipleSheetsUnsupported` when exporting CSV

- **Cause:** A `SheetCollection` containing more than one sheet was exported to `.csv`.
- **Fix:** Export multi-sheet `SheetCollection` values to `.xlsx`, or export each sheet to its own `.csv` file. A single-sheet `SheetCollection` is accepted by CSV export.

### `excel.ErrInvalidSheetName`

- **Cause:** A worksheet name is empty, exceeds 31 characters, starts or ends with `'`, contains `\ / ? * : [ ]`, equals `"History"` (case-insensitive), or duplicates another tab name.
- **Fix:** Sanitize or shorten tab names before creating the `SheetCollection` or calling `SetName`.

### `excel.ErrInvalidColumnRef` with `LimitColumns` or `OnlyColumns`

- **Cause:** A column index was `<= 0` or `> 16384`, a reference string was not pure letters (`A`..`XFD`), or `OnlyColumns` received an empty list or duplicate columns (such as `"A"` and `1`).
- **Fix:** Pass unique 1-based column indexes or valid Excel letters, or pass `nil` to clear the filter.

### `excel.ErrTransposeLazyUnsupported`

- **Cause:** `Transpose()` was combined with `ImportLazy`.
- **Fix:** Use `ImportTransposed(path)` instead; transposing requires reading every row into memory.

## Formula escaping, dates, and encodings

### Formulas appear as literal text or CSV strings have a leading `'`

- **Cause:** `FastExcel` enables `EscapeFormulas` by default to prevent formula injection (CWE-1236).
- **Fix:** Pass explicit `excel.FormulaCell("=SUM(A2:A10)")` values for trusted XLSX formulas, or call `fx.EscapeFormulas(false)` / set `EXCEL_ESCAPE_FORMULAS=false` only when exporting trusted data.

### Garbled characters when importing a non-UTF-8 CSV

- **Cause:** The CSV reader defaults to `"UTF-8"`.
- **Fix:** Specify the source encoding with `fx.ConfigureCSV(',', '"', "WINDOWS-1252", false)` (or `"GBK"`, `"UTF-16LE"`, `"ISO-8859-1"`, `"SHIFT-JIS"`, etc.).

## Laravel startup and upload errors

### Application fails to start when `laravelexcel.New()` is registered

- **Cause:** An `EXCEL_*` environment variable is malformed (for example `EXCEL_CSV_EOL` other than `\n`/`\r\n`, `EXCEL_CSV_DELIMITER` equal to `EXCEL_CSV_ENCLOSURE`, negative limits, or `EXCEL_TEMP_DIR` pointing to a missing path or non-directory).
- **Fix:** Check the startup error message and fix the invalid `EXCEL_*` variable or `Config` callback.

### `excel.ErrNonRegularFile` on `ImportUpload` or `ImportFileNoFollow`

- **Cause:** The path points to a symlink, FIFO, directory, or device node rather than a regular file.
- **Fix:** Pass a genuine `*web.Upload` temporary file or regular file path.
