# Configuration

Configure application-wide defaults for `laravelexcel` with `EXCEL_*` environment variables or `laravelexcel.New` callbacks, tune `excel.Limits` for untrusted inputs, and match exported sentinel errors.

## Laravel package configuration

`laravelexcel.New(configure...)` reads `EXCEL_*` environment variables first, runs each `configure` callback in order, and validates the resulting `laravelexcel.Config` before the application starts. Invalid environment values or a non-existent `TempDir` fail startup immediately.

| Environment variable | `Config` field | Default | Notes |
| --- | --- | --- | --- |
| `EXCEL_ESCAPE_FORMULAS` | `EscapeFormulas` | `true` | Applies to XLSX and CSV unless overridden |
| `EXCEL_ESCAPE_CSV_FORMULAS` | `EscapeCSVFormulas` | unset (`*bool`) | Overrides CSV formula escaping independently |
| `EXCEL_CSV_DELIMITER` | `CSVDelimiter` | `,` | Single rune; `\t` selects tab |
| `EXCEL_CSV_ENCLOSURE` | `CSVEnclosure` | `"` | Single rune, distinct from delimiter |
| `EXCEL_CSV_ENCODING` | `CSVEncoding` | `UTF-8` | Import character encoding |
| `EXCEL_CSV_BOM` | `CSVAddBOM` | `true` | Emit UTF-8 BOM on CSV export |
| `EXCEL_CSV_EOL` | `CSVEOL` | `\n` | `\n` (LF) or `\r\n` (CRLF) |
| `EXCEL_INLINE_STRINGS` | `UseInlineStrings` | `true` | `false` writes `xl/sharedStrings.xml` |
| `EXCEL_MAX_SCRATCH_BYTES` | `MaxScratchBytes` | `536870912` (512 MiB) | Serialized worksheet bytes across all scratch files |
| `EXCEL_PRESERVE_IMPORTED_FORMULAS` | `PreserveImportedFormulas` | `false` | Emit formulas read from XLSX. Enable for trusted workbooks |
| `EXCEL_TEMP_DIR` | `TempDir` | `""` (OS temp dir) | Must be an existing directory when set |

For the core package, set `excel.XLSXWriterOptions.MaxScratchBytes` and `excel.XLSXWriterOptions.PreserveImportedFormulas` directly. A zero scratch limit uses the default. Inline-string mode is the default and streams worksheet rows to private scratch files. Shared-string mode also holds distinct strings in memory until `Close()`.

## Resource limits (`excel.Limits`)

Every reader and `FastExcel` import enforces `excel.Limits`. Zero fields fall back to `excel.DefaultLimits()`; negative values fail validation with `excel.ErrInvalidOption`.

| Environment variable | `Limits` field | Default | Purpose |
| --- | --- | --- | --- |
| `EXCEL_MAX_ARCHIVE_BYTES` | `MaxArchiveBytes` | `52428800` (50 MiB) | Maximum raw XLSX archive size |
| `EXCEL_MAX_ZIP_ENTRIES` | `MaxZipEntries` | `1000` | Maximum ZIP central directory entries |
| `EXCEL_MAX_ENTRY_BYTES` | `MaxEntryBytes` | `104857600` (100 MiB) | Maximum decompressed bytes per ZIP entry |
| `EXCEL_MAX_TOTAL_UNCOMPRESSED_BYTES` | `MaxTotalUncompressedBytes` | `262144000` (250 MiB) | Maximum decompressed bytes across unique entries |
| `EXCEL_MAX_COMPRESSION_RATIO` | `MaxCompressionRatio` | `100` | Maximum uncompressed-to-compressed ratio |
| `EXCEL_RATIO_CHECK_FLOOR_BYTES` | `RatioCheckFloorBytes` | `1048576` (1 MiB) | Minimum entry size before ratio check applies |
| `EXCEL_MAX_ROWS` | `MaxRows` | `1048576` | Maximum physical rows per sheet |
| `EXCEL_MAX_COLUMNS` | `MaxColumns` | `16384` | Maximum columns per row (Excel `XFD`) |
| `EXCEL_MAX_CELLS` | `MaxCells` | `5000000` | Logical cells across visited sheets, including sparse padding and emitted gap rows |
| `EXCEL_MAX_HEADER_BYTES` | `MaxHeaderBytes` | `4194304` (4 MiB) | Normalized header key bytes per sheet, including deduplication suffixes |
| `EXCEL_MAX_MATERIALIZED_BYTES` | `MaxMaterializedBytes` | `134217728` (128 MiB) | Estimated FastExcel import collection bytes across sheets, or per record for lazy imports |
| `EXCEL_MAX_SHEETS` | `MaxSheets` | `256` | Maximum worksheets per workbook |
| `EXCEL_MAX_CELL_BYTES` | `MaxCellBytes` | `1048576` (1 MiB) | Maximum decoded bytes per cell or XML token |
| `EXCEL_MAX_CSV_RECORD_BYTES` | `MaxCSVRecordBytes` | `4194304` (4 MiB) | Maximum decoded bytes per CSV record |
| `EXCEL_MAX_SHARED_STRINGS` | `MaxSharedStrings` | `2000000` | Maximum entries in `xl/sharedStrings.xml` |
| `EXCEL_MAX_SHARED_STRINGS_BYTES` | `MaxSharedStringsBytes` | `67108864` (64 MiB) | Maximum decoded bytes in `xl/sharedStrings.xml` |
| `EXCEL_MAX_STYLES` | `MaxStyles` | `65536` | Maximum combined `numFmt` and `cellXfs` entries |
| `EXCEL_MAX_XML_DEPTH` | `MaxXMLDepth` | `64` | Maximum XML element nesting depth |

## Sentinel errors

Match every error with `errors.Is`:

| Sentinel | Meaning |
| --- | --- |
| `excel.ErrUnsupportedFormat` | Format is not supported (including `.ods` or unknown download extensions) |
| `excel.ErrZipBomb` | Archive size, entry count, entry size, total size, or compression ratio exceeded |
| `excel.ErrUnsafeXML` | XML contained `<!DOCTYPE>` / `<!ENTITY>` or exceeded depth/token limits |
| `excel.ErrInvalidArchive` | Malformed ZIP, missing OOXML parts, traversal/duplicate path, or external part target |
| `excel.ErrLimitExceeded` | Spreadsheet limit exceeded, including logical cells, header bytes, materialization, and XLSX scratch space |
| `excel.ErrEncryptedFile` | Password-encrypted OLE2/CFB or encrypted ZIP entry |
| `excel.ErrInvalidSheetName` | Blank, > 31 runes, forbidden characters, leading/trailing `'`, `"History"`, or duplicate name |
| `excel.ErrSheetNotFound` | Requested sheet name or index was not found |
| `excel.ErrInvalidColumnRef` | Invalid, out-of-range, empty, or duplicate column reference |
| `excel.ErrMultipleSheetsUnsupported` | More than one sheet exported to CSV |
| `excel.ErrTransposeLazyUnsupported` | `Transpose()` combined with `ImportLazy` |
| `excel.ErrInvalidOption` | Negative limit, invalid EOL/delimiter, invalid `AutoSizeColumns` bounds, or nil argument |
| `excel.ErrNonRegularFile` | Target path is a FIFO, directory, device, or rejected symlink |
| `excel.ErrWriterNotOpened` | Write attempted on a closed or uninitialized writer |
| `excel.ErrWriterAlreadyOpened` | Writer opened twice |
| `excel.ErrReaderNotOpened` | Read attempted on a closed or uninitialized reader |
