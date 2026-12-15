# Security

Trust boundaries, default zip-bomb, XML, and formula-injection protections enforced by `laravel-go-excel`, and the controls your application must still provide.

To report a security vulnerability privately, see [`SECURITY.md`](../SECURITY.md). For the full engineering threat model, see [`design/threat-model.md`](../design/threat-model.md).

## Trust boundaries

- **Untrusted inputs:** uploaded spreadsheet bytes, filenames, MIME types, ZIP directory structures, OOXML XML parts, CSV streams, and cell strings originating from users or third-party data sources.
- **Trusted inputs:** application-supplied `Limits`, `laravelexcel.Config`, `Export` destination filesystem paths, and explicit `excel.FormulaCell` expressions. Never pass a user-controlled filesystem path directly to `Export`.

## Protections enforced by default

### Zip-bomb and archive hardening

Before allocating ZIP file metadata, `NewXLSXReader` and upload format sniffing pre-scan the central directory using the configured `MaxArchiveBytes` (50 MiB) and `MaxZipEntries` (1,000). The scan checks for a unique end record, consistent ZIP64 metadata, and disjoint compressed extents. While reading an entry, the guard checks actual decoded bytes against `MaxEntryBytes` (100 MiB) and `MaxTotalUncompressedBytes` (250 MiB). For DEFLATE, it checks the ratio of decoded bytes to consumed compressed bytes using `MaxCompressionRatio` (100× above the 1 MiB floor). Entries read through EOF are checked against the declared size and CRC-32. DEFLATE entries read through EOF must consume the full declared compressed extent.

Archive paths reject `..` traversal, leading `/` or `\`, NUL bytes, Windows drive prefixes, duplicate case-insensitive entries, and `TargetMode="External"` XML part relationships.

### XXE and XML resource caps

OOXML parts the reader parses pass through guarded XML decoding. The decoder rejects directives such as `<!DOCTYPE>` and `<!ENTITY>` with `excel.ErrUnsafeXML`. The guards cap raw token bytes, nesting depth, and attributes per element. `MaxCellBytes` (1 MiB) also bounds decoded element names, aggregate attributes, text, comments, and processing instructions. Shared strings, styles, rows, columns, and sheets have separate limits.

### Import and export resource use

`MaxCells` (5,000,000) limits logical cells across the workbook, including sparse cell padding and emitted gap rows. Coordinates and the logical-cell budget are checked before padding. `MaxHeaderBytes` (4 MiB) limits normalized headers per sheet, including deduplication suffixes.

Eager imports such as `Import`, `ImportSheets`, and `ImportTransposed` materialize results in memory. `MaxMaterializedBytes` (128 MiB) budgets the estimated collection size across sheets, including map overhead and key and value bytes. Use `ImportLazy` to stream records with memory that stays constant with row count when the consumer discards processed rows. Workbook metadata and XLSX shared strings still occupy memory within their own limits. Callbacks run application code and can allocate additional memory.

XLSX export in inline-string mode streams worksheet rows to private scratch files with a combined `XLSXWriterOptions.MaxScratchBytes` ceiling of 512 MiB by default. Shared-string export (`ShouldUseInlineStrings: false`) additionally retains distinct strings in memory until `Close()`.

For the environment variables `EXCEL_MAX_CELLS`, `EXCEL_MAX_HEADER_BYTES`, `EXCEL_MAX_MATERIALIZED_BYTES`, `EXCEL_MAX_SCRATCH_BYTES`, and `EXCEL_PRESERVE_IMPORTED_FORMULAS`, see [Configuration](configuration.md).

### Formula injection defense (CWE-1236)

`FastExcel.EscapeFormulas` defaults to `true` (a deliberate security divergence from PHP `rap2hpoutre/fast-excel`):

- **XLSX exports:** string scalars starting with `=` are written as explicit text cells (`inlineStr` or `sharedStrings`). Formulas read from XLSX are exported as their cached values by default. Set `XLSXWriterOptions.PreserveImportedFormulas` to re-export live formulas from trusted workbooks.
- **CSV exports:** string cells whose first character or first non-whitespace character is `=`, `+`, `-`, `@`, `\t`, or `\r` are prefixed with `'`, while numeric cells (such as `-42` or `-3.5`) remain raw numbers.

Call `EscapeFormulas(false)` only for trusted data, or pass explicit `excel.FormulaCell` values for application-authored XLSX formulas.

### Safe file opens and private temporary files

On Unix systems, file readers open paths with `O_NONBLOCK|O_CLOEXEC` and verify `fstat` regular-file status so FIFOs, directories, and device nodes cannot block workers. `laravelexcel.ImportUpload*` additionally sets `O_NOFOLLOW` and sniffs the spreadsheet format from the same opened file descriptor, avoiding TOCTOU symlink swaps on temporary upload paths.

The streaming XLSX writer creates private `0700` scratch directories and `0600` worksheet scratch files, removing them on `Close()` and on error paths.

### Download header sanitization

`laravelexcel.Download*` strips directory paths, quotes, and Unicode control and format characters from download filenames, emits an RFC 6266 / RFC 5987 `Content-Disposition: attachment` header with ASCII fallback and UTF-8 `filename*`, sets exact XLSX or CSV `Content-Type` headers, and always sets `X-Content-Type-Options: nosniff`.

## What your application must still do

- **Bound HTTP request sizes:** configure Laravel for Go's multipart upload limits so oversized requests are rejected before hitting disk.
- **Tighten `Limits` for untrusted endpoints:** lower `MaxArchiveBytes`, `MaxRows`, and `MaxTotalUncompressedBytes` via `EXCEL_MAX_*` or `WithLimits` when an upload route only expects small tables.
- **Validate imported business data:** `laravel-go-excel` safely parses spreadsheet bytes into Go values; your application must still validate domain fields, types, and authorization before writing imported rows to a database.
- **Never trust user paths in `Export`:** generate server-side paths or stream directly to HTTP with `laravelexcel.Download`.
- **Keep fuzzing in CI:** five native Go fuzz targets (`FuzzOpenXLSX`, `FuzzParseCSV`, `FuzzParseCellRef`, `FuzzDetectFormat`, and `laravelexcel.FuzzSanitizeDownloadFilename`) cover every untrusted input parser.
