# Security

Trust boundaries, default zip-bomb, XML, and formula-injection protections enforced by `laravel-go-excel`, and the controls your application must still provide.

To report a security vulnerability privately, see [`SECURITY.md`](../SECURITY.md). For the full engineering threat model, see [`design/threat-model.md`](../design/threat-model.md).

## Trust boundaries

- **Untrusted inputs:** uploaded spreadsheet bytes, filenames, MIME types, ZIP directory structures, OOXML XML parts, CSV streams, and cell strings originating from users or third-party data sources.
- **Trusted inputs:** application-supplied `Limits`, `laravelexcel.Config`, `Export` destination filesystem paths, and explicit `excel.FormulaCell` expressions. Never pass a user-controlled filesystem path directly to `Export`.

## Protections enforced by default

### Zip-bomb and archive hardening

Before allocating ZIP file metadata, `NewXLSXReader` pre-scans the ZIP central directory and enforces `Limits.MaxArchiveBytes` (50 MiB) and `Limits.MaxZipEntries` (1,000). While streaming any entry, a counting reader tracks actual decompressed bytes and enforces `MaxEntryBytes` (100 MiB), `MaxTotalUncompressedBytes` (250 MiB), and `MaxCompressionRatio` (100x above a 1 MiB floor), without trusting ZIP header sizes alone. Every entry is also verified against its expected size and CRC-32 at EOF.

Archive paths reject `..` traversal, leading `/` or `\`, NUL bytes, Windows drive prefixes, duplicate case-insensitive entries, and `TargetMode="External"` XML part relationships.

### XXE and XML resource caps

Every OOXML XML part is decoded with Go's `encoding/xml.Decoder` (`Strict: true`, `Entity: nil`, `AutoClose: nil`). Any `xml.Directive` token (`<!DOCTYPE>`, `<!ENTITY>`) is immediately rejected with `excel.ErrUnsafeXML`. Streaming reads enforce `MaxXMLDepth` (64), `MaxCellBytes` (1 MiB), `MaxSharedStrings` (2,000,000 entries / 64 MiB), `MaxStyles` (65,536 entries), `MaxColumns` (16,384), `MaxRows` (1,048,576), and `MaxSheets` (256). Out-of-range cell coordinates such as `XFE1` or `A1048577` are rejected before allocating padding cells.

### Formula injection defense (CWE-1236)

`FastExcel.EscapeFormulas` defaults to `true` (a deliberate security divergence from PHP `rap2hpoutre/fast-excel`):

- **XLSX exports:** string scalars starting with `=` are written as explicit text cells (`inlineStr` or `sharedStrings`), never as live `<f>` formula elements.
- **CSV exports:** string cells whose first character or first non-whitespace character is `=`, `+`, `-`, `@`, `\t`, or `\r` are prefixed with `'`, while numeric cells (such as `-42` or `-3.5`) remain raw numbers.

Call `EscapeFormulas(false)` only for trusted data, or pass explicit `excel.FormulaCell` values for application-authored XLSX formulas.

### Safe file opens and private temporary files

On Unix systems, file readers open paths with `O_NONBLOCK|O_CLOEXEC` and verify `fstat` regular-file status so FIFOs, directories, and device nodes cannot block workers. `laravelexcel.ImportUpload*` additionally sets `O_NOFOLLOW` and sniffs the spreadsheet format from the same opened file descriptor, avoiding TOCTOU symlink swaps on temporary upload paths.

The streaming XLSX writer creates private `0700` scratch directories and `0600` worksheet scratch files, removing them on `Close()` and on error paths.

### Download header sanitization

`laravelexcel.Download*` strips directory paths, CR/LF, NUL, quotes, and control characters from download filenames, emits an RFC 6266 / RFC 5987 `Content-Disposition: attachment` header with ASCII fallback and UTF-8 `filename*`, sets exact XLSX or CSV `Content-Type` headers, and always sets `X-Content-Type-Options: nosniff`.

## What your application must still do

- **Bound HTTP request sizes:** configure Laravel for Go's multipart upload limits so oversized requests are rejected before hitting disk.
- **Tighten `Limits` for untrusted endpoints:** lower `MaxArchiveBytes`, `MaxRows`, and `MaxTotalUncompressedBytes` via `EXCEL_MAX_*` or `WithLimits` when an upload route only expects small tables.
- **Validate imported business data:** `laravel-go-excel` safely parses spreadsheet bytes into Go values; your application must still validate domain fields, types, and authorization before writing imported rows to a database.
- **Never trust user paths in `Export`:** generate server-side paths or stream directly to HTTP with `laravelexcel.Download`.
- **Keep fuzzing in CI:** five native Go fuzz targets (`FuzzOpenXLSX`, `FuzzParseCSV`, `FuzzParseCellRef`, `FuzzDetectFormat`, and `laravelexcel.FuzzSanitizeDownloadFilename`) cover every untrusted input parser.
