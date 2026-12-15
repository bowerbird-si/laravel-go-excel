# Threat model

`laravel-go-excel` reads and writes spreadsheet files (XLSX and CSV) from untrusted uploads, local files, and application data, and streams spreadsheet downloads over HTTP in Laravel for Go.

## Trust boundaries

| Trusted | Untrusted |
| --- | --- |
| Application configuration (`Limits`, `XLSXReaderOptions`, `XLSXWriterOptions`, `CSVReaderOptions`, `CSVWriterOptions`, `laravelexcel.Config`) | Uploaded spreadsheet bytes, filenames, MIME types, ZIP directory structures, OOXML XML parts, and CSV byte streams |
| Application-supplied export callbacks and writer styles | Cell values originating from users, databases, or previously imported files (which may contain formula-injection payloads or XML control characters) |

Adversaries:

- A remote uploader submitting crafted XLSX archives (zip bombs, high compression ratios, huge entry counts, duplicate or traversal entry paths, malformed ZIP central directories), crafted XML payloads (XXE, `<!DOCTYPE>` / `<!ENTITY>` billion-laughs expansion, deeply nested elements, huge attributes or text nodes, giant shared-string tables, sparse extreme cell references such as `XFD1048576`), or crafted CSV streams (unbounded lines, invalid encodings, huge column counts).
- An attacker supplying spreadsheet cell data starting with formula triggers (`=`, `+`, `-`, `@`, `\t`, `\r`) that is later exported to XLSX or CSV and opened in a desktop spreadsheet application (CWE-1236).
- A caller or attacker passing untrusted filenames into HTTP `Download` responses (header injection / path traversal in `Content-Disposition`) or pointing file-open helpers at symlinks, FIFOs, or device nodes.

## Assets

- Server memory, disk space, and CPU availability (no zip bomb, XML expansion, sparse-column blowup, or unbounded buffering).
- Server filesystem confidentiality and integrity (no path traversal out of temp directories, no symlink/FIFO blocking on opened files, restrictive `0600` temp files cleaned up on close or error).
- Downstream user safety against spreadsheet formula injection when exporting untrusted values.
- HTTP response integrity on streamed downloads (safe `Content-Disposition` headers and MIME types).

## Threats and mitigations

| Threat | Mitigation | Where |
| --- | --- | --- |
| Zip bomb (extreme decompression ratio, huge single entry, huge total archive size, or excessive entry count) | Before opening or reading any ZIP entry, enforce `Limits`: `MaxArchiveBytes` (default 50 MiB), `MaxZipEntries` (default 1,000), `MaxEntryBytes` (default 100 MiB), `MaxTotalUncompressedBytes` (default 250 MiB), and `MaxCompressionRatio` (default 100x, applied above a 1 MiB floor so tiny legitimate XML parts do not false-positive). A central directory scan bounds allocations before archive parsing. A counting reader checks actual decompressed bytes and ratio on the fly, using actual DEFLATE bytes consumed. It verifies size and CRC for entries read through EOF and requires DEFLATE to consume the full declared compressed extent. Directory validation rejects ambiguous end records, ZIP64 inconsistencies, and overlapping extents. | `limits.go`, `zipguard.go` |
| ZIP path traversal, absolute paths, or ambiguous duplicate entries | Resolve OOXML internal relationship targets in the archive namespace. A single leading `/` in a relationship URI identifies the package root. Reject absolute ZIP entry names, traversal, backslashes, NUL bytes, drive prefixes, external `TargetMode="External"` XML part targets, and duplicate canonical ZIP entry names. | `zipguard.go`, `xlsx_reader.go` |
| XXE and XML entity expansion (Billion Laughs) | Apply guarded decoding to the XML parts the workbook reader parses with a strict `encoding/xml.Decoder` (`Strict: true`, `Entity: nil`, `AutoClose: nil`). Explicitly reject any `xml.Directive` token (`<!DOCTYPE`, `<!ENTITY`, etc.) as `ErrUnsafeXML`. Enforce `MaxXMLDepth` (default 64) and `MaxCellBytes` (default 1 MiB) during streaming token reads. Bound raw token bytes, attribute count, decoded names, aggregate attribute sizes, text, comments, and processing instructions. | `xmlguard.go`, `xlsx_reader.go` |
| Memory exhaustion from huge shared-string tables, styles, wide sparse rows, or large files | Stream worksheet XML row-by-row without loading full sheets. Bound `xl/sharedStrings.xml` by `MaxSharedStrings` (default 2,000,000 entries) and `MaxSharedStringsBytes` (default 64 MiB), `xl/styles.xml` by `MaxStyles` (default 65,536 entries), `MaxColumns` (default 16,384, Excel's maximum), `MaxRows` (default 1,048,576, Excel's maximum), and `MaxSheets` (default 256). Reject out-of-range cell coordinates (`> XFD` or `> 1,048,576`) before allocating padding cells. | `limits.go`, `xlsx_reader.go`, `cellref.go` |
| Memory exhaustion from CSV inputs | Stream CSV records one row at a time with `MaxCSVRecordBytes` (default 4 MiB) and `MaxColumns` / `MaxRows` caps, wrapping the reader so an unterminated quote or huge line cannot exhaust memory. | `csv_reader.go`, `limits.go` |
| Formula injection (CWE-1236) on export | `FastExcel.EscapeFormulas` defaults to `true` (diverging from PHP's `false`): XLSX exports write string scalars as text cells (never `<f>`), and CSV exports prefix string values whose first character or first non-whitespace character is `=`, `+`, `-`, `@`, `\t`, or `\r` with `'` while leaving numeric cells raw. Callers opt in to live formulas with `EscapeFormulas(false)`, `WithDetectFormulas(true)`, or explicit `FormulaCell`. | `cell.go`, `fastexcel.go`, `xlsx_writer.go`, `csv_writer.go` |
| Invalid XML control characters or malformed XLSX output | Strip or escape XML 1.0 disallowed control characters and properly XML-escape all text, attribute values, sheet names, hyperlinks, comments, and document properties. Validate sheet names (non-empty, <= 31 runes, no `\ / ? * : [ ]`, no leading/trailing `'`, unique). | `xlsx_writer.go`, `sheet.go` |
| Symlink / FIFO / device-node hazards on file open | Open files on Unix with `O_NONBLOCK|O_CLOEXEC` (and `O_NOFOLLOW` for uploaded files in `laravelexcel`) and verify `fstat` `Mode().IsRegular()` before reading, preventing hangs on FIFOs or unintended symlink traversal. Create temporary writer files with `0600` permissions in an owned temp directory and remove them in `Close()` and error paths. | `file_unix.go`, `file_other.go`, `xlsx_writer.go`, `laravelexcel/` |
| HTTP response splitting / filename injection in `Download` | Sanitize download filenames to their basename, strip CR/LF, control characters, quotes, and path separators, and emit an RFC 5987 / RFC 6266 compliant `Content-Disposition: attachment` header with safe `Content-Type` and `X-Content-Type-Options: nosniff`. | `laravelexcel/download.go` |
| Unbounded buffering in lazy/streaming flows | `ImportLazy` / `Iter` streams one row at a time via Go `iter.Seq2` and closes the reader automatically on early break or error. Export from `iter.Seq` / `iter.Seq2` streams rows directly to the writer; `AutoSizeColumns` keeps only one `float64` per column. | `fastexcel.go`, `xlsx_writer.go` |
| Excessive eager import materialization | `MaxCells` (5,000,000, `EXCEL_MAX_CELLS`) charges logical cells across sheets before sparse allocation or gap rows. `MaxHeaderBytes` (4 MiB, `EXCEL_MAX_HEADER_BYTES`) bounds normalized header keys per sheet. Eager imports retain results under the estimated collection limit `MaxMaterializedBytes` (128 MiB, `EXCEL_MAX_MATERIALIZED_BYTES`), including maps, keys, values, and transpose output. With `ImportLazy`, memory stays constant with row count when callers release processed rows. Workbook metadata and the shared-string table have independent limits. | `fast_import.go`, `limits.go`, `xlsx_reader.go`, `csv_reader.go` |
| XLSX export scratch growth | Inline strings are the default. Worksheet rows are written to private files under a shared `XLSXWriterOptions.MaxScratchBytes` ceiling (512 MiB, `EXCEL_MAX_SCRATCH_BYTES`). Shared-string export (`ShouldUseInlineStrings: false`) retains distinct strings in memory until `Close()`. | `xlsx_writer.go` |
| Re-export of imported XLSX formulas | Imported formulas retain their origin and export as cached values by default. `XLSXWriterOptions.PreserveImportedFormulas` (`EXCEL_PRESERVE_IMPORTED_FORMULAS`) enables re-emitting them for trusted workbooks. Application-authored `FormulaCell` values continue to emit formulas. | `cell.go`, `xlsx_writer.go`, `fast_export.go` |

## Assumptions

- `FastExcel` escapes formula-like strings by default on both XLSX and CSV exports (`EscapeFormulas(true)`). Callers exporting trusted formulas opt in explicitly via `FormulaCell` or `EscapeFormulas(false)`.
- Applications using `laravelexcel` enforce upload size limits via Laravel for Go's HTTP multipart limits in addition to `laravel-go-excel`'s `Limits`.
- `Export` to a filesystem path trusts the application-supplied output path; applications must never pass raw user-controlled paths directly to `Export`.

## Pre-release verification

Before releasing, run the independent `review-port` audit, the independent `gpt-6.2-astra` security review, all conformance and security tests, and every Go fuzz target over its committed seed corpus.
