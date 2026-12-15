# Decision 0001: Direct stdlib streaming engine (`archive/zip`, `encoding/xml`, `encoding/csv`)

Date: 2026-12-15

## Context

`laravel-go-excel` ports both `openspout/openspout` v5.16.0 (streaming XLSX and CSV reader/writer) and `rap2hpoutre/fast-excel` v5.18.0 (Laravel import/export wrapper). We evaluated two options for the Go XLSX engine:

1. Wrapping `github.com/xuri/excelize/v2` (BSD-3).
2. Implementing a purpose-built streaming OOXML and CSV engine directly on Go's standard library (`archive/zip`, `encoding/xml`, `encoding/csv`, `compress/flate`) plus `golang.org/x/text` for non-UTF-8 CSV character encodings.

For CSV, `laravel-go-csv` was not yet released at the time core work began.

## Decision

Build the streaming XLSX and CSV engine directly on Go's standard library (`archive/zip`, `encoding/xml`, `encoding/csv`), with `golang.org/x/text` for non-UTF-8 CSV encoding conversion.

## Rationale

- **Security control:** `laravel-go-excel` parses untrusted uploaded spreadsheets (`security_sensitive = true`). Owning the ZIP and XML parsing layer lets us enforce strict, deterministic limits before any allocation: maximum archive entries, per-entry and total decompressed byte caps via `io.LimitReader`, compression-ratio limits, zip path normalization and traversal checks, rejection of XML `<!DOCTYPE>` / `<!ENTITY>` directives, XML nesting depth and token limits, bounded shared-string tables, and row/column limits.
- **True streaming with bounded memory:** `encoding/xml.Decoder.Token()` streams `<row>` elements one at a time without loading a worksheet into memory. On the write side, worksheet XML streams directly into temporary files (or zip entries) using inline strings by default, matching OpenSpout's flat-memory design and supporting `AutoSizeColumns` in O(columns) memory.
- **Exact OpenSpout / FastExcel parity:** Direct XML generation gives exact control over inline vs shared strings (`ShouldUseInlineStrings`), formula escaping (`<c t="inlineStr"><is><t>=1+2</t></is></c>` vs `<c><f>1+2</f></c>`), `SheetView` (`rightToLeft="true"`, freeze panes, zoom, gridlines), `<cols>` widths, merged cells, `AutoFilter`, styles, hyperlinks, comments, row/column visibility and outline levels, and `1900`/`1904` date serials.
- **Minimal dependency surface and clean provenance:** Zero third-party XLSX dependencies keeps `govulncheck` clean, avoids transitive C/image/crypto bloat, keeps 32-bit `GOARCH=386` core builds clean, and ensures the engine is written cleanly from ECMA-376 and RFC 4180 specifications.
- **CSV self-contained:** Because `laravel-go-csv` was not yet released when implementation started, the core implements RFC 4180 streaming CSV reading/writing on `encoding/csv` with configurable delimiter, enclosure, EOL, UTF-8 BOM handling, and `golang.org/x/text` decoding.

## Consequences

- ODS support is deferred to a follow-up (documented as a reviewed divergence for v0.1.0), keeping v0.1.0 focused on hardened XLSX and CSV.
- Every untrusted input parser (ZIP/OOXML archive opening, workbook/rels/styles/sharedStrings/worksheet XML streaming, cell reference parsing, CSV parsing, format sniffing) has dedicated Go fuzz targets with committed seed corpora.
