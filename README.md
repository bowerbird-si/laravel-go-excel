# laravel-go-excel

<!-- kit:badges -->
[![CI](https://img.shields.io/github/actions/workflow/status/bowerbird-si/laravel-go-excel/ci.yml?branch=main&style=flat&logo=githubactions&logoColor=white&label=CI)](https://github.com/bowerbird-si/laravel-go-excel/actions/workflows/ci.yml) [![status: alpha](https://img.shields.io/badge/status-alpha-orange?style=flat)](#status-and-licence) [![Go reference](https://img.shields.io/badge/pkg.go.dev-reference-blue?style=flat&logo=go)](https://pkg.go.dev/github.com/bowerbird-si/laravel-go-excel) [![docs](https://img.shields.io/badge/docs-guide-blue?style=flat&logo=readthedocs)](https://oss.bowerbird.si/go-excel/) [![PHP parity: full](https://img.shields.io/badge/parity-full%20%C2%B7%2036%20fixtures-brightgreen?style=flat&logo=php)](#php-parity) [![Go 1.27](https://img.shields.io/badge/Go-1.27-blue?style=flat&logo=go)](#compatibility) [![Licence: MIT](https://img.shields.io/badge/licence-MIT-blue?style=flat)](LICENSE) [![Discord](https://img.shields.io/badge/community-Discord-5865F2?style=flat&logo=discord)](https://bowerbird.si/community)
<!-- /kit:badges -->

Go port of [`rap2hpoutre/fast-excel`](https://github.com/rap2hpoutre/fast-excel) and [`openspout/openspout`](https://github.com/openspout/openspout): streaming XLSX and CSV spreadsheet import and export for Laravel for Go.

The core package works with Go readers, writers, and iterators and can be used without the Laravel framework.

## Quick start

```sh
go get github.com/bowerbird-si/laravel-go-excel
```

```go
package excel_test

import (
	"bytes"
	"fmt"

	"github.com/bowerbird-si/laravel-go-excel"
)

func Example() {
	rows := []excel.OrderedRow{{{Name: "Product", Value: "Notebook"}, {Name: "Count", Value: 3}}}
	var workbook bytes.Buffer
	if err := excel.New(rows).ExportToWriter(&workbook, excel.FormatXLSX); err != nil {
		panic(err)
	}
	sheet, err := excel.New().ImportReader(bytes.NewReader(workbook.Bytes()), int64(workbook.Len()), excel.FormatXLSX)
	if err != nil {
		panic(err)
	}
	fmt.Println(sheet[0]["Product"], sheet[0]["Count"])
	// Output: Notebook 3
}
```

The same code runs as a Go example in [`example_test.go`](example_test.go).

## PHP parity

<!-- kit:parity -->
Follows [rap2hpoutre/fast-excel](https://github.com/rap2hpoutre/fast-excel) 5.18.0 (commit `ee6122dc144b`).

| Parity level | Abilities | Covered | Diverged | Planned | PHP fixtures | Last verified |
| --- | --- | --- | --- | --- | --- | --- |
| full | 51 | 44 | 7 | 0 | 36 | 2026-12-15 |

Every ability is listed in [`parity.toml`](https://github.com/bowerbird-si/laravel-go-excel/blob/main/parity.toml), with the tests that cover it or the reason it differs.
<!-- /kit:parity -->

## Differences from PHP

- Use `laravelexcel.From(ctx)` to resolve a fresh FastExcel from the application. Go has no global static facade.
- ODS import and export return `ErrUnsupportedFormat`.
- Go keeps XLSX strings beginning with `=` as text and prefixes formula-like CSV strings with an apostrophe by default. Call `EscapeFormulas(false)` for raw output in either format or use `FormulaCell` to write an explicit XLSX formula.
- PHP's deprecated `configureReaderUsing()` no-op is omitted. Use `ConfigureXLSXReader` or `ConfigureOptions` to set active reader options.
- XLSX encryption is unsupported. Opening an encrypted workbook returns `ErrEncryptedFile`.
- XLSX export supports cell comments. Data validation rules and embedded images are deferred.
- CSV uses RFC 4180 minimal quoting. Fields containing the delimiter, enclosure, CR, or LF are quoted. A single empty field is quoted to distinguish it from a blank row. Spaces alone leave a field unquoted, whereas PHP's `fputcsv` quotes fields with spaces.
- UTF-16LE CSV imports treat a final record separator as the end of the last row. PHP's `fgetcsv` can report an extra empty record. Explicit blank records are available when `ShouldPreserveEmptyRows` is enabled.
- An XLSX formula without a cached `<v>` has a `nil` computed value. PHP can return `0` or `""`. On export, imported XLSX formulas write their cached values by default. Set `XLSXWriterOptions.PreserveImportedFormulas` for trusted workbooks.
- Trailing empty XLSX cells may be omitted. An XLSX row extends through its last encoded cell, with empty cells inserted for gaps before it. FastExcel fills missing fields under the selected headers with `nil`.
- `Transpose().Import(path)` returns `[]Record` keyed by stringified row index (`"0"`, `"1"`, …). Use `ImportTransposed(path)` to retain normalized header labels as keys in a `map[string][]any`.

## Installation and configuration

See the [guide](https://github.com/bowerbird-si/laravel-go-excel/blob/main/docs/index.md).

## Compatibility

<!-- kit:compatibility -->
| Module | Framework | Lowest supported | Latest tested | Go |
| --- | --- | --- | --- | --- |
| `github.com/bowerbird-si/laravel-go-excel` | `go.laravel.com` v0.7.0 | v0.7.0 | v0.7.0 | 1.27 |
<!-- /kit:compatibility -->

<!-- kit:counts -->
105 tests · 36 PHP fixtures · 5 fuzz targets (counted by `kit readme`)
<!-- /kit:counts -->

<!-- kit:related -->
## Related packages

- [`laravel-rust-excel`](https://github.com/bowerbird-si/laravel-rust-excel): the Rust version of this package.
<!-- /kit:related -->

## Contributing

Issues and pull requests are welcome, of any size: bug reports, failing test cases, docs fixes, new
features. Contributions written with AI coding agents are welcome too; please say what you checked. Run
`scripts/kit ci` before opening a pull request, and see [CONTRIBUTING.md](CONTRIBUTING.md). If you aren't
sure, open an issue first.

## Credits

Based on [rap2hpoutre/fast-excel](https://github.com/rap2hpoutre/fast-excel) and [openspout/openspout](https://github.com/openspout/openspout). Their licence notices are in [NOTICE](NOTICE).

## Status and licence

Maintenance status: active.

<!-- kit:licence -->
Licence: [MIT](LICENSE).
<!-- /kit:licence -->

Community package, not affiliated with Laravel.
