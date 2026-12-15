# laravel-go-excel

Go port of [`rap2hpoutre/fast-excel`](https://github.com/rap2hpoutre/fast-excel) and [`openspout/openspout`](https://github.com/openspout/openspout): streaming XLSX and CSV spreadsheet import and export for Laravel for Go.

It streams XLSX workbooks and delimited CSV files with bounded memory, enforces zip-bomb, XML, and formula-injection guards by default, and separates a framework-free core package (`excel`) from the Laravel for Go adapter (`laravelexcel`).

| If you want to… | Read |
| --- | --- |
| Install the package and run your first import and export | [Getting started](getting-started.md) |
| Import, export, filter columns, style sheets, and stream large files | [Importing and exporting](importing-and-exporting.md) |
| Work directly with `XLSXReader`, `XLSXWriter`, `CSVReader`, and `CSVWriter` | [Streaming engine](streaming-engine.md) |
| Configure `EXCEL_*` environment variables, `Limits`, and defaults | [Configuration](configuration.md) |
| Follow end-to-end recipes for uploads, downloads, chunking, and styling | [Cookbook](cookbook.md) |
| Map PHP `FastExcel` and `OpenSpout` calls to Go and review differences | [Migrating from PHP](migrating-from-php.md) |
| Diagnose archive, XML, limit, encoding, or startup errors | [Troubleshooting](troubleshooting.md) |
| Review trust boundaries, limits, and formula-injection defaults | [Security](security.md) |

See the [README](../README.md#differences-from-php) for the summary of every deliberate difference from the PHP packages.

Community package, not affiliated with Laravel.
