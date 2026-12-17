# Getting started

Install `laravel-go-excel`, export and import an XLSX workbook with the framework-free core package, and wire streamed downloads and upload imports into a Laravel for Go application.

## Prerequisites

- Go 1.27 or newer.
- Laravel for Go (`go.laravel.com` v0.4.0) when using the `laravelexcel` adapter. The root `excel` package requires only Go's standard library and `golang.org/x/text`.

## Install

```shellscript
go get github.com/bowerbird-si/laravel-go-excel
```

## Minimal core example

The root package `github.com/bowerbird-si/laravel-go-excel` works in any Go binary, CLI, or worker without importing Laravel for Go:

```go
package main

import (
	"bytes"
	"fmt"

	"github.com/bowerbird-si/laravel-go-excel"
)

func main() {
	rows := []excel.OrderedRow{
		{{Name: "Product", Value: "Notebook"}, {Name: "Count", Value: 3}},
	}
	var workbook bytes.Buffer
	if err := excel.New(rows).ExportToWriter(&workbook, excel.FormatXLSX); err != nil {
		panic(err)
	}

	sheet, err := excel.New().ImportReader(
		bytes.NewReader(workbook.Bytes()),
		int64(workbook.Len()),
		excel.FormatXLSX,
	)
	if err != nil {
		panic(err)
	}
	fmt.Println(sheet[0]["Product"], sheet[0]["Count"])
}
```

The same example runs in CI in [`example_test.go`](../example_test.go).

## Laravel for Go setup

Register `laravelexcel.New()` in `laravel.Options.Packages` to install validated `EXCEL_*` defaults into the application container, then call `laravelexcel.Download` and `laravelexcel.ImportUpload` from your route handlers:

```go
package main

import (
	"github.com/bowerbird-si/laravel-go-excel"
	"github.com/bowerbird-si/laravel-go-excel/laravelexcel"
	laravel "go.laravel.com"
	"go.laravel.com/config"
	"go.laravel.com/routing"
	"go.laravel.com/web"
)

func appOptions() laravel.Options {
	return laravel.Options{
		Packages: []laravel.Package{laravelexcel.New()},
		Routes: laravel.Routes{
			API: func(route *routing.Router, _ *config.Config) {
				route.Get("/products.xlsx", func(r *web.Request) *web.Response {
					products := []excel.Record{{"Name": "Desk", "Quantity": 4}}
					return laravelexcel.Download(r.Context(), "products.xlsx", products)
				})
				route.Post("/products", func(r *web.Request) *web.Response {
					form, err := r.Bind[struct {
						File *web.Upload `json:"file"`
					}]()
					if err != nil {
						return web.Fail(err)
					}
					rows, err := laravelexcel.ImportUpload(r.Context(), form.File)
					if err != nil {
						return web.Fail(err)
					}
					return web.JSON(rows)
				})
			},
		},
	}
}
```

The same setup is compile-checked in [`laravelexcel/example_test.go`](../laravelexcel/example_test.go).

## Next

- Learn row sources, sheet selection, chunking, styling, and auto-sized columns in [Importing and exporting](importing-and-exporting.md).
- Configure `EXCEL_*` environment variables and resource `Limits` in [Configuration](configuration.md).
- Read [Security](security.md) before accepting spreadsheet uploads from untrusted users.
