# Cookbook

End-to-end recipes for real spreadsheet jobs in Go and Laravel for Go: upload imports, streamed multi-sheet downloads, chunked background imports, styled exports, and legacy CSV encodings.

Every recipe below is compiled and tested in [`laravelexcel/cookbook_test.go`](../laravelexcel/cookbook_test.go).

## Stream a multi-sheet XLSX download from an iterator

**Goal:** Stream a multi-sheet report directly to an HTTP client from a lazy row generator so memory stays flat regardless of row count.

**Setup:** Register `laravelexcel.New()` in `laravel.Options.Packages` and mount a `GET` route.

```go
route.Get("/reports/monthly.xlsx", func(r *web.Request) *web.Response {
	orders := func(yield func(excel.OrderedRow) bool) {
		for i := 1; i <= 100; i++ {
			row := excel.OrderedRow{
				{Name: "Order", Value: fmt.Sprintf("ORD-%04d", i)},
				{Name: "Total", Value: float64(i) * 19.50},
			}
			if !yield(row) {
				return
			}
		}
	}

	sheets := excel.SheetCollection{
		{Name: "Summary", Data: []excel.OrderedRow{{{Name: "Month", Value: "2026-12"}, {Name: "Orders", Value: 100}}}},
		{Name: "Orders", Data: iter.Seq[excel.OrderedRow](orders)},
	}

	return laravelexcel.Download(r.Context(), "monthly-report.xlsx", sheets, func(fx *excel.FastExcel) {
		fx.HeaderStyle(&excel.Style{FontBold: true}).AutoSize()
	})
})
```

**How it works and pitfalls:** `laravelexcel.Download` pre-validates the filename extension, options, and format before opening the HTTP stream, sets `Content-Type`, sanitized `Content-Disposition`, and `X-Content-Type-Options: nosniff`, and streams each row to private scratch files before writing the ZIP archive to `w`. `AutoSize()` tracks one `float64` per column and never buffers rows.

## Stream an uploaded spreadsheet without buffering every row

**Goal:** Accept a multipart `.xlsx` or `.csv` upload (even without a client extension) and process rows lazily with `ImportUploadLazy`.

**Setup:** Register `laravelexcel.New()` with strict `Limits` appropriate for your endpoint.

```go
route.Post("/imports/contacts", func(r *web.Request) *web.Response {
	form, err := r.Bind[struct {
		File *web.Upload `json:"file"`
	}]()
	if err != nil {
		return web.Fail(err)
	}

	imported := 0
	for row, err := range laravelexcel.ImportUploadLazy(r.Context(), form.File, func(fx *excel.FastExcel) {
		fx.LimitColumns("D")
	}) {
		if err != nil {
			if errors.Is(err, excel.ErrZipBomb) || errors.Is(err, excel.ErrUnsafeXML) || errors.Is(err, excel.ErrLimitExceeded) {
				return web.Abort(http.StatusUnprocessableEntity)
			}
			return web.Fail(err)
		}
		if row["Email"] != nil && row["Email"] != "" {
			imported++
		}
	}

	return web.JSON(map[string]int{"imported": imported})
})
```

**How it works and pitfalls:** `ImportUploadLazy` opens the upload temporary file with `O_NONBLOCK|O_CLOEXEC|O_NOFOLLOW` and sniffs the format from that same file descriptor. Always finish iterating before the HTTP handler returns, because Laravel removes the temporary upload file once the response completes.

## Import a large workbook in resumable chunks

**Goal:** Import one fixed-size slice per background job while keeping row 1 as the header names.

**Setup:** Only the core `excel` package is needed.

```go
func importChunk(path string, page, pageSize int) ([]excel.Record, error) {
	start := 2 + page*pageSize
	return excel.New().
		HeaderRow(1).
		StartRow(start).
		LimitRows(pageSize).
		Import(path)
}
```

**How it works and pitfalls:** Without `HeaderRow(1)`, `StartRow(start)` also treats `start` as the header row (matching PHP `FastExcel`). Setting `HeaderRow(1)` captures the real headers on row 1 and emits up to `pageSize` data rows starting at `start`.

## Export styled financial columns with leading-zero IDs

**Goal:** Keep phone numbers and account codes as text cells while exporting numeric prices with a currency format, bold yellow headers, and callback-only hidden columns.

```go
rows := []excel.OrderedRow{
	{
		{Name: "Account", Value: "004129"},
		{Name: "Amount", Value: "125.50"},
		{Name: "_internal_flag", Value: "vip"},
	},
}

headerStyle := &excel.Style{
	FontBold:        true,
	BackgroundColor: excel.ColorYellow,
}
amountStyle := &excel.Style{NumberFormat: "#,##0.00"}

var out bytes.Buffer
err := excel.New(rows).
	HideColumnsPrefixedWith("_").
	StringValues().
	ColumnFormat(map[string]excel.ColumnType{"Amount": excel.ColumnNumber}).
	HeaderStyle(headerStyle).
	ColumnStyles(map[int]*excel.Style{1: amountStyle}).
	AutoSize().
	ExportToWriter(&out, excel.FormatXLSX)
```

**How it works and pitfalls:** `HideColumnsPrefixedWith("_")` removes `_internal_flag` before column styles are indexed, so column `1` targets `Amount`. `ColumnFormat` takes precedence over `StringValues()`, converting `"125.50"` to a numeric cell while keeping `"004129"` as text.

## Import a semicolon-delimited non-UTF-8 CSV file

**Goal:** Parse a European semicolon-delimited Windows-1252 CSV file with custom `#` quotes and select specific columns by Excel letter.

```go
rows, err := excel.New().
	ConfigureCSV(';', '#', "WINDOWS-1252", false).
	OnlyColumns("A", "C").
	Import(path)
```

**How it works and pitfalls:** `ConfigureCSV` applies the delimiter, enclosure, and encoding to the CSV reader. `OnlyColumns` preserves the requested order (`A`, then `C`) and rejects duplicate or empty column lists with `excel.ErrInvalidColumnRef`.
