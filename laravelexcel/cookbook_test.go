package laravelexcel_test

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"iter"
	"net/http"
	"os"
	"path/filepath"
	"testing"

	"github.com/bowerbird-si/laravel-go-excel"
	"github.com/bowerbird-si/laravel-go-excel/laravelexcel"
	laravel "go.laravel.com"
	"go.laravel.com/config"
	"go.laravel.com/laraveltest"
	"go.laravel.com/routing"
	"go.laravel.com/web"
	"go.laravel.com/webtest"
)

func TestCookbookMultiSheetStreamedDownload(t *testing.T) {
	app := laraveltest.New(t, laravel.Options{
		Packages: []laravel.Package{laravelexcel.New()},
		Routes: laravel.Routes{
			API: func(route *routing.Router, _ *config.Config) {
				route.Get("/reports/monthly.xlsx", func(r *web.Request) *web.Response {
					orders := func(yield func(excel.OrderedRow) bool) {
						for i := 1; i <= 5; i++ {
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
						{Name: "Summary", Data: []excel.OrderedRow{{{Name: "Month", Value: "2026-12"}, {Name: "Orders", Value: 5}}}},
						{Name: "Orders", Data: iter.Seq[excel.OrderedRow](orders)},
					}

					return laravelexcel.Download(r.Context(), "monthly-report.xlsx", sheets, func(fx *excel.FastExcel) {
						fx.HeaderStyle(&excel.Style{FontBold: true}).AutoSize()
					})
				})
			},
		},
	})

	res := app.Get("/api/reports/monthly.xlsx").AssertStatus(http.StatusOK)
	tmpFile := filepath.Join(t.TempDir(), "monthly.xlsx")
	if err := os.WriteFile(tmpFile, []byte(res.Body), 0600); err != nil {
		t.Fatalf("write downloaded workbook: %v", err)
	}
	sheets, err := excel.New().WithSheetsNames().ImportSheets(tmpFile)
	if err != nil {
		t.Fatalf("import downloaded workbook: %v", err)
	}
	if len(sheets) != 2 || sheets[0].Name != "Summary" || sheets[1].Name != "Orders" || len(sheets[1].Rows) != 5 {
		t.Fatalf("unexpected sheets: %+v", sheets)
	}
}

func TestCookbookLazyUploadImport(t *testing.T) {
	var workbook bytes.Buffer
	rows := []excel.OrderedRow{
		{{Name: "Name", Value: "Jane"}, {Name: "Email", Value: "jane@example.test"}},
		{{Name: "Name", Value: "NoEmail"}, {Name: "Email", Value: ""}},
		{{Name: "Name", Value: "John"}, {Name: "Email", Value: "john@example.test"}},
	}
	if err := excel.New(rows).ExportToWriter(&workbook, excel.FormatXLSX); err != nil {
		t.Fatalf("export seed workbook: %v", err)
	}

	app := laraveltest.New(t, laravel.Options{
		Packages: []laravel.Package{laravelexcel.New()},
		Routes: laravel.Routes{
			API: func(route *routing.Router, _ *config.Config) {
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
			},
		},
	})

	res := app.Upload("/api/imports/contacts", nil, webtest.File{
		Field:   "file",
		Name:    "contacts",
		Content: workbook.Bytes(),
	}).AssertStatus(http.StatusOK)

	var payload map[string]int
	if err := json.Unmarshal([]byte(res.Body), &payload); err != nil {
		t.Fatalf("decode response: %v", err)
	}
	if payload["imported"] != 2 {
		t.Fatalf("got imported=%d want 2", payload["imported"])
	}
}

func TestCookbookChunkedStyledAndLegacyCSV(t *testing.T) {
	dir := t.TempDir()

	// Chunked import recipe.
	chunkFile := filepath.Join(dir, "chunked.xlsx")
	seed := []excel.OrderedRow{
		{{Name: "ID", Value: 1}},
		{{Name: "ID", Value: 2}},
		{{Name: "ID", Value: 3}},
		{{Name: "ID", Value: 4}},
		{{Name: "ID", Value: 5}},
	}
	if _, err := excel.New(seed).Export(chunkFile); err != nil {
		t.Fatalf("export chunked workbook: %v", err)
	}
	page1, err := excel.New().HeaderRow(1).StartRow(2 + 1*2).LimitRows(2).Import(chunkFile)
	if err != nil || len(page1) != 2 || page1[0]["ID"] != int64(3) || page1[1]["ID"] != int64(4) {
		t.Fatalf("unexpected chunk page1: %+v err=%v", page1, err)
	}

	// Styled financial export with hidden column and ColumnFormat override.
	styledRows := []excel.OrderedRow{
		{
			{Name: "Account", Value: "004129"},
			{Name: "Amount", Value: "125.50"},
			{Name: "_internal_flag", Value: "vip"},
		},
	}
	var out bytes.Buffer
	err = excel.New(styledRows).
		HideColumnsPrefixedWith("_").
		StringValues().
		ColumnFormat(map[string]excel.ColumnType{"Amount": excel.ColumnNumber}).
		HeaderStyle(&excel.Style{FontBold: true, BackgroundColor: excel.ColorYellow}).
		ColumnStyles(map[int]*excel.Style{1: {NumberFormat: "#,##0.00"}}).
		AutoSize().
		ExportToWriter(&out, excel.FormatXLSX)
	if err != nil {
		t.Fatalf("styled export: %v", err)
	}
	imported, err := excel.New().ImportReader(bytes.NewReader(out.Bytes()), int64(out.Len()), excel.FormatXLSX)
	if err != nil || len(imported) != 1 || imported[0]["Account"] != "004129" || imported[0]["Amount"] != 125.5 {
		t.Fatalf("unexpected styled import: %+v err=%v", imported, err)
	}
	if _, hasHidden := imported[0]["_internal_flag"]; hasHidden {
		t.Fatalf("hidden column leaked into export: %+v", imported[0])
	}

	// Semicolon-delimited Windows-1252 CSV with custom # enclosure and OnlyColumns.
	csvPath := filepath.Join(dir, "legacy.csv")
	// "Caf\xe9" is "Café" in Windows-1252.
	rawCSV := []byte("Name;Skip;City\r\n#Caf\xe9;1#;ignored;#M\xfcnchen#\r\n")
	if err := os.WriteFile(csvPath, rawCSV, 0600); err != nil {
		t.Fatalf("write legacy csv: %v", err)
	}
	csvRows, err := excel.New().
		ConfigureCSV(';', '#', "WINDOWS-1252", false).
		OnlyColumns("A", "C").
		Import(csvPath)
	if err != nil || len(csvRows) != 1 || csvRows[0]["Name"] != "Café;1" || csvRows[0]["City"] != "München" {
		t.Fatalf("unexpected legacy csv import: %+v err=%v", csvRows, err)
	}
}
