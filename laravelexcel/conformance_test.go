package laravelexcel_test

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/bowerbird-si/laravel-go-excel"
	"github.com/bowerbird-si/laravel-go-excel/laravelexcel"
	"go.laravel.com/routing"
	"go.laravel.com/web"
	"go.laravel.com/webtest"
)

type phpFixtureCase struct {
	ID            string          `json:"id"`
	File          string          `json:"file"`
	Rows          json.RawMessage `json:"rows"`
	GBK           []byte          `json:"gbk_csv_base64"`
	GBKRows       json.RawMessage `json:"gbk_rows"`
	SniffXLSXFile string          `json:"sniff_xlsx_file"`
	SniffXLSXRows json.RawMessage `json:"sniff_xlsx_rows"`
	SniffCSV      string          `json:"sniff_csv_raw"`
	SniffCSVRows  json.RawMessage `json:"sniff_csv_rows"`
	CSV           []byte          `json:"csv_base64"`
}

const phpFixtureDir = "../testdata/conformance"

func phpFixtureFile(t *testing.T, name string) []byte {
	t.Helper()
	data, err := os.ReadFile(filepath.Join(phpFixtureDir, name))
	if err != nil {
		t.Fatal(err)
	}
	return data
}

func phpFixture(t *testing.T, file, id string) phpFixtureCase {
	t.Helper()
	var suite struct{ Cases []phpFixtureCase }
	if err := json.Unmarshal(phpFixtureFile(t, file), &suite); err != nil {
		t.Fatal(err)
	}
	for _, c := range suite.Cases {
		if c.ID == id {
			return c
		}
	}
	t.Fatalf("missing fixture %s#%s", file, id)
	return phpFixtureCase{}
}

func assertPHPJSON(t *testing.T, got, want []byte) {
	t.Helper()
	var actual, expected any
	if err := json.Unmarshal(got, &actual); err != nil {
		t.Fatal(err)
	}
	if err := json.Unmarshal(want, &expected); err != nil {
		t.Fatal(err)
	}
	if !reflect.DeepEqual(actual, expected) {
		t.Fatalf("Laravel output = %s, PHP output = %s", got, want)
	}
}

func phpBasicData(t *testing.T) ([]excel.OrderedRow, phpFixtureCase) {
	t.Helper()
	php := phpFixture(t, "fastexcel-import.json", "fe-import-basic-xlsx")
	file := phpFixtureFile(t, php.File)
	records, err := excel.New().ImportReader(bytes.NewReader(file), int64(len(file)), excel.FormatXLSX)
	if err != nil {
		t.Fatal(err)
	}
	data := make([]excel.OrderedRow, len(records))
	for i, row := range records {
		data[i] = excel.OrderedRow{{Name: "id", Value: row["id"]}, {Name: "name", Value: row["name"]}, {Name: "score", Value: row["score"]}}
	}
	return data, php
}

// TestAdapterConformanceServiceProvider checks Laravel registration and application CSV defaults.
func TestAdapterConformanceServiceProvider(t *testing.T) {
	php := phpFixture(t, "fastexcel-import.json", "fe-import-csv-and-sniffing")
	app := newApp(t, laravelexcel.New(), map[string]string{
		"EXCEL_CSV_DELIMITER": ";", "EXCEL_CSV_ENCLOSURE": "#", "EXCEL_CSV_ENCODING": "GBK",
	}, func(r *routing.Router) {
		r.Get("/provider", func(req *web.Request) *web.Response {
			ctx := req.Context()
			laravelexcel.From(ctx).ConfigureCSV(',', '"', "UTF-8", false)
			rows, err := laravelexcel.From(ctx).ImportCSVReader(bytes.NewReader(php.GBK))
			if err != nil {
				return web.Fail(err)
			}
			return web.JSON(rows)
		})
	})
	assertPHPJSON(t, []byte(app.Get("/api/provider").AssertOK().Body), php.GBKRows)
}

// TestAdapterConformanceHelper checks that Data binds PHP workbook rows to a fresh exporter.
func TestAdapterConformanceHelper(t *testing.T) {
	data, _ := phpBasicData(t)
	php := phpFixture(t, "fastexcel-export.json", "fe-export-basic-csv")
	app := newApp(t, laravelexcel.New(), nil, func(r *routing.Router) {
		r.Get("/helper", func(req *web.Request) *web.Response {
			var out bytes.Buffer
			if err := laravelexcel.Data(req.Context(), data).ExportToWriter(&out, excel.FormatCSV); err != nil {
				return web.Fail(err)
			}
			return web.Text(out.String())
		})
	})
	if got := app.Get("/api/helper").AssertOK().Body; got != string(php.CSV) {
		t.Fatalf("helper CSV = %q, want %q", got, php.CSV)
	}
}

// TestAdapterConformanceUploadSniffing imports extensionless PHP XLSX and CSV uploads.
func TestAdapterConformanceUploadSniffing(t *testing.T) {
	php := phpFixture(t, "fastexcel-import.json", "fe-import-csv-and-sniffing")
	app := newApp(t, laravelexcel.New(), nil, func(r *routing.Router) {
		r.Post("/import", func(req *web.Request) *web.Response {
			form, err := req.Bind[struct {
				File *web.Upload `json:"file"`
			}]()
			if err != nil {
				return web.Fail(err)
			}
			rows, err := laravelexcel.ImportUpload(req.Context(), form.File)
			if err != nil {
				return web.Fail(err)
			}
			return web.JSON(rows)
		})
	})
	for _, sample := range []struct {
		name    string
		content []byte
		want    json.RawMessage
	}{
		{"report", phpFixtureFile(t, php.SniffXLSXFile), php.SniffXLSXRows},
		{"data", []byte(php.SniffCSV), php.SniffCSVRows},
	} {
		t.Run(sample.name, func(t *testing.T) {
			resp := app.Upload("/api/import", nil, webtest.File{Field: "file", Name: sample.name, Content: sample.content}).AssertOK()
			assertPHPJSON(t, []byte(resp.Body), sample.want)
		})
	}
}

// TestAdapterConformanceDownload checks response headers and round trips against PHP XLSX and CSV.
func TestAdapterConformanceDownload(t *testing.T) {
	data, phpXLSX := phpBasicData(t)
	phpCSV := phpFixture(t, "fastexcel-export.json", "fe-export-basic-csv")
	// Compare the transformed download with the same projection of the PHP rows.
	app := newApp(t, laravelexcel.New(), nil, func(r *routing.Router) {
		r.Get("/xlsx", func(req *web.Request) *web.Response {
			return laravelexcel.DownloadWithCallback(req.Context(), "report.xlsx", data, func(row excel.OrderedRow) (excel.OrderedRow, bool) {
				if row[0].Value == data[0][0].Value {
					return nil, false
				}
				return excel.OrderedRow{{Name: "result", Value: row[2].Value}}, true
			})
		})
		r.Get("/csv", func(req *web.Request) *web.Response {
			return laravelexcel.Download(req.Context(), "report.csv", data)
		})
	})
	xlsx := app.Get("/api/xlsx").AssertOK().AssertDownload("report.xlsx").
		AssertHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
	rows, err := excel.New().ImportReader(strings.NewReader(xlsx.Body), int64(len(xlsx.Body)), excel.FormatXLSX)
	if err != nil {
		t.Fatal(err)
	}
	encoded, err := json.Marshal(rows)
	if err != nil {
		t.Fatal(err)
	}
	var phpRowsXLSX []map[string]json.RawMessage
	if err := json.Unmarshal(phpXLSX.Rows, &phpRowsXLSX); err != nil {
		t.Fatal(err)
	}
	expected := make([]map[string]json.RawMessage, 0, len(phpRowsXLSX)-1)
	for _, row := range phpRowsXLSX[1:] {
		expected = append(expected, map[string]json.RawMessage{"result": row["score"]})
	}
	want, err := json.Marshal(expected)
	if err != nil {
		t.Fatal(err)
	}
	assertPHPJSON(t, encoded, want)

	csv := app.Get("/api/csv").AssertOK().AssertDownload("report.csv").
		AssertHeader("Content-Type", "text/csv; charset=utf-8")
	if csv.Body != string(phpCSV.CSV) {
		t.Fatalf("download CSV = %q, want %q", csv.Body, phpCSV.CSV)
	}
	rows, err = excel.New().ImportCSVReader(strings.NewReader(csv.Body))
	if err != nil {
		t.Fatal(err)
	}
	phpRows, err := excel.New().ImportCSVReader(bytes.NewReader(phpCSV.CSV))
	if err != nil {
		t.Fatal(err)
	}
	if !reflect.DeepEqual(rows, phpRows) {
		t.Fatalf("CSV round trip = %v, want %v", rows, phpRows)
	}
}
