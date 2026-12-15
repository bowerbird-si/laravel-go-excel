package laravelexcel_test

import (
	"archive/zip"
	"bytes"
	"errors"
	"io"
	"iter"
	"net/http"
	"os"
	"path/filepath"
	"reflect"
	"strings"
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

func newApp(t *testing.T, pkg *laravelexcel.Package, env map[string]string, routes func(*routing.Router)) *laraveltest.Client {
	t.Helper()
	return laraveltest.New(t, laravel.Options{
		Packages: []laravel.Package{pkg},
		Routes: laravel.Routes{API: func(r *routing.Router, _ *config.Config) {
			routes(r)
		}},
	}, laraveltest.Env(env))
}

func TestPackageDefaultsAndIsolation(t *testing.T) {
	t.Parallel()
	newApp(t, laravelexcel.New(), nil, func(r *routing.Router) {
		r.Get("/config", func(req *web.Request) *web.Response {
			ctx := req.Context()
			if got, want := laravelexcel.ConfigFrom(ctx), laravelexcel.DefaultConfig(); got != want {
				t.Errorf("config = %+v, want %+v", got, want)
			}
			fx := laravelexcel.Data(ctx, []excel.Record{{"value": "=1+2"}})
			fx.EscapeFormulas(false)
			return laravelexcel.Download(ctx, "defaults.csv", []excel.Record{{"value": "=1+2"}})
		})
	}).Get("/api/config").AssertOK().AssertSee("'=1+2")
}

func TestPackageEnvironmentAndOverrides(t *testing.T) {
	t.Parallel()
	temp := t.TempDir()
	env := map[string]string{
		"EXCEL_ESCAPE_FORMULAS": "off", "EXCEL_ESCAPE_CSV_FORMULAS": "true",
		"EXCEL_CSV_DELIMITER": ";", "EXCEL_CSV_ENCLOSURE": "'", "EXCEL_CSV_ENCODING": "windows-1252",
		"EXCEL_CSV_BOM": "no", "EXCEL_CSV_EOL": `\r\n`, "EXCEL_INLINE_STRINGS": "false", "EXCEL_TEMP_DIR": temp,
		"EXCEL_MAX_ARCHIVE_BYTES": "5000000", "EXCEL_MAX_ZIP_ENTRIES": "50",
		"EXCEL_MAX_ENTRY_BYTES": "1000000", "EXCEL_MAX_TOTAL_UNCOMPRESSED_BYTES": "2000000",
		"EXCEL_MAX_COMPRESSION_RATIO": "25.5", "EXCEL_RATIO_CHECK_FLOOR_BYTES": "4096",
		"EXCEL_MAX_CELLS": "1200", "EXCEL_MAX_HEADER_BYTES": "256", "EXCEL_MAX_MATERIALIZED_BYTES": "8192",
		"EXCEL_MAX_SCRATCH_BYTES": "16384", "EXCEL_PRESERVE_IMPORTED_FORMULAS": "true",
		"EXCEL_MAX_ROWS": "200", "EXCEL_MAX_COLUMNS": "9", "EXCEL_MAX_SHEETS": "3",
		"EXCEL_MAX_CELL_BYTES": "4096", "EXCEL_MAX_CSV_RECORD_BYTES": "8192",
		"EXCEL_MAX_SHARED_STRINGS": "100", "EXCEL_MAX_SHARED_STRINGS_BYTES": "10000",
		"EXCEL_MAX_STYLES": "20", "EXCEL_MAX_XML_DEPTH": "12",
	}
	var callbackPointer *bool
	pkg := laravelexcel.New(func(c *laravelexcel.Config) {
		callbackPointer = c.EscapeCSVFormulas
		c.CSVDelimiter = '|'
	})
	app := newApp(t, pkg, env, func(r *routing.Router) {
		r.Get("/config", func(req *web.Request) *web.Response {
			cfg := laravelexcel.ConfigFrom(req.Context())
			escape := true
			want := laravelexcel.Config{
				EscapeCSVFormulas: &escape, CSVDelimiter: '|', CSVEnclosure: '\'',
				CSVEncoding: "windows-1252", CSVEOL: "\r\n", TempDir: temp,
				MaxScratchBytes: 16384, PreserveImportedFormulas: true,
				Limits: excel.Limits{
					MaxArchiveBytes: 5000000, MaxZipEntries: 50, MaxEntryBytes: 1000000,
					MaxTotalUncompressedBytes: 2000000, MaxCompressionRatio: 25.5, RatioCheckFloorBytes: 4096,
					MaxCells: 1200, MaxHeaderBytes: 256, MaxMaterializedBytes: 8192,
					MaxRows: 200, MaxColumns: 9, MaxSheets: 3, MaxCellBytes: 4096, MaxCSVRecordBytes: 8192,
					MaxSharedStrings: 100, MaxSharedStringsBytes: 10000, MaxStyles: 20, MaxXMLDepth: 12,
				},
			}
			if !reflect.DeepEqual(cfg, want) {
				t.Errorf("configuration = %+v, want %+v", cfg, want)
			}
			if cfg.EscapeCSVFormulas != nil {
				*cfg.EscapeCSVFormulas = false
			}
			return laravelexcel.Download(req.Context(), "report.csv", []excel.Record{{"A": "=1+2", "B": "text"}})
		})
	})
	*callbackPointer = false
	if got, want := app.Get("/api/config").AssertOK().Body, "A|B\r\n'''=1+2'|text\r\n"; got != want {
		t.Errorf("CSV = %q, want %q", got, want)
	}
}

func TestPackageRejectsInvalidEnvironment(t *testing.T) {
	t.Parallel()
	for _, tc := range []struct{ key, value string }{
		{"EXCEL_ESCAPE_FORMULAS", "perhaps"}, {"EXCEL_ESCAPE_CSV_FORMULAS", "?"},
		{"EXCEL_CSV_DELIMITER", "::"}, {"EXCEL_CSV_ENCLOSURE", ","},
		{"EXCEL_CSV_ENCODING", "ROT13"}, {"EXCEL_CSV_EOL", `\r`},
		{"EXCEL_CSV_BOM", "maybe"}, {"EXCEL_INLINE_STRINGS", "maybe"},
		{"EXCEL_TEMP_DIR", "\x00"}, {"EXCEL_MAX_COLUMNS", "16385"},
		{"EXCEL_MAX_ROWS", "-1"}, {"EXCEL_MAX_ZIP_ENTRIES", "two"},
		{"EXCEL_MAX_ARCHIVE_BYTES", "1.25"}, {"EXCEL_MAX_COMPRESSION_RATIO", "NaN"},
	} {
		t.Run(tc.key, func(t *testing.T) {
			_, err := laravel.New(laravel.Options{
				Env: config.NewEnv(map[string]string{
					"APP_KEY": "base64:AAECAwQFBgcICQoLDA0ODxAREhMUFRYXGBkaGxwdHh8=",
					"APP_URL": "https://example.test", "SESSION_DRIVER": "memory",
					"CACHE_STORE": "memory", "QUEUE_CONNECTION": "sync",
					tc.key: tc.value,
				}),
				Packages: []laravel.Package{laravelexcel.New()},
			})
			if err == nil || !strings.Contains(err.Error(), "laravelexcel") {
				t.Fatalf("expected adapter startup error, got %v", err)
			}
		})
	}
}

func TestUploadRoutes(t *testing.T) {
	t.Parallel()
	type uploadAction func(*web.Request, *web.Upload) (any, error)
	actions := map[string]uploadAction{
		"rows": func(r *web.Request, u *web.Upload) (any, error) {
			return laravelexcel.ImportUpload(r.Context(), u)
		},
		"lazy": func(r *web.Request, u *web.Upload) (any, error) {
			var rows []excel.Record
			for row, err := range laravelexcel.ImportUploadLazy(r.Context(), u) {
				if err != nil {
					return nil, err
				}
				rows = append(rows, row)
				break
			}
			return rows, nil
		},
		"sheets": func(r *web.Request, u *web.Upload) (any, error) {
			return laravelexcel.ImportUploadSheets(r.Context(), u)
		},
		"callback": func(r *web.Request, u *web.Upload) (any, error) {
			return laravelexcel.ImportUploadWithCallback(r.Context(), u, func(row excel.Record) any { return row["name"] })
		},
		"sheet-callback": func(r *web.Request, u *web.Upload) (any, error) {
			return laravelexcel.ImportUploadSheetsWithCallback(r.Context(), u, func(sheet string, row excel.Record) string {
				return sheet + ": " + row["name"].(string)
			}, func(fx *excel.FastExcel) { fx.WithSheetContext() })
		},
	}
	app := newApp(t, laravelexcel.New(), map[string]string{
		"EXCEL_MAX_COMPRESSION_RATIO": "20", "EXCEL_RATIO_CHECK_FLOOR_BYTES": "4096",
	}, func(routes *routing.Router) {
		for name, action := range actions {
			for _, symlink := range []bool{false, true} {
				prefix := "/"
				if symlink {
					prefix = "/symlink/"
				}
				routes.Post(prefix+name, func(r *web.Request) *web.Response {
					form, err := r.Bind[struct {
						File *web.Upload `json:"file"`
					}]()
					if err != nil {
						return web.Fail(err)
					}
					if symlink {
						file := form.File.Path()
						target := file + "-target"
						if err := os.Rename(file, target); err != nil {
							return web.Fail(err)
						}
						defer os.Remove(target)
						if err := os.Symlink(target, file); err != nil {
							return web.Fail(err)
						}
					}
					rows, err := action(r, form.File)
					if err != nil {
						return web.Fail(err)
					}
					return web.JSON(rows)
				})
			}
		}
	})
	makeFile := func(name string, content []byte) webtest.File {
		return webtest.File{Field: "file", Name: name, Content: content}
	}
	csv := []byte("name\nDesk\n")
	xlsx := makeWorkbook(t, excel.SheetCollection{
		{Name: "Inventory", Data: []excel.Record{{"name": "Desk"}}},
		{Name: "Stock", Data: []excel.Record{{"name": "Chair"}}},
	})
	for _, sample := range []webtest.File{
		makeFile("report.csv", csv), makeFile("report.xlsx", xlsx),
		makeFile("csv-extensionless", csv), makeFile("xlsx-extensionless", xlsx),
	} {
		t.Run(sample.Name, func(t *testing.T) {
			for action := range actions {
				app.Upload("/api/"+action, nil, sample).AssertOK().AssertSee("Desk")
			}
		})
	}
	app.Upload("/api/sheets", nil, makeFile("sheets.xlsx", xlsx)).AssertOK().AssertSee("Chair")
	app.Upload("/api/sheet-callback", nil, makeFile("sheets.xlsx", xlsx)).AssertOK().AssertSee("Stock: Chair")
	ods := makeZip(t, "mimetype", "application/vnd.oasis.opendocument.spreadsheet")
	bomb := makeZip(t, "xl/worksheets/sheet1.xml", strings.Repeat("x", 16384))
	for action := range actions {
		t.Run(action+"-unsafe", func(t *testing.T) {
			app.Upload("/api/"+action, nil, makeFile("report.ods", ods)).
				AssertInternalServerError().AssertError(excel.ErrUnsupportedFormat)
			app.Upload("/api/"+action, nil, makeFile("masquerading.csv", ods)).
				AssertInternalServerError().AssertError(excel.ErrUnsupportedFormat)
			app.Upload("/api/"+action, nil, makeFile("bomb.xlsx", bomb)).
				AssertInternalServerError().AssertError(excel.ErrZipBomb)
			app.Upload("/api/symlink/"+action, nil, makeFile("report.csv", csv)).
				AssertInternalServerError().AssertError(excel.ErrNonRegularFile)
		})
	}
}

func TestNilAndEmptyUploadsReturnErrors(t *testing.T) {
	t.Parallel()
	for _, upload := range []*web.Upload{nil, {Name: "no-path.xlsx"}} {
		if _, err := laravelexcel.ImportUpload(t.Context(), upload); !errors.Is(err, excel.ErrInvalidOption) {
			t.Fatalf("ImportUpload: %v", err)
		}
		for _, err := range laravelexcel.ImportUploadLazy(t.Context(), upload) {
			if !errors.Is(err, excel.ErrInvalidOption) {
				t.Fatalf("ImportUploadLazy: %v", err)
			}
			break
		}
	}
}

func TestDownloadRoutes(t *testing.T) {
	t.Parallel()
	rows := []excel.Record{{"name": "=1+2"}}
	sheets := excel.SheetCollection{
		{Name: "First", Data: rows}, {Name: "Second", Data: []excel.Record{{"name": "Chair"}}},
	}
	app := newApp(t, laravelexcel.New(), nil, func(r *routing.Router) {
		r.Get("/csv", func(req *web.Request) *web.Response {
			return laravelexcel.Download(req.Context(), "../../etc/passwd.csv", rows)
		})
		r.Get("/xlsx", func(req *web.Request) *web.Response {
			return laravelexcel.Download(req.Context(), "bad\r\nX-Injected: 1\u202e\u0085\u2066.xlsx", rows)
		})
		r.Get("/sheets", func(req *web.Request) *web.Response {
			return laravelexcel.DownloadFrom(laravelexcel.Data(req.Context(), sheets), "猫.xlsx")
		})
		r.Get("/stream", func(req *web.Request) *web.Response {
			started := false
			source := iter.Seq[excel.Record](func(yield func(excel.Record) bool) {
				if started {
					t.Error("source consumed more than once")
				}
				started = true
				yield(excel.Record{"name": "desk"})
			})
			resp := laravelexcel.DownloadWithCallback(req.Context(), "stream.csv", source, func(row excel.Record) excel.Record {
				return excel.Record{"name": strings.ToUpper(row["name"].(string))}
			})
			if started {
				t.Error("source consumed before streaming")
			}
			return resp
		})
	})
	app.Get("/api/csv").AssertOK().AssertHeader("Content-Type", "text/csv; charset=utf-8").
		AssertHeader("X-Content-Type-Options", "nosniff").AssertDownload("passwd.csv").AssertSee("'=1+2")
	xlsx := app.Get("/api/xlsx").AssertOK().
		AssertHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet").
		AssertHeader("X-Content-Type-Options", "nosniff").AssertHeaderMissing("X-Injected").
		AssertDownload("badX-Injected: 1.xlsx")
	archive, err := zip.NewReader(strings.NewReader(xlsx.Body), int64(len(xlsx.Body)))
	if err != nil {
		t.Fatal(err)
	}
	xml, err := archive.Open("xl/worksheets/sheet1.xml")
	if err != nil {
		t.Fatal(err)
	}
	payload, readErr := io.ReadAll(xml)
	if err := errors.Join(readErr, xml.Close()); err != nil {
		t.Fatal(err)
	}
	if bytes.Contains(payload, []byte("<f>")) || !bytes.Contains(payload, []byte("=1+2")) {
		t.Fatalf("expected text cell, got %s", payload)
	}
	multi := app.Get("/api/sheets").AssertOK().AssertDownload("猫.xlsx").
		AssertHeaderContains("Content-Disposition", "filename*=UTF-8''%E7%8C%AB.xlsx")
	reader, err := excel.NewXLSXReader(strings.NewReader(multi.Body), int64(len(multi.Body)))
	if err != nil {
		t.Fatal(err)
	}
	defer reader.Close()
	if got := reader.Sheets(); len(got) != 2 || got[1].Name() != "Second" {
		t.Fatalf("unexpected sheets: %v", got)
	}
	app.Get("/api/stream").AssertOK().AssertSee("DESK")
}

func TestInvalidDownloadsFailBeforeStreaming(t *testing.T) {
	t.Parallel()
	for _, tc := range []struct {
		name, filename string
		fx             *excel.FastExcel
		fn             any
		err            error
	}{
		{"ods", "export.ods", excel.New(), nil, excel.ErrUnsupportedFormat},
		{"txt", "export.txt", excel.New(), nil, excel.ErrUnsupportedFormat},
		{"multi-csv", "export.csv", excel.New(excel.SheetCollection{{}, {}}), nil, excel.ErrMultipleSheetsUnsupported},
		{"nil", "export.xlsx", nil, nil, excel.ErrInvalidOption},
		{"bad-callback", "export.csv", excel.New(), func() {}, excel.ErrInvalidOption},
		{"callback-type", "export.csv", excel.New([]excel.Record{{}}), func(int) {}, excel.ErrInvalidOption},
		{"bad-source", "export.csv", excel.New("bad"), nil, excel.ErrInvalidOption},
		{"bad-csv-options", "export.csv", excel.New().ConfigureOptions(func(o *excel.Options) { o.CSVWriter.EOL = "\r" }), nil, excel.ErrInvalidOption},
		{"bad-xlsx-options", "export.xlsx", excel.New().ConfigureXLSXWriter(func(o *excel.XLSXWriterOptions) { o.CompressionLevel = 42 }), nil, excel.ErrInvalidOption},
		{"bad-sheet-name", "export.xlsx", excel.New(excel.SheetCollection{{Name: "bad/name"}}), nil, excel.ErrInvalidSheetName},
	} {
		t.Run(tc.name, func(t *testing.T) {
			app := newApp(t, laravelexcel.New(), nil, func(r *routing.Router) {
				r.Get("/download", func(*web.Request) *web.Response {
					return laravelexcel.DownloadFromWithCallback(tc.fx, tc.filename, tc.fn)
				})
			})
			app.Get("/api/download").AssertStatus(http.StatusInternalServerError).AssertError(tc.err).
				AssertHeaderMissing("Content-Disposition").AssertHeaderMissing("X-Accel-Buffering")
		})
	}
}

func TestXLSXTempDirectory(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	app := newApp(t, laravelexcel.New(), map[string]string{"EXCEL_TEMP_DIR": dir}, func(r *routing.Router) {
		r.Get("/download", func(req *web.Request) *web.Response {
			source := iter.Seq[excel.Record](func(yield func(excel.Record) bool) {
				paths, err := filepath.Glob(filepath.Join(dir, "excel-xlsx-*"))
				if err != nil || len(paths) != 1 {
					t.Errorf("expected workbook scratch directory, got %v, %v", paths, err)
				}
				yield(excel.Record{"name": "Desk"})
			})
			return laravelexcel.Download(req.Context(), ".", source)
		})
	})
	app.Get("/api/download").AssertOK().AssertDownload("export.xlsx")
	entries, err := os.ReadDir(dir)
	if err != nil || len(entries) != 0 {
		t.Fatalf("temporary directory after download: %v, %v", entries, err)
	}
}

func makeWorkbook(t *testing.T, sheets excel.SheetCollection) []byte {
	t.Helper()
	var data bytes.Buffer
	if err := excel.New(sheets).ExportToWriter(&data, excel.FormatXLSX); err != nil {
		t.Fatal(err)
	}
	return data.Bytes()
}

func makeZip(t *testing.T, entry, value string) []byte {
	t.Helper()
	var data bytes.Buffer
	z := zip.NewWriter(&data)
	w, err := z.Create(entry)
	if err != nil {
		t.Fatal(err)
	}
	if _, err := io.WriteString(w, value); err != nil {
		t.Fatal(err)
	}
	if err := z.Close(); err != nil {
		t.Fatal(err)
	}
	return data.Bytes()
}
