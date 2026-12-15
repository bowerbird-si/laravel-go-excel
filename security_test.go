package excel

import (
	"archive/zip"
	"bytes"
	"compress/flate"
	"encoding/binary"
	"errors"
	"fmt"
	"hash/crc32"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

type testPart struct{ name, body string }

func zipFixture(parts []testPart) []byte {
	var out bytes.Buffer
	archive := zip.NewWriter(&out)
	for _, part := range parts {
		target, err := archive.Create(part.name)
		if err != nil {
			panic(err)
		}
		if _, err = io.WriteString(target, part.body); err != nil {
			panic(err)
		}
	}
	if err := archive.Close(); err != nil {
		panic(err)
	}
	return out.Bytes()
}

func workbookFixture(sheet string, extra ...testPart) []byte {
	parts := []testPart{
		{"_rels/.rels", `<Relationships><Relationship Id="root" Type="officeDocument" Target="xl/workbook.xml"/></Relationships>`},
		{"xl/workbook.xml", `<workbook xmlns:r="r"><sheets><sheet name="Data" sheetId="1" r:id="sheet"/></sheets></workbook>`},
		{"xl/_rels/workbook.xml.rels", `<Relationships><Relationship Id="sheet" Type="worksheet" Target="worksheets/data.xml"/>`},
		{"xl/worksheets/data.xml", sheet},
	}
	for _, part := range extra {
		if part.name == "xl/sharedStrings.xml" {
			parts[2].body += `<Relationship Id="sst" Type="sharedStrings" Target="sharedStrings.xml"/>`
		}
		if part.name == "xl/styles.xml" {
			parts[2].body += `<Relationship Id="styles" Type="styles" Target="styles.xml"/>`
		}
	}
	parts[2].body += "</Relationships>"
	return zipFixture(append(parts, extra...))
}

func worksheetFixture(rows string) string {
	return "<worksheet><sheetData>" + rows + "</sheetData></worksheet>"
}

func openFixture(data []byte, limits Limits) (*XLSXReader, error) {
	return NewXLSXReader(bytes.NewReader(data), int64(len(data)), XLSXReaderOptions{Limits: limits})
}

func readFixture(data []byte, limits Limits) error {
	reader, err := openFixture(data, limits)
	if err != nil {
		return err
	}
	defer reader.Close()
	for _, s := range reader.Sheets() {
		for _, err := range s.Rows() {
			if err != nil {
				return err
			}
		}
	}
	return nil
}

func TestZipLimits(t *testing.T) {
	for _, test := range []struct {
		name   string
		limits Limits
	}{
		{"archive size", Limits{MaxArchiveBytes: 64}},
		{"entry count", Limits{MaxZipEntries: 3}},
		{"entry size", Limits{MaxEntryBytes: 128}},
		{"total size", Limits{MaxTotalUncompressedBytes: 300}},
		{"ratio", Limits{RatioCheckFloorBytes: 512, MaxCompressionRatio: 2}},
	} {
		t.Run(test.name, func(t *testing.T) {
			data := workbookFixture(worksheetFixture("<row><c t=\"inlineStr\"><is><t>" + strings.Repeat("a", 4096) + "</t></is></c></row>"))
			if err := readFixture(data, test.limits); !errors.Is(err, ErrZipBomb) {
				t.Fatalf("got %v", err)
			}
		})
	}
}

func TestZipActualDecodedSize(t *testing.T) {
	data := workbookFixture(worksheetFixture("<row><c t=\"inlineStr\"><is><t>" + strings.Repeat("a", 4096) + "</t></is></c></row>"))
	// Underreport one entry's uncompressed size in the ZIP central directory.
	position := bytes.LastIndex(data, []byte("PK\x01\x02"))
	if position < 0 {
		t.Fatal("missing directory record")
	}
	binary.LittleEndian.PutUint32(data[position+24:], 1)
	if err := readFixture(data, Limits{MaxEntryBytes: 512}); !errors.Is(err, ErrZipBomb) {
		t.Fatalf("got %v", err)
	}
}

func TestZipUnsafePaths(t *testing.T) {
	for _, name := range []string{"../bad", "/xl/bad", "\\bad", "C:bad", "a\x00b", "a/../bad", "xl//workbook.xml", "xl/./workbook.xml", "XL/WORKBOOK.XML", "xl/workbook.xml"} {
		t.Run(name, func(t *testing.T) {
			data := workbookFixture(worksheetFixture(""), testPart{name, "bad"})
			if err := readFixture(data, Limits{}); !errors.Is(err, ErrInvalidArchive) {
				t.Fatalf("got %v", err)
			}
		})
	}
}

func TestExternalPartTarget(t *testing.T) {
	data := zipFixture([]testPart{{"_rels/.rels", `<Relationships><Relationship Id="root" Type="officeDocument" TargetMode="External" Target="https://example.com/book.xml"/></Relationships>`}})
	if err := readFixture(data, Limits{}); !errors.Is(err, ErrInvalidArchive) {
		t.Fatal(err)
	}
}

func TestXMLLimits(t *testing.T) {
	for _, test := range []struct {
		name, sheet string
		limits      Limits
		want        error
	}{
		{"doctype", `<!DOCTYPE worksheet SYSTEM "file:///untrusted"><worksheet/>`, Limits{}, ErrUnsafeXML},
		{"entity", `<!DOCTYPE worksheet [<!ENTITY item "data">]><worksheet/>`, Limits{}, ErrUnsafeXML},
		{"bare directive", `<worksheet><!ENTITY item "data"></worksheet>`, Limits{}, ErrUnsafeXML},
		{"depth", "<worksheet>" + strings.Repeat("<a>", 20) + strings.Repeat("</a>", 20) + "</worksheet>", Limits{MaxXMLDepth: 6}, ErrUnsafeXML},
		{"attribute", `<worksheet padding="` + strings.Repeat("a", 512) + `"/>`, Limits{MaxCellBytes: 256}, ErrUnsafeXML},
		{"text", worksheetFixture(`<row><c t="inlineStr"><is><t>` + strings.Repeat("a", 512) + `</t></is></c></row>`), Limits{MaxCellBytes: 256}, ErrUnsafeXML},
		{"XFE1", worksheetFixture(`<row><c r="XFE1"><v>1</v></c></row>`), Limits{}, ErrInvalidColumnRef},
		{"A1048577", worksheetFixture(`<row r="1048577"><c r="A1048577"/></row>`), Limits{}, ErrInvalidColumnRef},
		{"column cap", worksheetFixture(`<row><c r="C1"><v>1</v></c></row>`), Limits{MaxColumns: 2}, ErrLimitExceeded},
		{"row cap", worksheetFixture(`<row r="100"><c r="A100"><v>1</v></c></row>`), Limits{MaxRows: 99}, ErrLimitExceeded},
	} {
		t.Run(test.name, func(t *testing.T) {
			if err := readFixture(workbookFixture(test.sheet), test.limits); !errors.Is(err, test.want) {
				t.Fatalf("got %v want %v", err, test.want)
			}
		})
	}
}

func TestSharedStringLimits(t *testing.T) {
	data := workbookFixture(worksheetFixture(""), testPart{"xl/sharedStrings.xml", `<sst><si><t>abcdef</t></si><si><t>hello</t></si></sst>`})
	for _, limits := range []Limits{{MaxSharedStrings: 1}, {MaxSharedStringsBytes: 8}} {
		if err := readFixture(data, limits); !errors.Is(err, ErrLimitExceeded) {
			t.Fatal(err)
		}
	}
}

func TestCSVInputLimits(t *testing.T) {
	for _, test := range []struct {
		in     string
		limits Limits
	}{
		{"\"" + strings.Repeat("x", 257), Limits{MaxCSVRecordBytes: 256}},
		{"1,2,3", Limits{MaxColumns: 2}},
		{"1\n2", Limits{MaxRows: 1}},
	} {
		reader, err := NewCSVReader(strings.NewReader(test.in), CSVReaderOptions{Limits: test.limits})
		if err != nil {
			t.Fatal(err)
		}
		var rowErr error
		for _, err := range reader.Rows() {
			if err != nil {
				rowErr = err
			}
		}
		if !errors.Is(rowErr, ErrLimitExceeded) {
			t.Fatalf("got %v", rowErr)
		}
	}
}

func TestFormulaInjection(t *testing.T) {
	values := []any{"=1+2", "+CMD", "-CMD", "@CMD", "\tCMD", "\rCMD", "  =SUM(A1)", " -1+2", "\ufeff=CMD", -42, "hello"}
	var out bytes.Buffer
	if err := New([][]any{values}).WithoutHeaders().ExportToWriter(&out, FormatXLSX); err != nil {
		t.Fatal(err)
	}
	parts := readZipParts(t, out.Bytes())
	sheet := parts["xl/worksheets/sheet1.xml"]
	if strings.Contains(sheet, "<f>") || !strings.Contains(sheet, `t="inlineStr"><is><t xml:space="preserve">=1+2</t>`) {
		t.Fatal(sheet)
	}
	out.Reset()
	if err := New([][]any{values}).WithoutHeaders().EscapeFormulas(false).ExportToWriter(&out, FormatXLSX); err != nil {
		t.Fatal(err)
	}
	if sheet = readZipParts(t, out.Bytes())["xl/worksheets/sheet1.xml"]; !strings.Contains(sheet, "<f>1+2</f>") {
		t.Fatal(sheet)
	}
	out.Reset()
	// Default FastExcel CSV export escapes formula-like strings (including leading whitespace and BOM)
	// while keeping numeric cells like -42 raw.
	if err := New([][]any{values}).WithoutHeaders().ExportToWriter(&out, FormatCSV); err != nil {
		t.Fatal(err)
	}
	csv, err := NewCSVReader(&out)
	if err != nil {
		t.Fatal(err)
	}
	for row, err := range csv.Rows() {
		if err != nil {
			t.Fatal(err)
		}
		want := []string{"'=1+2", "'+CMD", "'-CMD", "'@CMD", "'\tCMD", "'\rCMD", "'  =SUM(A1)", "' -1+2", "'\ufeff=CMD", "-42", "hello"}
		for i, w := range want {
			if row.Row.Cells[i].Value != w {
				t.Fatalf("column %d got %#v want %q", i, row.Row.Cells[i].Value, w)
			}
		}
	}
}

func TestDuplicateWorksheetTarget(t *testing.T) {
	data := zipFixture([]testPart{
		{"_rels/.rels", `<Relationships><Relationship Id="root" Type="officeDocument" Target="xl/workbook.xml"/></Relationships>`},
		{"xl/workbook.xml", `<workbook xmlns:r="r"><sheets><sheet name="One" sheetId="1" r:id="s1"/><sheet name="Two" sheetId="2" r:id="s2"/></sheets></workbook>`},
		{"xl/_rels/workbook.xml.rels", `<Relationships><Relationship Id="s1" Type="worksheet" Target="worksheets/data.xml"/><Relationship Id="s2" Type="worksheet" Target="/xl/worksheets/DATA.XML"/></Relationships>`},
		{"xl/worksheets/data.xml", worksheetFixture("")},
	})
	if err := readFixture(data, Limits{}); !errors.Is(err, ErrInvalidArchive) {
		t.Fatalf("got %v want ErrInvalidArchive", err)
	}
}

func TestEncryptedWorkbook(t *testing.T) {
	data := append(append([]byte(nil), oleSignature...), make([]byte, 128)...)
	if _, err := openFixture(data, Limits{}); !errors.Is(err, ErrEncryptedFile) {
		t.Fatal(err)
	}
	if got := DetectFormatReader(bytes.NewReader(data), int64(len(data)), "", ""); got != FormatXLSX {
		t.Fatal(got)
	}
}

func TestRelationshipTargetResolution(t *testing.T) {
	for _, test := range []struct{ target, want string }{
		{"worksheets/data.xml", "xl/worksheets/data.xml"},
		{"/xl/worksheets/data.xml", "xl/worksheets/data.xml"},
		{"//xl/worksheets/data.xml", ""},
		{"/../workbook.xml", ""},
		{"../workbook.xml", ""},
		{"C:/data.xml", ""},
		{"\\xl\\data.xml", ""},
		{"data.xml\x00extra", ""},
	} {
		got, err := resolveRelationshipTarget("xl", test.target)
		if got != test.want || (err != nil) != (test.want == "") {
			t.Errorf("%q resolved to %q (%v), want %q", test.target, got, err, test.want)
		}
	}
}

func TestZipEndRecordValidation(t *testing.T) {
	base := zipFixture([]testPart{{"data", "contents"}})
	for _, test := range []struct {
		name string
		data []byte
	}{
		{"trailing byte", append(bytes.Clone(base), 0)},
		{"second signature in comment", func() []byte {
			data := append(bytes.Clone(base), []byte("PK\x05\x06")...)
			binary.LittleEndian.PutUint16(data[len(base)-2:], 4)
			return data
		}()},
		{"multiple complete end records", append(bytes.Clone(base), base[len(base)-zipEndSize:]...)},
	} {
		t.Run(test.name, func(t *testing.T) {
			if _, err := openGuardedZip(bytes.NewReader(test.data), int64(len(test.data)), DefaultLimits()); !errors.Is(err, ErrInvalidArchive) {
				t.Fatalf("got %v, want ErrInvalidArchive", err)
			}
		})
	}
}

func TestZipCompressedExtents(t *testing.T) {
	t.Run("overlap", func(t *testing.T) {
		data := zipFixture([]testPart{{"first", "one"}, {"second", "two"}})
		second := bytes.LastIndex(data, []byte("PK\x01\x02"))
		// Both entries refer to the first local header and its compressed bytes.
		binary.LittleEndian.PutUint32(data[second+42:], 0)
		if _, err := openGuardedZip(bytes.NewReader(data), int64(len(data)), DefaultLimits()); !errors.Is(err, ErrInvalidArchive) {
			t.Fatalf("got %v, want ErrInvalidArchive", err)
		}
	})
	t.Run("stored size mismatch", func(t *testing.T) {
		data := rawZipPart(t, zip.Store, "abc", []byte("abc"), 2)
		if _, err := openGuardedZip(bytes.NewReader(data), int64(len(data)), DefaultLimits()); !errors.Is(err, ErrInvalidArchive) {
			t.Fatalf("got %v, want ErrInvalidArchive", err)
		}
	})
	t.Run("deflate trailing bytes", func(t *testing.T) {
		value := "abc"
		data := rawZipPart(t, zip.Deflate, value, append(deflatePart(t, value), 0, 0), uint64(len(value)))
		if err := readGuardedPart(data, DefaultLimits()); !errors.Is(err, ErrInvalidArchive) {
			t.Fatalf("got %v, want ErrInvalidArchive", err)
		}
	})
	t.Run("ratio uses consumed bytes", func(t *testing.T) {
		value := strings.Repeat("a", 16<<10)
		padded := append(deflatePart(t, value), make([]byte, len(value))...)
		data := rawZipPart(t, zip.Deflate, value, padded, uint64(len(value)))
		limits := DefaultLimits()
		limits.MaxCompressionRatio, limits.RatioCheckFloorBytes = 2, 1024
		if err := readGuardedPart(data, limits); !errors.Is(err, ErrZipBomb) {
			t.Fatalf("got %v, want ErrZipBomb", err)
		}
	})
}

func deflatePart(t *testing.T, value string) []byte {
	t.Helper()
	var compressed bytes.Buffer
	w, err := flate.NewWriter(&compressed, flate.DefaultCompression)
	if err != nil {
		t.Fatal(err)
	}
	if _, err := io.WriteString(w, value); err != nil {
		t.Fatal(err)
	}
	if err := w.Close(); err != nil {
		t.Fatal(err)
	}
	return compressed.Bytes()
}

func rawZipPart(t *testing.T, method uint16, value string, raw []byte, declared uint64) []byte {
	t.Helper()
	var out bytes.Buffer
	z := zip.NewWriter(&out)
	part, err := z.CreateRaw(&zip.FileHeader{
		Name: "part", Method: method, CRC32: crc32.ChecksumIEEE([]byte(value)),
		CompressedSize64: uint64(len(raw)), UncompressedSize64: declared,
	})
	if err != nil {
		t.Fatal(err)
	}
	if _, err := part.Write(raw); err != nil {
		t.Fatal(err)
	}
	if err := z.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}

func readGuardedPart(data []byte, limits Limits) error {
	z, err := openGuardedZip(bytes.NewReader(data), int64(len(data)), limits)
	if err != nil {
		return err
	}
	part, err := z.open("part")
	if err != nil {
		return err
	}
	defer part.Close()
	_, err = io.Copy(io.Discard, part)
	return err
}

func TestUploadSniffingUsesImportLimits(t *testing.T) {
	data := zipFixture([]testPart{{"mimetype", "application/vnd.oasis.opendocument.spreadsheet"}, {"content.xml", "<document/>"}})
	if format := DetectFormatReader(bytes.NewReader(data), int64(len(data)), "", ""); format != FormatODS {
		t.Fatalf("got %v, want ODS", format)
	}
	path := writeTestSpreadsheet(t, "file", data)
	for _, limits := range []Limits{{MaxZipEntries: 1}, {MaxArchiveBytes: int64(len(data) - 1)}, {MaxEntryBytes: 16}} {
		if format := DetectFormatReaderWithLimits(bytes.NewReader(data), int64(len(data)), "", "", limits); format != FormatXLSX {
			t.Errorf("sniffed format with limits %+v = %v, want XLSX", limits, format)
		}
		if _, err := New().WithLimits(limits).ImportFileNoFollow(path, "file.csv", "text/csv"); !errors.Is(err, ErrZipBomb) {
			t.Errorf("upload with limits %+v returned %v, want ErrZipBomb", limits, err)
		}
	}
}

func writeTestSpreadsheet(t *testing.T, name string, data []byte) string {
	t.Helper()
	path := filepath.Join(t.TempDir(), name)
	if err := os.WriteFile(path, data, 0600); err != nil {
		t.Fatal(err)
	}
	return path
}

func TestImportBudgets(t *testing.T) {
	path := writeTestSpreadsheet(t, "data.csv", []byte("title,title\na,b\nc,d\n"))
	for _, test := range []struct {
		name     string
		limits   Limits
		wantLazy int
	}{
		{"logical cells", Limits{MaxCells: 5}, 1},
		{"deduplicated headers", Limits{MaxHeaderBytes: 11}, 0},
		{"individual record", Limits{MaxMaterializedBytes: 128}, 0},
	} {
		t.Run(test.name, func(t *testing.T) {
			f := New().WithLimits(test.limits)
			for name, run := range map[string]func() error{
				"Import":           func() error { _, err := f.Import(path); return err },
				"ImportSheets":     func() error { _, err := f.ImportSheets(path); return err },
				"ImportTransposed": func() error { _, err := f.ImportTransposed(path); return err },
			} {
				if err := run(); !errors.Is(err, ErrLimitExceeded) {
					t.Errorf("%s returned %v, want ErrLimitExceeded", name, err)
				}
			}
			count := 0
			var lazyErr error
			for _, err := range f.ImportLazy(path) {
				if err != nil {
					lazyErr = err
					break
				}
				count++
			}
			if !errors.Is(lazyErr, ErrLimitExceeded) {
				t.Fatalf("ImportLazy returned %v, want ErrLimitExceeded", lazyErr)
			}
			if count != test.wantLazy {
				t.Errorf("ImportLazy yielded %d records, want %d", count, test.wantLazy)
			}
		})
	}
	f := New().WithLimits(Limits{MaxMaterializedBytes: 550})
	if _, err := f.Import(path); !errors.Is(err, ErrLimitExceeded) {
		t.Fatalf("Import should charge both records, got %v", err)
	}
	count := 0
	for _, err := range f.ImportLazy(path) {
		if err != nil {
			t.Fatal(err)
		}
		count++
	}
	if count != 2 {
		t.Fatalf("ImportLazy yielded %d records, want 2", count)
	}
	single := writeTestSpreadsheet(t, "one.csv", []byte("title,title\na,b\n"))
	f = New().WithLimits(Limits{MaxMaterializedBytes: 700})
	if _, err := f.Import(single); err != nil {
		t.Fatalf("ordinary collection: %v", err)
	}
	if _, err := f.ImportTransposed(single); !errors.Is(err, ErrLimitExceeded) {
		t.Errorf("named pivot should charge output columns, got %v", err)
	}
	if _, err := f.Transpose().Import(single); !errors.Is(err, ErrLimitExceeded) {
		t.Errorf("positional pivot should charge output maps, got %v", err)
	}

}

func TestXLSXLogicalCellsAcrossSheets(t *testing.T) {
	var out bytes.Buffer
	data := []OrderedRow{{{Name: "header", Value: "value"}}}
	sheets := SheetCollection{{Name: "First", Data: data}, {Name: "Second", Data: data}}
	if err := New(sheets).ExportToWriter(&out, FormatXLSX); err != nil {
		t.Fatal(err)
	}
	path := writeTestSpreadsheet(t, "data.xlsx", out.Bytes())
	for _, limits := range []Limits{{MaxCells: 3}, {MaxMaterializedBytes: 700}} {
		f := New().WithLimits(limits)
		if _, err := f.Import(path); err != nil {
			t.Fatalf("single-sheet import: %v", err)
		}
		if _, err := f.ImportSheets(path); !errors.Is(err, ErrLimitExceeded) {
			t.Errorf("ImportSheets returned %v, want ErrLimitExceeded", err)
		}
		if _, err := f.ImportSheetsWithCallback(path, func(row Record) any { return row["header"] }); !errors.Is(err, ErrLimitExceeded) {
			t.Errorf("ImportSheetsWithCallback returned %v, want ErrLimitExceeded", err)
		}
	}
	if _, err := New().WithLimits(Limits{MaxMaterializedBytes: 700}).ImportWithCallback(path, func(Record) any {
		return &struct{ Text string }{Text: strings.Repeat("x", 700)}
	}); !errors.Is(err, ErrLimitExceeded) {
		t.Errorf("ImportWithCallback returned %v, want ErrLimitExceeded", err)
	}
}

func TestXLSXLogicalCellsChargeSparsePadding(t *testing.T) {
	for _, opt := range []struct {
		rows     string
		preserve bool
	}{
		{`<row><c r="D1"><v>1</v></c></row>`, false},
		{`<row r="4"><c><v>1</v></c></row>`, true},
	} {
		data := workbookFixture(worksheetFixture(opt.rows))
		r, err := NewXLSXReader(bytes.NewReader(data), int64(len(data)), XLSXReaderOptions{
			Limits: Limits{MaxCells: 3}, ShouldPreserveEmptyRows: opt.preserve,
		})
		if err != nil {
			t.Fatal(err)
		}
		defer r.Close()
		var got error
		for _, err := range r.Sheets()[0].Rows() {
			if err == nil {
				t.Fatal("yielded a row before charging sparse padding")
			}
			got = err
		}
		if !errors.Is(got, ErrLimitExceeded) {
			t.Fatalf("got %v, want ErrLimitExceeded", got)
		}
	}
}

func TestXMLTokenBudgets(t *testing.T) {
	var attributes strings.Builder
	for i := range maxXMLAttrs + 1 {
		fmt.Fprintf(&attributes, " a%d=\"x\"", i)
	}
	for _, test := range []struct {
		name, xml string
		limit     int
	}{
		{"attribute count", "<x" + attributes.String() + "/>", 4096},
		{"aggregate attributes", `<x a="12345678" b="12345678"/>`, 16},
		{"element name", "<" + strings.Repeat("x", 17) + "/>", 16},
		{"resolved namespace", `<p:longname xmlns:p="123456789"/>`, 16},
		{"comment", "<!--" + strings.Repeat("a", 1024) + "--><x/>", 256},
		{"processing instruction", "<?target " + strings.Repeat("a", 1024) + "?><x/>", 256},
		{"raw token", "<!--" + strings.Repeat("a", 128<<10) + "--><x/>", 256},
	} {
		t.Run(test.name, func(t *testing.T) {
			guard := newXMLGuard(strings.NewReader(test.xml), (Limits{MaxCellBytes: test.limit}).withDefaults())
			if _, err := guard.token(); !errors.Is(err, ErrUnsafeXML) {
				t.Fatalf("got %v, want ErrUnsafeXML", err)
			}
		})
	}
}

func TestXLSXStyleBudgetAndDuplicateIDs(t *testing.T) {
	for _, test := range []struct {
		styles string
		limits Limits
		want   error
	}{
		{`<numFmts><numFmt numFmtId="164" formatCode="yyyy"/></numFmts><cellXfs><xf numFmtId="164"/></cellXfs>`, Limits{MaxStyles: 1}, ErrLimitExceeded},
		{`<numFmts><numFmt numFmtId="164" formatCode="yyyy"/><numFmt numFmtId="164" formatCode="0"/></numFmts>`, Limits{}, ErrInvalidArchive},
	} {
		data := workbookFixture(worksheetFixture(""), testPart{"xl/styles.xml", "<styleSheet>" + test.styles + "</styleSheet>"})
		if err := readFixture(data, test.limits); !errors.Is(err, test.want) {
			t.Errorf("got %v, want %v", err, test.want)
		}
	}
}

func TestXLSXImportedFormulaReexport(t *testing.T) {
	data := workbookFixture(worksheetFixture(`<row><c t="str"><f>1+2</f><v>=cached</v></c><c t="str"><f>3+4</f></c></row>`))
	reader, err := openFixture(data, Limits{})
	if err != nil {
		t.Fatal(err)
	}
	defer reader.Close()
	var row Row
	for indexed, err := range reader.Sheets()[0].Rows() {
		if err != nil {
			t.Fatal(err)
		}
		row = indexed.Row
	}
	if len(row.Cells) != 2 || !row.Cells[0].IsImported() || !row.Cells[1].IsImported() ||
		row.Cells[0].ComputedValue != "=cached" || row.Cells[1].ComputedValue != nil {
		t.Fatalf("unexpected imported row: %+v", row.Cells)
	}
	row.Cells[0].Style = &Style{FontBold: true}
	row.Cells[0].Comment = &Comment{Text: "cached formula note"}
	link := HyperlinkToURL("https://example.com")
	row.Cells[0].Hyperlink = &link
	row.Cells = append(row.Cells, FormulaCell("=5+6", 11))
	for _, engine := range []struct {
		name   string
		export func(io.Writer, XLSXWriterOptions) error
	}{
		{"raw writer", func(out io.Writer, opt XLSXWriterOptions) error {
			writer, err := NewXLSXWriter(out, opt)
			if err != nil {
				return err
			}
			if err := writer.WriteRow(row); err != nil {
				return err
			}
			return writer.Close()
		}},
		{"FastExcel", func(out io.Writer, opt XLSXWriterOptions) error {
			return New([]Row{row}).WithoutHeaders().EscapeFormulas(false).ConfigureXLSXWriter(func(o *XLSXWriterOptions) {
				*o = opt
			}).ExportToWriter(out, FormatXLSX)
		}},
	} {
		t.Run(engine.name, func(t *testing.T) {
			for _, preserve := range []bool{false, true} {
				options := DefaultXLSXWriterOptions()
				options.PreserveImportedFormulas = preserve
				var out bytes.Buffer
				if err := engine.export(&out, options); err != nil {
					t.Fatal(err)
				}
				parts := readZipParts(t, out.Bytes())
				sheet := parts["xl/worksheets/sheet1.xml"]
				if strings.Contains(sheet, "<f>1+2</f>") != preserve ||
					strings.Contains(sheet, "<f>3+4</f>") != preserve || !strings.Contains(sheet, "<f>5+6</f>") {
					t.Fatalf("preserve=%t: %s", preserve, sheet)
				}
				if !strings.Contains(sheet, "=cached") || !strings.Contains(sheet, `<c r="A1" s="1"`) ||
					!strings.Contains(parts["xl/worksheets/_rels/sheet1.xml.rels"], "https://example.com") ||
					!strings.Contains(parts["xl/comments1.xml"], "cached formula note") {
					t.Fatalf("cached value or metadata missing: %s", sheet)
				}
			}
		})
	}
}

func TestCSVFormulaEscapeChecksValueType(t *testing.T) {
	var out bytes.Buffer
	w, err := NewCSVWriter(&out, CSVWriterOptions{EscapeFormulas: true})
	if err != nil {
		t.Fatal(err)
	}
	row := Row{Cells: []Cell{
		{Kind: CellNumeric, Value: "=CMD()"},
		{Kind: CellBoolean, Value: []byte("+TEXT")},
		IntCell(-42), NumericCell(-3.5),
	}}
	if err := w.WriteRow(row); err != nil {
		t.Fatal(err)
	}
	if err := w.Close(); err != nil {
		t.Fatal(err)
	}
	if got, want := out.String(), "'=CMD(),'+TEXT,-42,-3.5\n"; got != want {
		t.Fatalf("CSV = %q, want %q", got, want)
	}
}

func TestXLSXScratchBudgetAcrossSheets(t *testing.T) {
	opt := DefaultXLSXWriterOptions()
	opt.TempDir, opt.MaxScratchBytes = t.TempDir(), 160
	w, err := NewXLSXWriter(io.Discard, opt)
	if err != nil {
		t.Fatal(err)
	}
	scratch := w.temp
	row := RowFromValues([]any{strings.Repeat("x", 40)})
	if err := w.WriteRow(row); err != nil {
		t.Fatal(err)
	}
	if _, err := w.AddSheet("Second"); err != nil {
		t.Fatal(err)
	}
	if err := w.WriteRow(row); !errors.Is(err, ErrLimitExceeded) {
		t.Fatalf("got %v, want ErrLimitExceeded", err)
	}
	if _, err := os.Stat(scratch); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("scratch directory still exists: %v", err)
	}
}

type panicDestination struct{}

func (panicDestination) Write([]byte) (int, error) { panic("destination") }

func TestXLSXScratchCleanupOnDestinationPanic(t *testing.T) {
	opt := DefaultXLSXWriterOptions()
	opt.TempDir = t.TempDir()
	w, err := NewXLSXWriter(panicDestination{}, opt)
	if err != nil {
		t.Fatal(err)
	}
	scratch := w.temp
	if err := w.WriteRow(RowFromValues([]any{"value"})); err != nil {
		t.Fatal(err)
	}
	defer func() {
		if got := recover(); got != "destination" {
			t.Errorf("panic = %v, want destination", got)
		}
		if _, err := os.Stat(scratch); !errors.Is(err, os.ErrNotExist) {
			t.Errorf("scratch directory still exists: %v", err)
		}
	}()
	_ = w.Close()
}

// TestZip64EndRecordValidation checks the bounds and consistency of the ZIP64 locator and end record.
func TestZip64EndRecordValidation(t *testing.T) {
	base := zipFixture([]testPart{{"part", "contents"}})
	end := base[len(base)-zipEndSize:]
	order := binary.LittleEndian
	recordOffset := uint64(len(base) - len(end))
	record := make([]byte, 56)
	copy(record, "PK\x06\x06")
	order.PutUint64(record[4:], 44)
	order.PutUint64(record[24:], 1)
	order.PutUint64(record[32:], 1)
	order.PutUint64(record[40:], uint64(order.Uint32(end[12:])))
	order.PutUint64(record[48:], uint64(order.Uint32(end[16:])))
	locator := make([]byte, 20)
	copy(locator, "PK\x06\x07")
	order.PutUint64(locator[8:], recordOffset)
	order.PutUint32(locator[16:], 1)
	end = bytes.Clone(end)
	order.PutUint32(end[16:], 0xffffffff)
	prefix := bytes.Clone(base[:recordOffset])
	data := bytes.Join([][]byte{prefix, record, locator, end}, nil)
	if err := readGuardedPart(data, DefaultLimits()); err != nil {
		t.Fatalf("valid ZIP64: %v", err)
	}
	for name, extra := range map[string][]byte{
		"extra locator":    locator,
		"extra end record": record,
	} {
		t.Run(name, func(t *testing.T) {
			data := bytes.Join([][]byte{prefix, record, extra, locator, end}, nil)
			if err := readGuardedPart(data, DefaultLimits()); !errors.Is(err, ErrInvalidArchive) {
				t.Fatalf("got %v, want ErrInvalidArchive", err)
			}
		})
	}
	t.Run("second record in extensible data", func(t *testing.T) {
		extended := append(bytes.Clone(record), record...)
		order.PutUint64(extended[4:], uint64(len(extended)-12))
		data := bytes.Join([][]byte{prefix, extended, locator, end}, nil)
		if err := readGuardedPart(data, DefaultLimits()); !errors.Is(err, ErrInvalidArchive) {
			t.Fatalf("got %v, want ErrInvalidArchive", err)
		}
	})

}
