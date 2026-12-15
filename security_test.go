package excel

import (
	"archive/zip"
	"bytes"
	"encoding/binary"
	"errors"
	"io"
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
