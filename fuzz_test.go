package excel

import (
	"bytes"
	"strings"
	"testing"
)

// FuzzOpenXLSX exercises archive, part, and worksheet parsing with bounded inputs.
func FuzzOpenXLSX(f *testing.F) {
	f.Add(workbookFixture(worksheetFixture(`<row><c r="B1" t="s"><v>0</v></c></row>`), testPart{"xl/sharedStrings.xml", `<sst><si><r><t>hello</t></r><r><t> world</t></r></si></sst>`}))
	f.Add(workbookFixture(`<!DOCTYPE test><worksheet/>`))
	f.Add(oleSignature)
	f.Add([]byte("PK\x03\x04"))
	f.Fuzz(func(t *testing.T, data []byte) {
		_ = readFixture(data, Limits{MaxZipEntries: 64, MaxEntryBytes: 1 << 18, MaxTotalUncompressedBytes: 1 << 20, MaxColumns: 64, MaxRows: 256, MaxCellBytes: 8192})
	})
}

// FuzzParseCSV exercises delimiter, enclosure and bounded record parsing.
func FuzzParseCSV(f *testing.F) {
	f.Add("\xef\xbb\xbfA,B\r\n\"hello\nworld\",\"a\"\"b\"\r\n", ',', '"')
	f.Add("x；「y「「z「\n", '；', '「')
	f.Add("\"unterminated", ',', '"')
	f.Fuzz(func(t *testing.T, data string, delimiter, enclosure rune) {
		r, err := NewCSVReader(strings.NewReader(data), CSVReaderOptions{FieldDelimiter: delimiter, FieldEnclosure: enclosure, Limits: Limits{MaxCSVRecordBytes: 8192, MaxRows: 256, MaxColumns: 64}})
		if err != nil {
			return
		}
		defer r.Close()
		for _, err := range r.Rows() {
			if err != nil {
				return
			}
		}
	})
}

// FuzzParseCellRef checks that valid references survive formatting and parsing again.
func FuzzParseCellRef(f *testing.F) {
	for _, seed := range []string{"A1", "XFD1048576", "XFE1", "aa99", "A1048577", "A-1", "A0001", "A999999999999999999"} {
		f.Add(seed)
	}
	f.Fuzz(func(t *testing.T, ref string) {
		col, row, err := ParseCellRef(ref)
		if err != nil {
			return
		}
		rebuilt, err := FormatCellRef(col, row)
		if err != nil || !strings.EqualFold(rebuilt, ref) {
			t.Fatalf("%q -> %q (%v)", ref, rebuilt, err)
		}
	})
}

// FuzzDetectFormat exercises format sniffing, including guarded ODS mimetype reads.
func FuzzDetectFormat(f *testing.F) {
	f.Add(zipFixture([]testPart{{"mimetype", "application/vnd.oasis.opendocument.spreadsheet"}}), "", "")
	f.Add(workbookFixture(worksheetFixture("")), "", "application/octet-stream")
	f.Add([]byte("header\nvalue\n"), "file.csv", "")
	f.Fuzz(func(t *testing.T, data []byte, filename, mime string) {
		_ = DetectFormatReader(bytes.NewReader(data), int64(len(data)), filename, mime)
	})
}
