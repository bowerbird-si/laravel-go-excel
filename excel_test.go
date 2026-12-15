package excel

import (
	"archive/zip"
	"bytes"
	"errors"
	"fmt"
	"io"
	"iter"
	"math"
	"os"
	"path/filepath"
	"reflect"
	"slices"
	"strings"
	"testing"
	"time"

	"golang.org/x/text/transform"
)

func TestVersion(t *testing.T) {
	if Version == "" {
		t.Fatal("Version is empty")
	}
}

func TestCellReferences(t *testing.T) {
	for _, ref := range []string{"A1", "AA12", "XFD1048576", "b982"} {
		col, row, err := ParseCellRef(ref)
		if err != nil {
			t.Fatal(err)
		}
		result, err := FormatCellRef(col, row)
		if err != nil || result != strings.ToUpper(ref) {
			t.Fatalf("%q -> %q (%v)", ref, result, err)
		}
	}
	for _, ref := range []string{"", "AB", "A01", "AA0", "AAA1111111111111", "XFE1", "A1048577", "1A", "$A$2", "A+1", " A1", "Ω2"} {
		if _, _, err := ParseCellRef(ref); !errors.Is(err, ErrInvalidColumnRef) {
			t.Fatalf("%s: %v", ref, err)
		}
	}
	for _, pair := range [][2]int{{0, 1}, {1, 0}, {-1, 2}, {16385, 1}, {1, 1048577}, {math.MaxInt, math.MaxInt}} {
		if _, err := FormatCellRef(pair[0], pair[1]); !errors.Is(err, ErrInvalidColumnRef) {
			t.Fatal(err)
		}
	}
}

func TestExcelDateSystems(t *testing.T) {
	for _, date := range []struct {
		serial   float64
		date1904 bool
		result   string
	}{
		{0, false, "1899-12-31 00:00:00"}, {59, false, "1900-02-28 00:00:00"}, {60, false, "1900-02-28 00:00:00"},
		{61.5, false, "1900-03-01 12:00:00"}, {0, true, "1904-01-01 00:00:00"}, {-1.25, true, "1903-12-30 18:00:00"},
	} {
		got := ExcelSerialToTime(date.serial, date.date1904)
		if got.Format("2006-01-02 15:04:05") != date.result {
			t.Fatalf("%g: %s", date.serial, got)
		}
		if date.serial != 60 && TimeToExcelSerial(got, date.date1904) != date.serial {
			t.Fatal(got)
		}
	}
	date := time.Date(2026, 1, 2, 13, 4, 5, 0, time.FixedZone("local", 3600))
	serial := TimeToExcelSerial(date, false)
	for format, want := range map[string]string{
		"m/d/yyyy": "1/2/2026", "mm/dd/yyyy": "01/02/2026", "yyyy-mm-dd hh:mm:ss": "2026-01-02 13:04:05",
		"d-mmm-yy": "2-Jan-26", "h:mm AM/PM": "1:04 PM", "mm:ss": "04:05", `yyyy" year "mmmm`: "2026 year January",
	} {
		if got := formatExcelDate(date, serial, false, format); got != want {
			t.Fatalf("%s: got %q want %q", format, got, want)
		}
	}
	if got := formatExcelDate(ExcelSerialToTime(60, false), 60, false, "yyyy-mm-dd"); got != "1900-02-29" {
		t.Fatal(got)
	}
	if got := formatExcelDate(ExcelSerialToTime(1.5, false), 1.5, false, "[h]:mm:ss"); got != "36:00:00" {
		t.Fatal(got)
	}
	if isDateFormat(`0.00 "days"`) || isDateFormat("0.0E+00") || !isDateFormat(`[$-409]d-mmm-yy`) {
		t.Fatal("date format detection")
	}
}

func TestValuesAndStyles(t *testing.T) {
	style := &Style{FontBold: true}
	comment := &Comment{Text: "note"}
	link := HyperlinkToCell("Q'1", "B2").WithTooltip("details")
	cell := CellFromValue("=1+2", WithCellStyle(style), WithCellComment(comment), WithCellHyperlink(&link))
	if cell.Kind != CellString || cell.Style != style || cell.Comment != comment || cell.Hyperlink.Location != "'Q''1'!B2" {
		t.Fatalf("%+v", cell)
	}
	if got := CellFromValue("=1+2", WithDetectFormulas(true)); got.Kind != CellFormula {
		t.Fatalf("%+v", got)
	}
	if RGB(17, 98, 255) != "FF1162FF" {
		t.Fatal(RGB(17, 98, 255))
	}
	for _, name := range []string{"", "'Data", "Data'", "a/b", "a\\b", "a:b", "a?b", "a*b", "a[b", strings.Repeat("x", 32), "a\n"} {
		if !errors.Is(ValidateSheetName(name), ErrInvalidSheetName) {
			t.Fatalf("accepted %q", name)
		}
	}
}

func TestCSVCustomOptions(t *testing.T) {
	for _, delim := range []rune{';', '；'} {
		var out bytes.Buffer
		w, err := NewCSVWriter(&out, CSVWriterOptions{FieldDelimiter: delim, FieldEnclosure: '«', ShouldAddBOM: true, EOL: "\r\n"})
		if err != nil {
			t.Fatal(err)
		}
		if err = w.WriteRow(RowFromValues([]any{"", "a" + string(delim) + "b", "quote«", "line\r\nline", "  spaced  "})); err != nil {
			t.Fatal(err)
		}
		if err = w.WriteRow(Row{}); err != nil {
			t.Fatal(err)
		}
		if err = w.WriteRow(RowFromValues([]any{""})); err != nil {
			t.Fatal(err)
		}
		if err = w.Close(); err != nil {
			t.Fatal(err)
		}
		if !bytes.HasPrefix(out.Bytes(), []byte("\xef\xbb\xbf")) || !bytes.HasSuffix(out.Bytes(), []byte("««\r\n")) {
			t.Fatal(out.String())
		}
		r, err := NewCSVReader(&out, CSVReaderOptions{FieldDelimiter: delim, FieldEnclosure: '«', ShouldPreserveEmptyRows: true})
		if err != nil {
			t.Fatal(err)
		}
		rows := collectCSV(t, r)
		if len(rows) != 3 || rows[0].Row.Cells[1].Value != "a"+string(delim)+"b" || rows[0].Row.Cells[2].Value != "quote«" ||
			rows[0].Row.Cells[3].Value != "line\r\nline" || rows[0].Row.Cells[4].Value != "  spaced  " ||
			!reflect.DeepEqual(rows[1].Row.Cells, []Cell{EmptyCell()}) || rows[2].Row.Cells[0].Value != "" {
			t.Fatalf("%+v", rows)
		}
	}
}

func collectCSV(t *testing.T, r *CSVReader) []IndexedRow {
	t.Helper()
	var rows []IndexedRow
	for row, err := range r.Rows() {
		if err != nil {
			t.Fatal(err)
		}
		rows = append(rows, row)
	}
	return rows
}

func TestCSVEncodings(t *testing.T) {
	for name, value := range map[string]string{
		"UTF-8": "é", "UTF-16LE": "日", "UTF-16BE": "日", "ISO-8859-1": "é", "LATIN1": "é", "WINDOWS-1252": "€", "CP1252": "€",
		"GBK": "中", "GB18030": "𠀀", "SHIFT-JIS": "日", "EUC-JP": "日", "EUC-KR": "한", "BIG5": "國", "ISO-8859-15": "€",
	} {
		t.Run(name, func(t *testing.T) {
			in := "value\n" + value
			if strings.HasPrefix(name, "UTF-") {
				in = "\uFEFF" + in
			}
			key := strings.ReplaceAll(name, "-", "")
			encoding, ok := csvEncoding(key)
			if !ok {
				t.Fatal(name)
			}
			if encoding != nil {
				encoded, _, err := transform.String(encoding.NewEncoder(), in)
				if err != nil {
					t.Fatal(err)
				}
				in = encoded
			}
			rows, err := New().ConfigureCSV(',', '"', name, false).ImportCSVReader(strings.NewReader(in))
			if err != nil || len(rows) != 1 || rows[0]["value"] != value {
				t.Fatalf("%#v %v", rows, err)
			}
		})
	}
}

func TestCSVResumeAndErrors(t *testing.T) {
	r, err := NewCSVReader(strings.NewReader("a\n\nb\n\"unfinished"))
	if err != nil {
		t.Fatal(err)
	}
	for row, err := range r.Rows() {
		if err != nil || row.Index != 1 {
			t.Fatalf("%+v %v", row, err)
		}
		break
	}
	for row, err := range r.Rows() {
		if err != nil || row.Index != 3 {
			t.Fatalf("%+v %v", row, err)
		}
		break
	}
	for _, err := range r.Rows() {
		if err == nil {
			t.Fatal("expected parse error")
		}
	}
	if err = r.Close(); err != nil {
		t.Fatal(err)
	}
	for _, err := range r.Rows() {
		if !errors.Is(err, ErrReaderNotOpened) {
			t.Fatal(err)
		}
	}
	for _, input := range []string{`a"b`, `"a"b`, "a\rb", "\xff"} {
		r, err := NewCSVReader(strings.NewReader(input))
		if err != nil {
			t.Fatal(err)
		}
		for _, err := range r.Rows() {
			if err == nil {
				t.Fatalf("accepted %q", input)
			}
		}
	}
}

func readZipParts(t *testing.T, data []byte) map[string]string {
	t.Helper()
	zipReader, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	parts := make(map[string]string)
	for _, file := range zipReader.File {
		p, err := file.Open()
		if err != nil {
			t.Fatal(err)
		}
		content, err := io.ReadAll(p)
		p.Close()
		if err != nil {
			t.Fatal(err)
		}
		parts[file.Name] = string(content)
	}
	return parts
}

func TestXLSXRoundTrip(t *testing.T) {
	for _, inline := range []bool{false, true} {
		t.Run(fmt.Sprintf("inline=%t", inline), func(t *testing.T) {
			var out bytes.Buffer
			options := DefaultXLSXWriterOptions()
			options.ShouldUseInlineStrings = inline
			options.Date1904 = true
			w, err := NewXLSXWriter(&out, options)
			if err != nil {
				t.Fatal(err)
			}
			hidden, err := w.AddSheet("Hidden", SheetOptions{Hidden: true})
			if err != nil || hidden.Name() != "Hidden" {
				t.Fatal(err)
			}
			if err = w.WriteRow(RowFromValues([]any{"hidden"})); err != nil {
				t.Fatal(err)
			}
			if _, err = w.AddSheet("Data", SheetOptions{Active: true}); err != nil {
				t.Fatal(err)
			}
			now := time.Date(2026, 12, 15, 12, 30, 0, 0, time.UTC)
			special := " <tag> & _x0041_ "
			row := Row{Cells: []Cell{StringCell(special), EmptyCell(), BoolCell(true), IntCell(9007199254740993), NumericCell(2.5), DateTimeCell(now), DateIntervalCell(36 * time.Hour), FormulaCell("=1+2", int64(3)), ErrorCell("#DIV/0!"), FormulaCell("=\"ok\"", "ok"), StringCell("a\x01b")}, Height: 18, Hidden: true, Collapsed: true, OutlineLevel: 2}
			if err = w.WriteRow(row); err != nil {
				t.Fatal(err)
			}
			if err = w.WriteRow(RowFromValues([]any{special})); err != nil {
				t.Fatal(err)
			}
			if err = w.Close(); err != nil {
				t.Fatal(err)
			}
			parts := readZipParts(t, out.Bytes())
			_, hasShared := parts["xl/sharedStrings.xml"]
			if hasShared == inline || !strings.Contains(parts["xl/worksheets/sheet2.xml"], "<f>1+2</f>") {
				t.Fatal(parts)
			}
			r, err := openFixture(out.Bytes(), Limits{})
			if err != nil {
				t.Fatal(err)
			}
			defer r.Close()
			data := r.Sheets()[1]
			if r.Sheets()[0].IsVisible() || r.Sheets()[0].IsActive() || !data.IsVisible() || !data.IsActive() || data.Name() != "Data" || data.Index() != 2 || !r.Date1904() {
				t.Fatal("wrong workbook metadata")
			}
			for indexed, err := range data.Rows() {
				if err != nil {
					t.Fatal(err)
				}
				if indexed.Index != 1 {
					continue
				}
				got := indexed.Row
				if got.Height != 18 || !got.Hidden || !got.Collapsed || got.OutlineLevel != 2 {
					t.Fatalf("row metadata %#v", got)
				}
				want := []any{special, nil, true, int64(9007199254740993), 2.5, now, 36 * time.Hour, int64(3), "#DIV/0!", "ok", "ab"}
				for i, c := range got.Cells {
					value := cellValue(c)
					if d, ok := value.(time.Time); ok {
						value = d.UTC().Round(time.Microsecond)
					}
					if value != want[i] {
						t.Fatalf("column %d got %#v (%T), want %#v (%T)", i+1, value, value, want[i], want[i])
					}
				}
			}
		})
	}
}

func TestXLSXMetadata(t *testing.T) {
	var out bytes.Buffer
	o := DefaultXLSXWriterOptions()
	o.Properties = Properties{Title: "A & B", Creator: "Workbook author", Application: "Excel tests", Custom: map[string]any{"ready": true, "count": 3, "name": "text", "when": time.Unix(0, 0).UTC()}}
	o.WorkbookProtection = &WorkbookProtection{LockStructure: true}
	o.ColumnWidths = []ColumnWidth{{Min: 1, Max: 2, Width: 12}}
	w, err := NewXLSXWriter(&out, o)
	if err != nil {
		t.Fatal(err)
	}
	grid := false
	fit := 1
	_, err = w.AddSheet("Sales", SheetOptions{
		View:       &SheetView{RightToLeft: true, FreezeRows: 1, FreezeColumns: 1, ZoomScale: 110, ShowGridLines: &grid},
		AutoFilter: &AutoFilter{Range: "A1:B3"}, MergeCells: []MergeCell{{Range: "C2:D2"}},
		ColumnWidths: []ColumnWidth{{Min: 2, Width: 22}}, ColumnHidden: []ColumnHidden{{Min: 2, Hidden: true}},
		ColumnOutlineLevel: []ColumnOutlineLevel{{Min: 2, Level: 2}}, ColumnCollapsed: []ColumnCollapsed{{Min: 2, Collapsed: true}},
		SummaryRowsBelowDetail: &grid, SummaryColumnsRightOfDetail: &grid, PageSetup: &PageSetup{Orientation: "landscape", FitToWidth: &fit},
		PageMargin: &PageMargin{Left: 0.5, Right: 0.5}, HeaderFooter: &HeaderFooter{OddHeader: "A&B", EvenFooter: "page"},
		Protection: &SheetProtection{Sheet: true, Attributes: map[string]bool{"autoFilter": false}},
	})
	if err != nil {
		t.Fatal(err)
	}
	font := &Style{FontBold: true, FontItalic: true, FontUnderline: true, FontStrike: true, FontName: "Example Sans", FontSize: 12, FontColor: ColorBlue, BackgroundColor: ColorYellow, HorizontalAlignment: "center", VerticalAlignment: "top", WrapText: true, ShrinkToFit: true, NumberFormat: "0.00", Border: Border{Top: BorderPart{"thin", ColorRed}, Right: BorderPart{"double", ColorGreen}}}
	external := HyperlinkToURL("https://example.com/?a=1&b=2").WithTooltip("A&B")
	internal := HyperlinkToSheet("Sales").WithTooltip("same sheet")
	comment := &Comment{Author: "Workbook author", Runs: []TextRun{{Text: "a & ", Style: font}, {Text: "b"}}}
	if err = w.WriteRow(Row{Cells: []Cell{CellFromValue("External", WithCellStyle(font), WithCellHyperlink(&external), WithCellComment(comment)), CellFromValue("Internal", WithCellHyperlink(&internal))}}); err != nil {
		t.Fatal(err)
	}
	if err = w.Close(); err != nil {
		t.Fatal(err)
	}
	parts := readZipParts(t, out.Bytes())
	expected := map[string][]string{
		"xl/workbook.xml": {`lockStructure="1"`},
		"xl/worksheets/sheet1.xml": {`rightToLeft="true"`, `zoomScale="110"`, `showGridLines="false"`, `xSplit="1" ySplit="1" topLeftCell="B2"`,
			`min="2" max="2" width="22" customWidth="1" hidden="1" collapsed="1" outlineLevel="2"`, `ref="A1:B3"`, `ref="C2:D2"`,
			`summaryBelow="false" summaryRight="false"`, `orientation="landscape"`, `fitToWidth="1"`, `left="0.5"`, `differentOddEven="1"`, `autoFilter="false"`, `location="&#39;Sales&#39;!A1"`, `tooltip="A&amp;B"`, `legacyDrawing`},
		"xl/worksheets/_rels/sheet1.xml.rels": {`https://example.com/?a=1&amp;b=2`, `TargetMode="External"`, `../comments1.xml`},
		"xl/comments1.xml":                    {`authorId="0"`, `a &amp; `, `<rPr>`},
		"xl/drawings/vmlDrawing1.vml":         {`ObjectType="Note"`, `<x:Column>0</x:Column>`},
		"xl/styles.xml":                       {`formatCode="0.00"`, `<b/><i/><u/><strike/>`, `Example Sans`, `rgb="FFFFFF00"`, `horizontal="center" vertical="top" wrapText="1" shrinkToFit="1"`, `top style="thin"`, `right style="double"`},
		"docProps/core.xml":                   {`A &amp; B`, `Workbook author`},
		"docProps/app.xml":                    {`Excel tests`},
		"docProps/custom.xml":                 {`<vt:bool>true</vt:bool>`, `<vt:i8>3</vt:i8>`, `<vt:filetime>1970-01-01T00:00:00Z</vt:filetime>`},
	}
	for name, fragments := range expected {
		for _, fragment := range fragments {
			if !strings.Contains(parts[name], fragment) {
				t.Errorf("%s missing %s: %s", name, fragment, parts[name])
			}
		}
	}
	r, err := openFixture(out.Bytes(), Limits{})
	if err != nil {
		t.Fatal(err)
	}
	defer r.Close()
	if widths := r.Sheets()[0].ColumnWidths(); !reflect.DeepEqual(widths, []ColumnWidth{{Min: 1, Max: 1, Width: 12}, {Min: 2, Max: 2, Width: 22}}) {
		t.Fatalf("%#v", widths)
	}
}

func TestXLSXSparseCellsAndDates(t *testing.T) {
	sheet := worksheetFixture(`<row r="2"><c r="B2" t="s"><v>0</v></c><c r="D2" s="1"><v>60</v></c><c r="E2" t="d"><v>2026-12-15T12:30:00Z</v></c><c r="F2"><f>4+5</f></c></row><row r="4"/>`)
	data := workbookFixture(sheet,
		testPart{"xl/sharedStrings.xml", `<sst><si><r><t xml:space="preserve"> a </t></r><rPh><t>ignored</t></rPh><r><t>_xD83D__xDE00__x005F_x0041_</t></r></si></sst>`},
		testPart{"xl/styles.xml", `<styleSheet><numFmts><numFmt numFmtId="164" formatCode="m/d/yyyy"/></numFmts><cellXfs><xf numFmtId="0"/><xf numFmtId="164"/></cellXfs></styleSheet>`},
	)
	r, err := NewXLSXReader(bytes.NewReader(data), int64(len(data)), XLSXReaderOptions{ShouldPreserveEmptyRows: true, ShouldFormatDates: true})
	if err != nil {
		t.Fatal(err)
	}
	defer r.Close()
	var indexes []int
	for row, err := range r.Sheets()[0].Rows() {
		if err != nil {
			t.Fatal(err)
		}
		indexes = append(indexes, row.Index)
		if row.Index != 2 {
			continue
		}
		want := []any{nil, " a 😀_x0041_", nil, "2/29/1900", "2026-12-15 12:30:00", nil}
		for i, c := range row.Row.Cells {
			if cellValue(c) != want[i] {
				t.Fatalf("%d: %#v", i, c)
			}
		}
	}
	if !slices.Equal(indexes, []int{1, 2, 3, 4}) {
		t.Fatal(indexes)
	}
}

func TestXLSXTempCleanup(t *testing.T) {
	for _, test := range []struct {
		name   string
		output io.Writer
		badRow bool
	}{
		{"success", io.Discard, false}, {"row error", io.Discard, true}, {"output error", failWriter{}, false},
	} {
		t.Run(test.name, func(t *testing.T) {
			w, err := NewXLSXWriter(test.output)
			if err != nil {
				t.Fatal(err)
			}
			dir := w.temp
			s, err := w.CurrentSheet()
			if err != nil {
				t.Fatal(err)
			}
			for path, mode := range map[string]os.FileMode{dir: 0700, s.path: 0600} {
				info, err := os.Stat(path)
				if err != nil {
					t.Fatal(err)
				}
				if os.PathSeparator == '/' && info.Mode().Perm() != mode {
					t.Fatalf("%s: %o", path, info.Mode().Perm())
				}
			}
			if test.badRow {
				if err = w.WriteRow(Row{Cells: []Cell{NumericCell(math.NaN())}}); !errors.Is(err, ErrInvalidOption) {
					t.Fatal(err)
				}
			} else if err = w.WriteRow(RowFromValues([]any{"data"})); err != nil {
				t.Fatal(err)
			}
			err = w.Close()
			if (err != nil) != (test.badRow || test.name == "output error") {
				t.Fatalf("close: %v", err)
			}
			if _, err = os.Stat(dir); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("temporary directory remains: %v", err)
			}
		})
	}
}

type failWriter struct{}

func (failWriter) Write([]byte) (int, error) { return 0, io.ErrClosedPipe }

func TestXLSXAutomaticRollover(t *testing.T) {
	var out bytes.Buffer
	w, err := NewXLSXWriter(&out)
	if err != nil {
		t.Fatal(err)
	}
	first, err := w.CurrentSheet()
	if err != nil {
		t.Fatal(err)
	}
	first.count = maxExcelRows
	if err = w.WriteRow(RowFromValues([]any{"rollover"})); err != nil {
		t.Fatal(err)
	}
	if err = w.Close(); err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(readZipParts(t, out.Bytes())["xl/worksheets/sheet2.xml"], `<row r="1">`) {
		t.Fatal("second sheet lacks first row")
	}
	options := DefaultXLSXWriterOptions()
	options.ShouldCreateNewSheetsAutomatically = false
	w, err = NewXLSXWriter(io.Discard, options)
	if err != nil {
		t.Fatal(err)
	}
	first, err = w.CurrentSheet()
	if err != nil {
		t.Fatal(err)
	}
	first.count = maxExcelRows
	if err = w.WriteRow(Row{}); !errors.Is(err, ErrLimitExceeded) {
		t.Fatal(err)
	}
}

func TestFastExcelExportSources(t *testing.T) {
	type sample struct {
		Name string `excel:"Person Name"`
		ID   int    `json:"id"`
		Skip string `excel:"-"`
	}
	var seq iter.Seq[sample] = func(yield func(sample) bool) { yield(sample{"A", 7, "ignored"}) }
	var seq2 iter.Seq2[OrderedRow, error] = func(yield func(OrderedRow, error) bool) { yield(OrderedRow{{"Z", 1}, {"A", 2}}, nil) }
	for _, test := range []struct {
		name     string
		data     any
		expected string
	}{
		{"records", []Record{{"Z": 1, "A": 2}}, "A,Z\n2,1\n"},
		{"ordered", []OrderedRow{{{"Z", 1}, {"A", 2}}}, "Z,A\n1,2\n"},
		{"arrays", [][]any{{"x", 1}}, "0,1\nx,1\n"},
		{"structs", []any{sample{"A", 7, "ignored"}}, "Person Name,id\nA,7\n"},
		{"iterator", seq, "Person Name,id\nA,7\n"},
		{"iterator with errors", seq2, "Z,A\n1,2\n"},
	} {
		t.Run(test.name, func(t *testing.T) {
			var out bytes.Buffer
			if err := New(test.data).ConfigureCSV(',', '"', "UTF-8", false).ExportToWriter(&out, FormatCSV); err != nil {
				t.Fatal(err)
			}
			if got := out.String(); got != test.expected {
				t.Fatalf("got %q want %q", got, test.expected)
			}
		})
	}
}

func TestFastExcelImportFilters(t *testing.T) {
	filename := filepath.Join(t.TempDir(), "data.csv")
	csv := "Name,Name,,Fourth\nA,skip,x,one\nB,skip,y,two\nC,skip\nD,skip,z,four\n"
	if err := os.WriteFile(filename, []byte(csv), 0600); err != nil {
		t.Fatal(err)
	}
	f := New().HeaderRow(1).StartRow(3).LimitRows(2).OnlyColumns("C", "A", 2)
	rows, err := f.Import(filename)
	want := []Record{{"column_3": "y", "Name": "B", "Name_2": "skip"}, {"column_3": nil, "Name": "C", "Name_2": "skip"}}
	if err != nil || !reflect.DeepEqual(rows, want) {
		t.Fatalf("rows %#v error %v", rows, err)
	}
	var lazy []Record
	for row, err := range f.ImportLazy(filename) {
		if err != nil {
			t.Fatal(err)
		}
		lazy = append(lazy, row)
	}
	if !reflect.DeepEqual(lazy, want) {
		t.Fatal(lazy)
	}
	rows, err = f.ClearHeaderRow().ClearLimitRows().StartRow(1).LimitColumns("B").Import(filename)
	if err != nil || len(rows) != 4 || len(rows[0]) != 2 || rows[0]["Name_2"] != "skip" {
		t.Fatalf("%#v %v", rows, err)
	}
	rows, err = f.WithoutHeaders().StartRow(2).LimitRows(1).Import(filename)
	if err != nil || !reflect.DeepEqual(rows, []Record{{"0": "A", "1": "skip"}}) {
		t.Fatalf("%#v %v", rows, err)
	}
	for _, err := range f.Transpose().ImportLazy(filename) {
		if !errors.Is(err, ErrTransposeLazyUnsupported) {
			t.Fatal(err)
		}
	}
}

func TestFastExcelCallbacksAndSheets(t *testing.T) {
	dir := t.TempDir()
	filename := filepath.Join(dir, "book.xlsx")
	source := SheetCollection{
		{Name: "North", Data: []OrderedRow{{{"Name", "A"}, {"_internal", 7}}, {{"Name", "skip"}, {"_internal", 9}}}},
		{Name: "South", Data: []Record{{"Name": "B"}}},
		{Name: "Empty"},
	}
	export := New(source).HideColumnsPrefixedWith().RightToLeft().AutoSize()
	path, err := export.ExportWithCallback(filename, func(row any) (any, bool) {
		if fields, ok := row.(OrderedRow); ok {
			return row, fields[0].Value != "skip"
		}
		return row, true
	})
	if err != nil || path != filename {
		t.Fatalf("%s: %v", path, err)
	}
	imported, err := New().WithSheetsNames().ImportSheets(filename)
	if err != nil || len(imported) != 3 || imported[1].Name != "South" || imported[1].Rows[0]["Name"] != "B" || len(imported[0].Rows) != 1 || len(imported[0].Rows[0]) != 1 {
		t.Fatalf("%+v %v", imported, err)
	}
	selection, err := New().SheetByName("South").Import(filename)
	if err != nil || len(selection) != 1 || selection[0]["Name"] != "B" {
		t.Fatalf("%+v %v", selection, err)
	}
	if _, err = New().Sheet(5).Import(filename); !errors.Is(err, ErrSheetNotFound) {
		t.Fatal(err)
	}
	result, err := New().WithSheetsNames().WithSheetContext().ImportSheetsWithCallback(filename, func(sheet string, row Record) any {
		if sheet == "South" {
			return sheet + "/" + row["Name"].(string)
		}
		return nil
	})
	if err != nil || len(result) != 3 || len(result[0].Rows) != 0 || !reflect.DeepEqual(result[1].Rows, []any{"South/B"}) {
		t.Fatalf("%+v %v", result, err)
	}
	var out bytes.Buffer
	if err = New(source).ExportToWriter(&out, FormatCSV); !errors.Is(err, ErrMultipleSheetsUnsupported) {
		t.Fatal(err)
	}
	if err = New(source[:1]).ExportToWriter(&out, FormatCSV); err != nil {
		t.Fatal(err)
	}
	data, err := os.ReadFile(filename)
	if err != nil {
		t.Fatal(err)
	}
	parts := readZipParts(t, data)
	if !strings.Contains(parts["xl/worksheets/sheet3.xml"], `xml:space="preserve"> </t>`) || strings.Contains(parts["xl/worksheets/sheet3.xml"], "<cols>") {
		t.Fatal(parts["xl/worksheets/sheet3.xml"])
	}
}

func TestFastExcelSizingAndColumnTypes(t *testing.T) {
	var out bytes.Buffer
	values := []OrderedRow{{{"a", 1234}, {"b", "002"}, {"c", "longer\nline"}, {"d", "wrapped"}, {"e", nil}}}
	f := New(values).WithoutHeaders().StringValues().ColumnFormat(map[string]ColumnType{"b": ColumnNumber}).
		ColumnStyles(map[int]*Style{0: {FontBold: true, FontSize: 22}, 3: {WrapText: true}}).AutoSizeColumns(true, 12, 4)
	if err := f.ExportToWriter(&out, FormatXLSX); err != nil {
		t.Fatal(err)
	}
	r, err := openFixture(out.Bytes(), Limits{})
	if err != nil {
		t.Fatal(err)
	}
	defer r.Close()
	widths := r.Sheets()[0].ColumnWidths()
	if !reflect.DeepEqual(widths, []ColumnWidth{{Min: 1, Max: 1, Width: 9.92}, {Min: 2, Max: 2, Width: 4}, {Min: 3, Max: 3, Width: 8}}) {
		t.Fatalf("%#v", widths)
	}
	for indexed, err := range r.Sheets()[0].Rows() {
		if err != nil {
			t.Fatal(err)
		}
		row := indexed.Row
		if row.Cells[0].Kind != CellString || row.Cells[0].Value != "1234" || row.Cells[1].Kind != CellNumeric || row.Cells[1].Value != int64(2) {
			t.Fatalf("%+v", row)
		}
	}
}

func TestFastExcelTransposeAndStreamStop(t *testing.T) {
	var out bytes.Buffer
	if err := New([][]any{{1, 2}, {3, 4}}).WithoutHeaders().Transpose().ConfigureCSV(',', '"', "UTF-8", false).ExportToWriter(&out, FormatCSV); err != nil {
		t.Fatal(err)
	}
	if out.String() != "1,3\n2,4\n" {
		t.Fatal(out.String())
	}
	filename := filepath.Join(t.TempDir(), "data.csv")
	if err := os.WriteFile(filename, []byte("A,B\nx,y\nz,q\n"), 0600); err != nil {
		t.Fatal(err)
	}
	rows, err := New().Transpose().Import(filename)
	want := []Record{{"0": "x", "1": "z"}, {"0": "y", "1": "q"}}
	if err != nil || !reflect.DeepEqual(rows, want) {
		t.Fatalf("%#v %v", rows, err)
	}
	count := 0
	for row, err := range New().ImportLazy(filename) {
		if err != nil || row["A"] != "x" {
			t.Fatalf("%#v %v", row, err)
		}
		count++
		break
	}
	if count != 1 {
		t.Fatal(count)
	}
	produced := 0
	source := iter.Seq[[]any](func(yield func([]any) bool) {
		for i := range 10 {
			produced++
			if !yield([]any{i}) {
				return
			}
		}
	})
	if err := New(source).WithoutHeaders().LimitRows(2).ExportToWriter(io.Discard, FormatXLSX); err != nil || produced != 2 {
		t.Fatalf("%d %v", produced, err)
	}
}

func TestWriterAndCallbackErrors(t *testing.T) {
	failed := errors.New("source error")
	seq := iter.Seq2[[]any, error](func(yield func([]any, error) bool) {
		if yield([]any{1}, nil) {
			yield(nil, failed)
		}
	})
	filename := filepath.Join(t.TempDir(), "data.xlsx")
	if _, err := New(seq).Export(filename); !errors.Is(err, failed) {
		t.Fatal(err)
	}
	if _, err := os.Stat(filename); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("partial output: %v", err)
	}
	if err := New([][]any{{1}}).ExportToWriterWithCallback(io.Discard, FormatXLSX, func(_ []any) ([]any, error) { return nil, failed }); !errors.Is(err, failed) {
		t.Fatal(err)
	}
	var out bytes.Buffer
	if err := New([][]any{{1}}).ExportToWriterWithCallback(&out, FormatCSV, func(_ []any) ([]any, bool, error) { return nil, false, nil }); err != nil {
		t.Fatal(err)
	}
	if err := New().ExportToWriter(io.Discard, FormatODS); !errors.Is(err, ErrUnsupportedFormat) {
		t.Fatal(err)
	}
	if _, err := New().ImportReader(bytes.NewReader(nil), 0, FormatODS); !errors.Is(err, ErrUnsupportedFormat) {
		t.Fatal(err)
	}
}

func TestDetectFormat(t *testing.T) {
	csv := []byte("A,B\n1,2")
	xlsx := workbookFixture(worksheetFixture(""))
	ods := zipFixture([]testPart{{"mimetype", "application/vnd.oasis.opendocument.spreadsheet"}, {"content.xml", strings.Repeat("x", 128<<10)}})
	for _, test := range []struct {
		data       []byte
		name, mime string
		want       Format
	}{
		{xlsx, "EXPORT.CSV", "application/vnd.oasis.opendocument.spreadsheet", FormatCSV},
		{xlsx, "", "text/csv; charset=utf-8", FormatCSV},
		{xlsx, "", "application/octet-stream", FormatXLSX},
		{ods, "", "", FormatODS},
		{csv, "unknown", "", FormatCSV},
		{[]byte{0, 1, 2}, "", "", FormatAuto},
	} {
		if got := DetectFormatReader(bytes.NewReader(test.data), int64(len(test.data)), test.name, test.mime); got != test.want {
			t.Fatalf("%v != %v", got, test.want)
		}
	}
	filename := filepath.Join(t.TempDir(), "no-extension")
	if err := os.WriteFile(filename, ods, 0600); err != nil {
		t.Fatal(err)
	}
	if format, err := DetectFormat(filename); err != nil || format != FormatODS {
		t.Fatalf("%v %v", format, err)
	}
}

func TestXLSXPackageRootWorksheetTarget(t *testing.T) {
	data := zipFixture([]testPart{
		{"_rels/.rels", `<Relationships><Relationship Id="root" Type="officeDocument" Target="/xl/workbook.xml"/></Relationships>`},
		{"xl/workbook.xml", `<workbook xmlns:r="r"><sheets><sheet name="Data" sheetId="1" r:id="sheet"/></sheets></workbook>`},
		{"xl/_rels/workbook.xml.rels", `<Relationships><Relationship Id="sheet" Type="worksheet" Target="/xl/worksheets/data.xml"/></Relationships>`},
		{"xl/worksheets/data.xml", worksheetFixture(`<row><c t="inlineStr"><is><t>external writer</t></is></c></row>`)},
	})
	rows, err := New().WithoutHeaders().ImportReader(bytes.NewReader(data), int64(len(data)), FormatXLSX)
	if err != nil || !reflect.DeepEqual(rows, []Record{{"0": "external writer"}}) {
		t.Fatalf("%#v %v", rows, err)
	}
}
