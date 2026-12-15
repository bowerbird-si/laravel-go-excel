package excel

import (
	"bytes"
	"encoding/json"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"iter"
	"os"
	"path/filepath"
	"reflect"
	"strconv"
	"strings"
	"testing"
	"time"
)

const oracleDir = "testdata/conformance"

type oracleCase map[string]json.RawMessage

func conformanceCase(t *testing.T, file, id string) oracleCase {
	t.Helper()
	var suite struct{ Cases []oracleCase }
	decodeOracle(t, readOracleFile(t, file+".json"), &suite)
	for _, c := range suite.Cases {
		if oracleValue[string](t, c, "id") == id {
			return c
		}
	}
	t.Fatalf("missing fixture %s#%s", file, id)
	return nil
}

func readOracleFile(t *testing.T, path string) []byte {
	t.Helper()
	data, err := os.ReadFile(filepath.Join(oracleDir, path))
	if err != nil {
		t.Fatal(err)
	}
	return data
}

func decodeOracle(t *testing.T, data []byte, target any) {
	t.Helper()
	if err := json.Unmarshal(data, target); err != nil {
		t.Fatal(err)
	}
}

func oracleValue[T any](t *testing.T, c oracleCase, key string) T {
	t.Helper()
	var value T
	decodeOracle(t, c[key], &value)
	return value
}

func compareOracle(t *testing.T, label string, got, want any) {
	t.Helper()
	if !reflect.DeepEqual(got, want) {
		t.Errorf("%s\ngot:  %+v\nwant: %+v", label, got, want)
	}
}

// JSON comparison bridges Go integers and the corresponding PHP JSON numbers.
func compareOracleJSON(t *testing.T, got any, want json.RawMessage) {
	t.Helper()
	data, err := json.Marshal(got)
	if err != nil {
		t.Fatal(err)
	}
	var actual, expected any
	decodeOracle(t, data, &actual)
	decodeOracle(t, want, &expected)
	compareOracle(t, "PHP JSON output", actual, expected)
}

type oracleCell struct {
	Type     string
	Value    any
	Formula  string
	Computed any
}

type oracleRow struct {
	Number int `json:"row_num"`
	Cells  []oracleCell
}

type oracleSheet struct {
	Index   int
	Name    string
	Active  *bool `json:"is_active"`
	Visible *bool `json:"is_visible"`
	Rows    []oracleRow
}

func conformanceCell(cell Cell) oracleCell {
	switch cell.Kind {
	case CellEmpty:
		return oracleCell{Type: "empty"}
	case CellString:
		return oracleCell{Type: "string", Value: cell.Value}
	case CellBoolean:
		return oracleCell{Type: "bool", Value: cell.Value}
	case CellError:
		return oracleCell{Type: "error", Value: cell.Value}
	case CellNumeric:
		switch n := cell.Value.(type) {
		case int64:
			return oracleCell{Type: "int", Value: float64(n)}
		case uint64:
			return oracleCell{Type: "int", Value: float64(n)}
		default:
			return oracleCell{Type: "float", Value: n}
		}
	case CellDateTime:
		return oracleCell{Type: "datetime", Value: cell.Value.(time.Time).Format("2006-01-02T15:04:05")}
	case CellDateInterval:
		d := cell.Value.(time.Duration).Round(time.Second)
		return oracleCell{Type: "dateinterval", Value: fmt.Sprintf("P0Y0M0DT%dH%dM%dS", d/time.Hour, d%time.Hour/time.Minute, d%time.Minute/time.Second)}
	case CellFormula:
		computed := cell.ComputedValue
		if i, ok := computed.(int64); ok {
			computed = float64(i)
		}
		return oracleCell{Type: "formula", Formula: cell.Value.(string), Computed: computed}
	default:
		panic(fmt.Sprintf("unrecognized cell kind %d", cell.Kind))
	}
}

func conformanceRows(t *testing.T, rows iter.Seq2[IndexedRow, error], preserve, xlsx bool) []oracleRow {
	t.Helper()
	result := []oracleRow{}
	for row, err := range rows {
		if err != nil {
			t.Fatal(err)
		}
		number := row.Index
		if !preserve {
			// PHP numbers yielded rows consecutively. Go exposes the physical row.
			number = len(result) + 1
		}
		cells := make([]oracleCell, 0, len(row.Row.Cells))
		for _, cell := range row.Row.Cells {
			cells = append(cells, conformanceCell(cell))
		}
		if xlsx {
			cells = omitTrailingEmptyCells(cells)
		}
		result = append(result, oracleRow{number, cells})
	}
	return result
}

// OpenSpout can pad rows to the worksheet dimension. Go streams the cells
// present in each row. Interior empty cells must still match exactly.
func omitTrailingEmptyCells(cells []oracleCell) []oracleCell {
	for len(cells) > 0 && cells[len(cells)-1].Type == "empty" {
		cells = cells[:len(cells)-1]
	}
	return cells
}

func conformanceWorkbook(t *testing.T, data []byte, expected []oracleSheet, opt XLSXReaderOptions) {
	t.Helper()
	r, err := NewXLSXReader(bytes.NewReader(data), int64(len(data)), opt)
	if err != nil {
		t.Fatal(err)
	}
	defer r.Close()
	sheets := r.Sheets()
	if len(sheets) != len(expected) {
		t.Fatalf("sheets = %d, want %d", len(sheets), len(expected))
	}
	for i, want := range expected {
		sheet := sheets[i]
		compareOracle(t, "sheet name", sheet.Name(), want.Name)
		compareOracle(t, "sheet index", sheet.Index(), want.Index+1)
		if want.Active != nil {
			compareOracle(t, "active sheet", sheet.IsActive(), *want.Active)
		}
		if want.Visible != nil {
			compareOracle(t, "visible sheet", sheet.IsVisible(), *want.Visible)
		}
		for j := range want.Rows {
			want.Rows[j].Cells = omitTrailingEmptyCells(want.Rows[j].Cells)
		}
		compareOracle(t, want.Name+" rows", conformanceRows(t, sheet.Rows(), opt.ShouldPreserveEmptyRows, true), want.Rows)
	}
}

func conformanceXLSX(t *testing.T, id string) (oracleCase, []byte) {
	t.Helper()
	c := conformanceCase(t, "openspout-xlsx", id)
	return c, readOracleFile(t, oracleValue[string](t, c, "file"))
}

func conformanceExportXLSX(t *testing.T, f *FastExcel, cb any, c oracleCase, key string) []byte {
	t.Helper()
	path := filepath.Join(t.TempDir(), "export.xlsx")
	got, err := f.ExportWithCallback(path, cb)
	if err != nil {
		t.Fatal(err)
	}
	compareOracle(t, "exported path", got, path)
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if key != "" {
		conformanceWorkbook(t, data, oracleValue[[]oracleSheet](t, c, key), XLSXReaderOptions{})
	}
	return data
}

func conformanceCSVRead(t *testing.T, data []byte, opt CSVReaderOptions, want []oracleRow) {
	t.Helper()
	reader, err := NewCSVReader(bytes.NewReader(data), opt)
	if err != nil {
		t.Fatal(err)
	}
	defer reader.Close()
	compareOracle(t, "CSV rows", conformanceRows(t, reader.Rows(), opt.ShouldPreserveEmptyRows, false), want)
}

func conformanceCSVWrite(t *testing.T, opt CSVWriterOptions, rows []oracleRow, want []byte) {
	t.Helper()
	var out bytes.Buffer
	writer, err := NewCSVWriter(&out, opt)
	if err != nil {
		t.Fatal(err)
	}
	for _, row := range rows {
		values := make([]any, len(row.Cells))
		for i, cell := range row.Cells {
			values[i] = cell.Value
		}
		if err := writer.WriteRow(RowFromValues(values)); err != nil {
			t.Fatal(err)
		}
	}
	if err := writer.Close(); err != nil {
		t.Fatal(err)
	}
	compareOracle(t, "CSV bytes", out.String(), string(want))
}

// TestConformanceCSVBasicBOMQuoting checks byte-exact CSV writing and typed reading.
func TestConformanceCSVBasicBOMQuoting(t *testing.T) {
	c := conformanceCase(t, "openspout-csv", "csv-basic-bom-quoting")
	data, rows := oracleValue[[]byte](t, c, "raw_base64"), oracleValue[[]oracleRow](t, c, "rows")
	conformanceCSVRead(t, data, DefaultCSVReaderOptions(), rows)
	conformanceCSVWrite(t, DefaultCSVWriterOptions(), rows, data)
}

// TestConformanceCSVCustomDelimiterEnclosure checks separator, quotes, BOM and EOL options.
func TestConformanceCSVCustomDelimiterEnclosure(t *testing.T) {
	c := conformanceCase(t, "openspout-csv", "csv-custom-delimiter-enclosure")
	delimiter := []rune(oracleValue[string](t, c, "delimiter"))[0]
	enclosure := []rune(oracleValue[string](t, c, "enclosure"))[0]
	data, rows := oracleValue[[]byte](t, c, "raw_base64"), oracleValue[[]oracleRow](t, c, "rows")
	conformanceCSVRead(t, data, CSVReaderOptions{FieldDelimiter: delimiter, FieldEnclosure: enclosure}, rows)
	conformanceCSVWrite(t, CSVWriterOptions{FieldDelimiter: delimiter, FieldEnclosure: enclosure,
		ShouldAddBOM: oracleValue[bool](t, c, "bom"), EOL: oracleValue[string](t, c, "eol")}, rows, data)
}

// TestConformanceCSVEncodings checks conversion from each PHP fixture encoding.
func TestConformanceCSVEncodings(t *testing.T) {
	c := conformanceCase(t, "openspout-csv", "csv-encodings")
	for encoding, sample := range oracleValue[map[string]oracleCase](t, c, "samples") {
		t.Run(encoding, func(t *testing.T) {
			rows := oracleValue[[]oracleRow](t, sample, "rows")
			if encoding == "UTF-16LE" {
				// PHP fgetcsv emits a phantom empty record at the final UTF-16LE newline.
				compareOracle(t, "PHP trailing record", rows[len(rows)-1], oracleRow{3, []oracleCell{{Type: "empty"}}})
				rows = rows[:len(rows)-1]
			}
			conformanceCSVRead(t, oracleValue[[]byte](t, sample, "raw_base64"), CSVReaderOptions{Encoding: encoding}, rows)
		})
	}
}

// TestConformanceCSVPreserveEmptyRows checks skipped and preserved blank records.
func TestConformanceCSVPreserveEmptyRows(t *testing.T) {
	c := conformanceCase(t, "openspout-csv", "csv-preserve-empty-rows")
	data := oracleValue[[]byte](t, c, "raw_base64")
	conformanceCSVRead(t, data, DefaultCSVReaderOptions(), oracleValue[[]oracleRow](t, c, "rows_skip_empty"))
	conformanceCSVRead(t, data, CSVReaderOptions{ShouldPreserveEmptyRows: true}, oracleValue[[]oracleRow](t, c, "rows_preserve_empty"))
}

func conformanceXML(t *testing.T, data string, target any) {
	t.Helper()
	if err := xml.Unmarshal([]byte(data), target); err != nil {
		t.Fatal(err)
	}
}

// TestConformanceXLSXCellTypes checks primitive cells, Unicode and literal OOXML escapes.
func TestConformanceXLSXCellTypes(t *testing.T) {
	c, data := conformanceXLSX(t, "xlsx-cell-types-basic")
	want := oracleValue[[]oracleSheet](t, c, "sheets")
	// PHP reports the inline string as a formula. Verify the oracle's value and
	// use the type actually stored in A3 so text cannot become a live formula.
	php := want[0].Rows[2].Cells[0]
	compareOracle(t, "PHP interpretation of A3", php, oracleCell{Type: "formula", Formula: "=1+1"})
	sheet := readZipParts(t, data)["xl/worksheets/sheet1.xml"]
	if !strings.Contains(sheet, `r="A3" s="0" t="inlineStr"><is><t>=1+1</t>`) {
		t.Fatal("PHP workbook no longer stores A3 as inline text")
	}
	want[0].Rows[2].Cells[0] = oracleCell{Type: "string", Value: php.Formula}
	conformanceWorkbook(t, data, want, XLSXReaderOptions{})
	var out bytes.Buffer
	opts := DefaultXLSXWriterOptions()
	opts.PreserveImportedFormulas = true
	w, err := NewXLSXWriter(&out, opts)
	if err != nil {
		t.Fatal(err)
	}
	r, err := NewXLSXReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	defer r.Close()
	for row, err := range r.Sheets()[0].Rows() {
		if err != nil {
			t.Fatal(err)
		}
		if err := w.WriteRow(row.Row); err != nil {
			t.Fatal(err)
		}
	}
	if err := w.Close(); err != nil {
		t.Fatal(err)
	}
	conformanceWorkbook(t, out.Bytes(), want, XLSXReaderOptions{})
}

// TestConformanceXLSXSharedStrings checks shared and inline storage of the same rows.
func TestConformanceXLSXSharedStrings(t *testing.T) {
	c, data := conformanceXLSX(t, "xlsx-shared-strings")
	want := oracleValue[[]oracleSheet](t, c, "sheets")
	conformanceWorkbook(t, data, want, XLSXReaderOptions{})
	for _, inline := range []bool{false, true} {
		t.Run(fmt.Sprintf("inline=%t", inline), func(t *testing.T) {
			var out bytes.Buffer
			opt := DefaultXLSXWriterOptions()
			opt.ShouldUseInlineStrings = inline
			w, err := NewXLSXWriter(&out, opt)
			if err != nil {
				t.Fatal(err)
			}
			for _, row := range [][]any{{"Department", "Status"}, {"Engineering", "Active"},
				{"Engineering", "Active"}, {"Design", "Pending"}} {
				if err := w.WriteRow(RowFromValues(row)); err != nil {
					t.Fatal(err)
				}
			}
			if err := w.Close(); err != nil {
				t.Fatal(err)
			}
			parts := readZipParts(t, out.Bytes())
			_, shared := parts["xl/sharedStrings.xml"]
			compareOracle(t, "shared strings part", shared, !inline)
			conformanceWorkbook(t, out.Bytes(), want, XLSXReaderOptions{})
		})
	}
}

// TestConformanceXLSXDates1900 checks date values and ShouldFormatDates.
func TestConformanceXLSXDates1900(t *testing.T) {
	c, data := conformanceXLSX(t, "xlsx-dates-1900")
	conformanceWorkbook(t, data, oracleValue[[]oracleSheet](t, c, "sheets"), XLSXReaderOptions{})
	conformanceWorkbook(t, data, oracleValue[[]oracleSheet](t, c, "sheets_formatted"), XLSXReaderOptions{ShouldFormatDates: true})
}

// TestConformanceXLSXDates1904 checks date values in a 1904-system workbook.
func TestConformanceXLSXDates1904(t *testing.T) {
	c, data := conformanceXLSX(t, "xlsx-dates-1904")
	conformanceWorkbook(t, data, oracleValue[[]oracleSheet](t, c, "sheets"), XLSXReaderOptions{})
	r, err := NewXLSXReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	defer r.Close()
	compareOracle(t, "1904 date system", r.Date1904(), true)
}

// TestConformanceXLSXDateIntervals checks elapsed durations and their formatting.
func TestConformanceXLSXDateIntervals(t *testing.T) {
	c, data := conformanceXLSX(t, "xlsx-date-intervals")
	want := oracleValue[[]oracleSheet](t, c, "sheets")
	conformanceWorkbook(t, data, want, XLSXReaderOptions{})
	want[0].Rows[1].Cells[1] = oracleCell{Type: "string", Value: "2:30:15"}
	want[0].Rows[2].Cells[1] = oracleCell{Type: "string", Value: "28:00:00"}
	conformanceWorkbook(t, data, want, XLSXReaderOptions{ShouldFormatDates: true})
}

// TestConformanceXLSXPhoneticErrorISODate checks phonetic runs, errors and ISO dates.
func TestConformanceXLSXPhoneticErrorISODate(t *testing.T) {
	c, data := conformanceXLSX(t, "xlsx-phonetic-error-isodate")
	conformanceWorkbook(t, data, oracleValue[[]oracleSheet](t, c, "sheets"), XLSXReaderOptions{})
}

// TestConformanceXLSXSparseEmptyRows checks physical row indexes and empty-row preservation.
func TestConformanceXLSXSparseEmptyRows(t *testing.T) {
	c, data := conformanceXLSX(t, "xlsx-sparse-empty-rows")
	conformanceWorkbook(t, data, oracleValue[[]oracleSheet](t, c, "sheets_skip_empty"), XLSXReaderOptions{})
	conformanceWorkbook(t, data, oracleValue[[]oracleSheet](t, c, "sheets_preserve_empty"), XLSXReaderOptions{ShouldPreserveEmptyRows: true})
	r, err := NewXLSXReader(bytes.NewReader(data), int64(len(data)))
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
	}
	compareOracle(t, "physical row indexes", indexes, []int{1, 4})
}

type oracleColumn struct {
	Min         int      `json:"min" xml:"min,attr"`
	Max         int      `json:"max" xml:"max,attr"`
	Width       *float64 `json:"width" xml:"width,attr"`
	Hidden      bool     `json:"hidden" xml:"hidden,attr"`
	Collapsed   bool     `json:"collapsed" xml:"collapsed,attr"`
	Outline     int      `json:"outline_level" xml:"outlineLevel,attr"`
	CustomWidth bool     `json:"-" xml:"customWidth,attr"`
}

type oracleSheetMetadata struct {
	Columns      []oracleColumn `json:"cols"`
	Merges       []string       `json:"merge_cells"`
	AutoFilter   string         `json:"auto_filter"`
	RTL          bool           `json:"right_to_left"`
	ShowGrid     bool           `json:"show_grid_lines"`
	FreezeRow    int            `json:"freeze_row"`
	FreezeColumn int            `json:"freeze_col"`
}

func conformanceSheetMetadata(t *testing.T, part string) oracleSheetMetadata {
	t.Helper()
	var worksheet struct {
		Cols   []oracleColumn `xml:"cols>col"`
		Filter struct {
			Ref string `xml:"ref,attr"`
		} `xml:"autoFilter"`
		Merges []struct {
			Ref string `xml:"ref,attr"`
		} `xml:"mergeCells>mergeCell"`
		View struct {
			RTL  bool  `xml:"rightToLeft,attr"`
			Grid *bool `xml:"showGridLines,attr"`
			Pane struct {
				X int `xml:"xSplit,attr"`
				Y int `xml:"ySplit,attr"`
			} `xml:"pane"`
		} `xml:"sheetViews>sheetView"`
	}
	conformanceXML(t, part, &worksheet)
	cols := append([]oracleColumn{}, worksheet.Cols...)
	for i := range cols {
		if !cols[i].CustomWidth {
			cols[i].Width = nil
		}
		cols[i].CustomWidth = false
	}
	merges := make([]string, len(worksheet.Merges))
	for i, m := range worksheet.Merges {
		merges[i] = m.Ref
	}
	return oracleSheetMetadata{cols, merges, worksheet.Filter.Ref, worksheet.View.RTL,
		worksheet.View.Grid == nil || *worksheet.View.Grid, worksheet.View.Pane.Y, worksheet.View.Pane.X}
}

func checkOracleMetadata(t *testing.T, data []byte, c oracleCase) map[string]string {
	t.Helper()
	parts := readZipParts(t, data)
	meta := oracleValue[struct{ Sheets []oracleSheetMetadata }](t, c, "metadata")
	for i, sheet := range meta.Sheets {
		part := fmt.Sprintf("xl/worksheets/sheet%d.xml", i+1)
		compareOracle(t, part+" metadata", conformanceSheetMetadata(t, parts[part]), sheet)
	}
	return parts
}

func conformanceWriteSheets(t *testing.T, opt XLSXWriterOptions, sheets SheetCollection) []byte {
	t.Helper()
	var out bytes.Buffer
	w, err := NewXLSXWriter(&out, opt)
	if err != nil {
		t.Fatal(err)
	}
	for _, spec := range sheets {
		_, err := w.AddSheet(spec.Name, spec.Options)
		if err != nil {
			t.Fatal(err)
		}
		for _, row := range spec.Data.([]Row) {
			if err := w.WriteRow(row); err != nil {
				t.Fatal(err)
			}
		}
	}
	if err := w.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}

// TestConformanceXLSXMultiSheet checks sheet order, visibility and invalid names.
func TestConformanceXLSXMultiSheet(t *testing.T) {
	c, data := conformanceXLSX(t, "xlsx-multi-sheet")
	want := oracleValue[[]oracleSheet](t, c, "sheets")
	conformanceWorkbook(t, data, want, XLSXReaderOptions{})
	sheets := SheetCollection{
		{Name: "Summary", Data: []Row{RowFromValues([]any{"Key", "Val"}), RowFromValues([]any{"total", 2})}},
		{Name: "HiddenData", Options: SheetOptions{Hidden: true}, Data: []Row{RowFromValues([]any{"Secret", "1"})}},
		{Name: "Orders", Data: []Row{RowFromValues([]any{"Order", "Amount"}), RowFromValues([]any{"ORD-1", 99})}},
	}
	conformanceWorkbook(t, conformanceWriteSheets(t, DefaultXLSXWriterOptions(), sheets), want, XLSXReaderOptions{})
	w, err := NewXLSXWriter(&bytes.Buffer{})
	if err != nil {
		t.Fatal(err)
	}
	defer w.Close()
	if _, err := w.AddSheet("Summary"); err != nil {
		t.Fatal(err)
	}
	sheet, err := w.AddSheet("Candidate")
	if err != nil {
		t.Fatal(err)
	}
	for _, item := range oracleValue[[]struct {
		Name     string
		Rejected bool
	}](t, c, "invalid_sheet_names") {
		compareOracle(t, fmt.Sprintf("reject sheet name %q", item.Name),
			errors.Is(sheet.SetName(item.Name), ErrInvalidSheetName), item.Rejected)
	}
}

// TestConformanceXLSXLayoutMetadata checks column layout, merged cells, filters, views and properties.
func TestConformanceXLSXLayoutMetadata(t *testing.T) {
	c, data := conformanceXLSX(t, "xlsx-layout-and-metadata")
	want := oracleValue[[]oracleSheet](t, c, "sheets_with_merges")
	conformanceWorkbook(t, data, want, XLSXReaderOptions{})
	grid := false
	opt := DefaultXLSXWriterOptions()
	opt.Properties = Properties{Title: "Quarterly Report", Subject: "Finance", Creator: "Bowerbird SI",
		Keywords: "excel,report", Description: "Synthetic conformance workbook", Category: "Reports", LastModifiedBy: "OpenSpout"}
	layout := SheetOptions{
		View:       &SheetView{RightToLeft: true, ShowGridLines: &grid, FreezeRows: 1, FreezeColumns: 1},
		AutoFilter: &AutoFilter{Range: "A2:C4"}, MergeCells: []MergeCell{{Range: "A1:C1"}},
		ColumnWidths:       []ColumnWidth{{Min: 1, Max: 1, Width: 25.5}, {Min: 2, Max: 3, Width: 15}},
		ColumnHidden:       []ColumnHidden{{Min: 4, Max: 4, Hidden: true}},
		ColumnCollapsed:    []ColumnCollapsed{{Min: 5, Max: 5, Collapsed: true}},
		ColumnOutlineLevel: []ColumnOutlineLevel{{Min: 5, Max: 5, Level: 1}},
	}
	rows := []Row{RowFromValues([]any{"Merged Banner"}), RowFromValues([]any{"ColA", "ColB", "ColC"}),
		RowFromValues([]any{"v1", 10, 20}), RowFromValues([]any{"v2", 30, 40})}
	output := conformanceWriteSheets(t, opt, SheetCollection{{Name: "Layout", Options: layout, Data: rows}})
	conformanceWorkbook(t, output, want, XLSXReaderOptions{})
	props := oracleValue[oracleCase](t, c, "metadata")["properties"]
	for _, workbook := range [][]byte{data, output} {
		parts := checkOracleMetadata(t, workbook, c)
		var core struct {
			Fields []struct {
				XMLName xml.Name
				Text    string `xml:",chardata"`
			} `xml:",any"`
		}
		conformanceXML(t, parts["docProps/core.xml"], &core)
		properties := make(map[string]string)
		for _, field := range core.Fields {
			if field.Text != "" && field.XMLName.Local != "created" && field.XMLName.Local != "modified" && field.XMLName.Local != "revision" {
				properties[field.XMLName.Local] = field.Text
			}
		}
		compareOracleJSON(t, properties, props)
	}
}

type conformanceFont struct {
	Bold      *struct{} `xml:"b"`
	Italic    *struct{} `xml:"i"`
	Underline *struct{} `xml:"u"`
	Strike    *struct{} `xml:"strike"`
	Size      struct {
		Value float64 `xml:"val,attr"`
	} `xml:"sz"`
	Name struct {
		Value string `xml:"val,attr"`
	} `xml:"name"`
	Color struct {
		RGB string `xml:"rgb,attr"`
	} `xml:"color"`
}

type conformanceBorder struct {
	Line  string `xml:"style,attr"`
	Color struct {
		RGB string `xml:"rgb,attr"`
	} `xml:"color"`
}

func conformanceCellStyles(t *testing.T, data []byte) map[string]Style {
	t.Helper()
	parts := readZipParts(t, data)
	var styles struct {
		Fonts []conformanceFont `xml:"fonts>font"`
		Fills []struct {
			Color struct {
				RGB string `xml:"rgb,attr"`
			} `xml:"patternFill>fgColor"`
		} `xml:"fills>fill"`
		Borders []struct {
			Top    conformanceBorder `xml:"top"`
			Bottom conformanceBorder `xml:"bottom"`
		} `xml:"borders>border"`
		Formats []struct {
			ID   int    `xml:"numFmtId,attr"`
			Code string `xml:"formatCode,attr"`
		} `xml:"numFmts>numFmt"`
		XFs []struct {
			Font      int `xml:"fontId,attr"`
			Fill      int `xml:"fillId,attr"`
			Border    int `xml:"borderId,attr"`
			Format    int `xml:"numFmtId,attr"`
			Alignment struct {
				Horizontal string `xml:"horizontal,attr"`
				Vertical   string `xml:"vertical,attr"`
				Wrap       bool   `xml:"wrapText,attr"`
				Shrink     bool   `xml:"shrinkToFit,attr"`
				Rotation   int    `xml:"textRotation,attr"`
			} `xml:"alignment"`
		} `xml:"cellXfs>xf"`
	}
	var sheet struct {
		Cells []struct {
			Ref   string `xml:"r,attr"`
			Style int    `xml:"s,attr"`
		} `xml:"sheetData>row>c"`
	}
	conformanceXML(t, parts["xl/styles.xml"], &styles)
	conformanceXML(t, parts["xl/worksheets/sheet1.xml"], &sheet)
	normalizeColor := func(rgb string) Color {
		if len(rgb) == 6 {
			rgb = "FF" + rgb
		}
		return Color(rgb)
	}
	border := func(b conformanceBorder) BorderPart { return BorderPart{b.Line, normalizeColor(b.Color.RGB)} }
	formats := map[int]string{4: "#,##0.00"}
	for _, format := range styles.Formats {
		formats[format.ID] = format.Code
	}
	result := make(map[string]Style)
	for _, cell := range sheet.Cells {
		xf := styles.XFs[cell.Style]
		font := styles.Fonts[xf.Font]
		edges := styles.Borders[xf.Border]
		fontColor := normalizeColor(font.Color.RGB)
		if fontColor == "" {
			fontColor = ColorBlack
		}
		result[cell.Ref] = Style{
			FontBold: font.Bold != nil, FontItalic: font.Italic != nil, FontUnderline: font.Underline != nil,
			FontStrike: font.Strike != nil, FontSize: font.Size.Value, FontName: font.Name.Value,
			FontColor: fontColor, BackgroundColor: normalizeColor(styles.Fills[xf.Fill].Color.RGB),
			Border:              Border{Top: border(edges.Top), Bottom: border(edges.Bottom)},
			HorizontalAlignment: xf.Alignment.Horizontal, VerticalAlignment: xf.Alignment.Vertical,
			WrapText: xf.Alignment.Wrap, ShrinkToFit: xf.Alignment.Shrink, TextRotation: xf.Alignment.Rotation,
			NumberFormat: formats[xf.Format],
		}
	}
	return result
}

// TestConformanceXLSXFullStyles checks effective styles through each cell's style reference.
func TestConformanceXLSXFullStyles(t *testing.T) {
	c, data := conformanceXLSX(t, "xlsx-styles-full")
	want := oracleValue[[]oracleSheet](t, c, "sheets")
	conformanceWorkbook(t, data, want, XLSXReaderOptions{})
	colors := oracleValue[map[string]string](t, c, "color_helpers")
	compareOracle(t, "RGB channels", string(RGB(0x1e, 0x40, 0xaf))[2:], colors["rgb_1e40af"])
	compareOracle(t, "ARGB yellow", styleColor(ColorYellow), colors["argb_yellow"])
	header := &Style{
		FontBold: true, FontItalic: true, FontUnderline: true, FontSize: 14, FontName: "Georgia",
		FontColor: RGB(0x1e, 0x40, 0xaf), BackgroundColor: ColorYellow,
		HorizontalAlignment: "center", VerticalAlignment: "center", WrapText: true,
		Border: Border{Top: BorderPart{"dashed", ColorBlack}, Bottom: BorderPart{"thick", RGB(0, 0x20, 0x60)}},
	}
	number := &Style{FontStrike: true, FontName: "Arial", FontSize: 11, FontColor: ColorBlack,
		TextRotation: 45, ShrinkToFit: true, NumberFormat: "#,##0.00"}
	rows := []Row{
		{Cells: []Cell{StringCell("Item"), StringCell("Amount")}, Style: header},
		RowFromValues([]any{"Widget", CellFromValue(1234.5, WithCellStyle(number))}),
	}
	output := conformanceWriteSheets(t, DefaultXLSXWriterOptions(), SheetCollection{{Name: "Sheet1", Data: rows}})
	conformanceWorkbook(t, output, want, XLSXReaderOptions{})
	got, php := conformanceCellStyles(t, output), conformanceCellStyles(t, data)
	for _, ref := range []string{"A1", "B1", "B2"} {
		compareOracle(t, ref+" style", got[ref], php[ref])
	}
}

func conformanceExportCase(t *testing.T, id string) oracleCase {
	t.Helper()
	return conformanceCase(t, "fastexcel-export", "fe-export-"+id)
}

// orderedInput uses the JSON object order because worksheet column order is observable.
func orderedInput(t *testing.T, c oracleCase) []OrderedRow {
	t.Helper()
	var rows []OrderedRow
	for _, raw := range oracleValue[[]json.RawMessage](t, c, "input") {
		decoder := json.NewDecoder(bytes.NewReader(raw))
		if token, err := decoder.Token(); err != nil || token != json.Delim('{') {
			t.Fatalf("expected a fixture row object, got %v (%v)", token, err)
		}
		var fields OrderedRow
		for decoder.More() {
			key, err := decoder.Token()
			if err != nil {
				t.Fatal(err)
			}
			var value any
			if err := decoder.Decode(&value); err != nil {
				t.Fatal(err)
			}
			fields = append(fields, Field{key.(string), value})
		}
		rows = append(rows, fields)
	}
	return rows
}

func conformanceExportCSV(t *testing.T, f *FastExcel, c oracleCase) {
	t.Helper()
	var out bytes.Buffer
	if err := f.ExportToWriter(&out, FormatCSV); err != nil {
		t.Fatal(err)
	}
	compareOracle(t, "CSV bytes", out.String(), string(oracleValue[[]byte](t, c, "csv_base64")))
}

// TestConformanceExportBasicXLSX checks constructor data and the XLSX export path.
func TestConformanceExportBasicXLSX(t *testing.T) {
	c := conformanceExportCase(t, "basic-xlsx")
	conformanceExportXLSX(t, New(orderedInput(t, c)), nil, c, "sheets")
}

// TestConformanceExportBasicCSV checks Data and the CSV export defaults.
func TestConformanceExportBasicCSV(t *testing.T) {
	c := conformanceExportCase(t, "basic-csv")
	conformanceExportCSV(t, New().Data(orderedInput(t, c)), c)
}

// TestConformanceExportConfigureCSV checks delimiter, enclosure and BOM configuration.
func TestConformanceExportConfigureCSV(t *testing.T) {
	c := conformanceExportCase(t, "configure-csv")
	f := New([]OrderedRow{{{"name", "A;B"}, {"note", "Hi #there#"}}}).ConfigureCSV(';', '#', "UTF-8", false)
	conformanceExportCSV(t, f, c)
}

// TestConformanceExportCallbackSkip checks mapped and skipped callback results.
func TestConformanceExportCallbackSkip(t *testing.T) {
	c := conformanceExportCase(t, "callback-and-skip")
	input := []Record{{"id": 1, "name": "alice"}, {"id": 2, "name": "bob"}, {"id": 3, "name": "carol"}, {"id": 4}}
	cb := func(row Record) any {
		switch row["id"] {
		case 2:
			return nil
		case 4:
			return false
		default:
			return OrderedRow{{"ID", row["id"]}, {"UPPER", strings.ToUpper(row["name"].(string))}}
		}
	}
	conformanceExportXLSX(t, New(input), cb, c, "sheets")
}

// TestConformanceExportGeneratorLimit verifies the generator stops at the data row cap.
func TestConformanceExportGeneratorLimit(t *testing.T) {
	c := conformanceExportCase(t, "generator-and-limit")
	var yielded int
	source := iter.Seq[OrderedRow](func(yield func(OrderedRow) bool) {
		for i, k := range []string{"a", "b", "c"} {
			yielded++
			if !yield(OrderedRow{{"k", k}, {"v", (i + 1) * 10}}) {
				return
			}
		}
	})
	conformanceExportXLSX(t, New(source).LimitRows(2), nil, c, "sheets")
	compareOracle(t, "generator rows consumed", yielded, 2)
}

// TestConformanceExportWithoutHeaders checks positional XLSX output without a header.
func TestConformanceExportWithoutHeaders(t *testing.T) {
	c := conformanceExportCase(t, "without-headers")
	basic := conformanceExportCase(t, "basic-xlsx")
	conformanceExportXLSX(t, New(orderedInput(t, basic)).WithoutHeaders(), nil, c, "sheets")
}

// TestConformanceExportMultiSheet checks ordered named sheets, empty tabs and CSV rejection.
func TestConformanceExportMultiSheet(t *testing.T) {
	c := conformanceExportCase(t, "multi-sheet")
	sheets := SheetCollection{
		{Name: "Users", Data: []OrderedRow{{{"id", 1}, {"name", "Jane"}}}},
		{Name: "Empty"},
		{Name: "Orders", Data: []OrderedRow{{{"order_id", 101}, {"total", 50}}}},
	}
	f := New(sheets)
	out := conformanceExportXLSX(t, f, nil, c, "sheets")
	checkOracleMetadata(t, out, c)
	err := f.ExportToWriter(&bytes.Buffer{}, FormatCSV)
	compareOracle(t, "multi-sheet CSV rejection", errors.Is(err, ErrMultipleSheetsUnsupported), oracleValue[bool](t, c, "multi_sheet_csv_rejected"))
}

// TestConformanceExportTranspose checks the transposed values and numeric header keys.
func TestConformanceExportTranspose(t *testing.T) {
	c := conformanceExportCase(t, "transpose")
	conformanceExportXLSX(t, New(orderedInput(t, c)).Transpose(), nil, c, "sheets")
}

// TestConformanceExportHiddenColumns checks the default and custom prefixes.
func TestConformanceExportHiddenColumns(t *testing.T) {
	c := conformanceExportCase(t, "hide-columns")
	input := []OrderedRow{
		{{"Name", "Jane"}, {"_role", "admin"}, {"City", "Ghent"}, {"tmp_flag", 1}},
		{{"Name", "John"}, {"_role", "user"}, {"City", "Antwerp"}, {"tmp_flag", 0}},
	}
	conformanceExportXLSX(t, New(input).HideColumnsPrefixedWith(), nil, c, "default_prefix_sheets")
	conformanceExportXLSX(t, New(input).HideColumnsPrefixedWith("tmp_"), nil, c, "custom_prefix_sheets")
}

// TestConformanceExportStringValuesColumnFormat checks per-column conversion precedence.
func TestConformanceExportStringValuesColumnFormat(t *testing.T) {
	c := conformanceExportCase(t, "string-values-and-column-format")
	f := New(orderedInput(t, c)).StringValues().ColumnFormat(map[string]ColumnType{
		"id": ColumnNumber, "price": ColumnNumber, "code": ColumnString,
	})
	conformanceExportXLSX(t, f, nil, c, "sheets")
}

// TestConformanceExportEscapeFormulas checks raw formulas and safe text in XLSX and CSV.
func TestConformanceExportEscapeFormulas(t *testing.T) {
	c := conformanceExportCase(t, "escape-formulas")
	input := []OrderedRow{{{"label", "safe"}, {"expr", "=SUM(A1:A2)"}}}
	raw := oracleValue[[]oracleSheet](t, c, "raw_sheets")
	rawCell := &raw[0].Rows[1].Cells[1]
	compareOracle(t, "PHP interpretation of uncached B2", *rawCell,
		oracleCell{Type: "formula", Formula: "=SUM(A1:A2)", Computed: float64(0)})
	// PHP reports 0 for an absent cache on an untyped formula cell. Both
	// workbooks leave the cache absent so Excel can evaluate the expression.
	rawCell.Computed = nil
	conformanceWorkbook(t, readOracleFile(t, oracleValue[string](t, c, "raw_file")), raw, XLSXReaderOptions{})
	conformanceWorkbook(t, conformanceExportXLSX(t, New(input).EscapeFormulas(false), nil, c, ""), raw, XLSXReaderOptions{})
	want := oracleValue[[]oracleSheet](t, c, "escaped_sheets")
	php := want[0].Rows[1].Cells[1]
	compareOracle(t, "PHP interpretation of B2", php, oracleCell{Type: "formula", Formula: "=SUM(A1:A2)"})
	escaped := readZipParts(t, readOracleFile(t, oracleValue[string](t, c, "escaped_file")))["xl/worksheets/sheet1.xml"]
	if !strings.Contains(escaped, "<t>"+php.Formula+"</t>") || strings.Contains(escaped, "<f>") {
		t.Fatal("PHP escaped XLSX must store the formula expression as text")
	}
	want[0].Rows[1].Cells[1] = oracleCell{Type: "string", Value: php.Formula}
	for _, f := range []*FastExcel{New(input), New(input).EscapeFormulas(true)} {
		data := conformanceExportXLSX(t, f, nil, c, "")
		conformanceWorkbook(t, data, want, XLSXReaderOptions{})
	}
	for _, enabled := range []bool{false, true} {
		var out bytes.Buffer
		if err := New(input).EscapeFormulas(enabled).ExportToWriter(&out, FormatCSV); err != nil {
			t.Fatal(err)
		}
		prefix := ""
		if enabled {
			prefix = "'"
		}
		compareOracle(t, "CSV formula", out.String(), "\uFEFFlabel,expr\nsafe,"+prefix+php.Formula+"\n")
	}
}

// TestConformanceExportStylesRTLOptions verifies style inheritance, raw styles and writer options.
func TestConformanceExportStylesRTLOptions(t *testing.T) {
	c := conformanceExportCase(t, "styles-rtl-options")
	f := New([]OrderedRow{
		{{"name", "Jane"}, {"note", CellFromValue("paid", WithCellStyle(&Style{FontBold: true}))}},
		{{"name", "John"}, {"note", "pending"}},
	}).HeaderStyle(&Style{FontBold: true}).
		RowsStyle(&Style{FontSize: 13, BackgroundColor: RGB(0xed, 0xed, 0xed)}).
		HeaderColumnStyles(map[int]*Style{0: {BackgroundColor: ColorYellow}}).
		ColumnStyles(map[int]*Style{1: {FontColor: RGB(0, 0x70, 0xc0)}}).
		RightToLeft().ConfigureOptions(func(o *Options) {
		o.XLSXWriter.ColumnWidths = []ColumnWidth{{Min: 1, Max: 1, Width: 32}}
	}).ConfigureXLSXWriter(func(o *XLSXWriterOptions) {
		o.ShouldUseInlineStrings = false
	})
	output := conformanceExportXLSX(t, f, nil, c, "sheets")
	parts := checkOracleMetadata(t, output, c)
	if !strings.Contains(parts["xl/worksheets/sheet1.xml"], `t="s"`) || parts["xl/sharedStrings.xml"] == "" {
		t.Fatal("ConfigureXLSXWriter did not enable shared strings")
	}
	got := conformanceCellStyles(t, output)
	want := conformanceCellStyles(t, readOracleFile(t, oracleValue[string](t, c, "file")))
	compareOracle(t, "effective cell styles", got, want)
}

// TestConformanceExportAutoSizeColumns checks multiline widths, bold font scaling and wrap.
func TestConformanceExportAutoSizeColumns(t *testing.T) {
	c := conformanceExportCase(t, "auto-size-columns")
	f := New([]OrderedRow{
		{{"Short", "Hi"}, {"LongText", "Short line\nThis is a much longer second line for width"}, {"Wrapped", strings.Repeat("W", 50)}, {"Empty", ""}},
		{{"Short", "OK"}, {"LongText", "Tiny"}, {"Wrapped", strings.Repeat("X", 50)}, {"Empty", ""}},
	}).HeaderStyle(&Style{FontBold: true, FontSize: 14}).
		ColumnStyles(map[int]*Style{2: {WrapText: true}}).
		AutoSizeColumns(true, 30, 10)
	checkOracleMetadata(t, conformanceExportXLSX(t, f, nil, c, ""), c)
}

func conformanceImportCase(t *testing.T, id string) (oracleCase, string) {
	t.Helper()
	c := conformanceCase(t, "fastexcel-import", "fe-import-"+id)
	return c, filepath.Join(oracleDir, oracleValue[string](t, c, "file"))
}

func importOracleRows(t *testing.T, f *FastExcel, path string) []Record {
	t.Helper()
	rows, err := f.Import(path)
	if err != nil {
		t.Fatal(err)
	}
	return rows
}

func collectOracleRows[T any](t *testing.T, seq iter.Seq2[T, error]) []T {
	t.Helper()
	var rows []T
	for row, err := range seq {
		if err != nil {
			t.Fatal(err)
		}
		rows = append(rows, row)
	}
	return rows
}

// TestConformanceImportBasicXLSX checks importing the PHP-generated basic workbook.
func TestConformanceImportBasicXLSX(t *testing.T) {
	c, path := conformanceImportCase(t, "basic-xlsx")
	compareOracleJSON(t, importOracleRows(t, New(), path), c["rows"])
}

func positionalOracleRows(rows []Record) [][]any {
	result := make([][]any, len(rows))
	for i, row := range rows {
		result[i] = make([]any, len(row))
		for j := range result[i] {
			result[i][j] = row[strconv.Itoa(j)]
		}
	}
	return result
}

// TestConformanceImportWithoutHeaders checks positional rows, including the first row.
func TestConformanceImportWithoutHeaders(t *testing.T) {
	c, path := conformanceImportCase(t, "without-headers")
	compareOracleJSON(t, positionalOracleRows(importOracleRows(t, New().WithoutHeaders(), path)), c["rows"])
}

// TestConformanceImportHeadersNormalization checks empty, duplicate and date headers and ragged rows.
func TestConformanceImportHeadersNormalization(t *testing.T) {
	c, path := conformanceImportCase(t, "headers-normalization")
	compareOracleJSON(t, importOracleRows(t, New(), path), c["rows"])
}

// TestConformanceImportStartHeaderLimitRows checks chunked imports and eager/lazy limits.
func TestConformanceImportStartHeaderLimitRows(t *testing.T) {
	c, path := conformanceImportCase(t, "start-header-limit-rows")
	compareOracleJSON(t, importOracleRows(t, New().StartRow(2), path), c["start_row_2"])
	f := New().HeaderRow(2).StartRow(4).LimitRows(2)
	compareOracleJSON(t, importOracleRows(t, f, path), c["header_2_start_4_limit_2"])
	compareOracleJSON(t, collectOracleRows(t, f.ImportLazy(path)), c["lazy_header_2_start_4_limit_2"])
}

// TestConformanceImportLimitOnlyColumns checks projection, precedence and validation.
func TestConformanceImportLimitOnlyColumns(t *testing.T) {
	c, path := conformanceImportCase(t, "limit-and-only-columns")
	for _, tc := range []struct {
		key string
		f   *FastExcel
	}{
		{"limit_columns_c", New().LimitColumns("C")},
		{"limit_columns_2", New().LimitColumns(2)},
		{"only_columns_d_b_a", New().OnlyColumns("D", 2, "A")},
		{"only_columns_overrides_limit", New().LimitColumns(2).OnlyColumns("E", "A")},
		{"limit_overrides_only", New().OnlyColumns("E", "A").LimitColumns(2)},
	} {
		t.Run(tc.key, func(t *testing.T) {
			compareOracleJSON(t, importOracleRows(t, tc.f, path), c[tc.key])
		})
	}
	// The transpose representation exposes projected column order in Go.
	projected := importOracleRows(t, New().OnlyColumns("D", "B", "A").Transpose(), path)
	compareOracleJSON(t, positionalOracleRows(projected), json.RawMessage(`[[40,41],[20,21],[10,11]]`))
	want := oracleValue[map[string]bool](t, c, "only_columns_validation_errors")
	for key, columns := range map[string][]any{
		"empty": {}, "duplicate_letter_and_num": {"A", 1}, "zero": {0}, "invalid_ref": {"A1"},
	} {
		_, err := New().OnlyColumns(columns...).Import(path)
		compareOracle(t, key, errors.Is(err, ErrInvalidColumnRef), want[key])
	}
}

// TestConformanceImportCallbackLazy compares eager and lazy mapping and rejection of lazy transpose.
func TestConformanceImportCallbackLazy(t *testing.T) {
	c, path := conformanceImportCase(t, "callback-and-lazy")
	cb := func(row Record) any {
		if row["id"] == int64(1) {
			return false
		}
		return Record{"upper_name": strings.ToUpper(row["name"].(string))}
	}
	rows, err := New().ImportWithCallback(path, cb)
	if err != nil {
		t.Fatal(err)
	}
	compareOracleJSON(t, rows, c["callback_rows"])
	compareOracleJSON(t, collectOracleRows(t, New().ImportLazyWithCallback(path, cb)), c["lazy_callback_rows"])
	var rejected bool
	for _, err := range New().Transpose().ImportLazy(path) {
		rejected = errors.Is(err, ErrTransposeLazyUnsupported)
	}
	compareOracle(t, "lazy transpose rejection", rejected, oracleValue[bool](t, c, "lazy_transpose_rejected"))
}

// TestConformanceImportSheetsContext checks selecting sheets and callback sheet names.
func TestConformanceImportSheetsContext(t *testing.T) {
	c, path := conformanceImportCase(t, "sheets-and-context")
	compareOracleJSON(t, importOracleRows(t, New().Sheet(3), path), c["sheet_by_index_3"])
	compareOracleJSON(t, importOracleRows(t, New().SheetByName("Orders"), path), c["sheet_by_name_orders"])
	sheets, err := New().ImportSheets(path)
	if err != nil {
		t.Fatal(err)
	}
	positional := make([][]Record, len(sheets))
	for i, sheet := range sheets {
		compareOracle(t, "positional sheet index", sheet.Index, i+1)
		compareOracle(t, "positional sheet name", sheet.Name, "")
		positional[i] = append([]Record{}, sheet.Rows...)
	}
	compareOracleJSON(t, positional, c["import_sheets_positional"])
	sheets, err = New().WithSheetsNames().ImportSheets(path)
	if err != nil {
		t.Fatal(err)
	}
	named := make(map[string][]Record)
	for _, sheet := range sheets {
		named[sheet.Name] = append([]Record{}, sheet.Rows...)
	}
	compareOracleJSON(t, named, c["import_sheets_named"])
	withContext, err := New().WithSheetsNames().WithSheetContext().ImportSheetsWithCallback(path, func(name string, row Record) Record {
		row["_sheet"] = name
		return row
	})
	if err != nil {
		t.Fatal(err)
	}
	contextRows := make(map[string][]any)
	for _, sheet := range withContext {
		contextRows[sheet.Name] = append([]any{}, sheet.Rows...)
	}
	compareOracleJSON(t, contextRows, c["import_sheets_with_context"])
}

// TestConformanceImportTranspose checks values transposed from the PHP workbook.
func TestConformanceImportTranspose(t *testing.T) {
	c, path := conformanceImportCase(t, "transpose")
	rows, err := New().ImportTransposed(path)
	if err != nil {
		t.Fatal(err)
	}
	compareOracle(t, "transposed column count", len(rows), 3)
	compareOracleJSON(t, rows, c["rows"])
}

// TestConformanceImportCSVSniffing checks custom GBK CSV and extensionless input detection.
func TestConformanceImportCSVSniffing(t *testing.T) {
	c := conformanceCase(t, "fastexcel-import", "fe-import-csv-and-sniffing")
	for _, tc := range []struct {
		filename string
		data     []byte
		f        *FastExcel
		want     string
	}{
		{"gbk.csv", oracleValue[[]byte](t, c, "gbk_csv_base64"), New().ConfigureCSV(';', '#', "GBK", true), "gbk_rows"},
		{"xlsx-upload", readOracleFile(t, oracleValue[string](t, c, "sniff_xlsx_file")), New(), "sniff_xlsx_rows"},
		{"csv-upload", []byte(oracleValue[string](t, c, "sniff_csv_raw")), New(), "sniff_csv_rows"},
	} {
		t.Run(tc.filename, func(t *testing.T) {
			path := filepath.Join(t.TempDir(), tc.filename)
			if err := os.WriteFile(path, tc.data, 0600); err != nil {
				t.Fatal(err)
			}
			compareOracleJSON(t, importOracleRows(t, tc.f, path), c[tc.want])
		})
	}
}

// TestConformanceODSDivergence checks that ODS file import and export are rejected.
func TestConformanceODSDivergence(t *testing.T) {
	filename := filepath.Join(t.TempDir(), "sheet.ods")
	_, err := New().Export(filename)
	if !errors.Is(err, ErrUnsupportedFormat) {
		t.Fatalf("ODS export: %v", err)
	}
	if err := os.WriteFile(filename, nil, 0600); err != nil {
		t.Fatal(err)
	}
	_, err = New().Import(filename)
	if !errors.Is(err, ErrUnsupportedFormat) {
		t.Fatalf("ODS import: %v", err)
	}
}

// TestConformanceConfigureWriterReplacement checks that ConfigureWriter receives
// the export destination, preserves multi-sheet boundaries for *XLSXWriter,
// rejects multi-sheet exports through single-sheet writers, and protects
// Export(path) from overwriting an existing file if a custom writer ignores w.
func TestConformanceConfigureWriterReplacement(t *testing.T) {
	c := conformanceExportCase(t, "basic-csv")
	var called bool
	dir := t.TempDir()
	csvPath := filepath.Join(dir, "custom.csv")
	f := New(orderedInput(t, c)).ConfigureWriter(func(w io.Writer, options *Options, format Format) (RowWriter, error) {
		called = true
		compareOracle(t, "format", format, FormatCSV)
		return NewCSVWriter(w, options.CSVWriter)
	})
	if _, err := f.Export(csvPath); err != nil {
		t.Fatal(err)
	}
	if !called {
		t.Fatal("writer factory was not called")
	}
	got, err := os.ReadFile(csvPath)
	if err != nil {
		t.Fatal(err)
	}
	compareOracle(t, "replacement CSV", string(got), string(oracleValue[[]byte](t, c, "csv_base64")))

	// A custom writer that ignores the supplied destination must not overwrite path with an empty file.
	sentinelPath := filepath.Join(dir, "existing.csv")
	if err := os.WriteFile(sentinelPath, []byte("keep-me\n"), 0600); err != nil {
		t.Fatal(err)
	}
	var elsewhere bytes.Buffer
	err = func() error {
		_, err := New(orderedInput(t, c)).ConfigureWriter(func(_ io.Writer, options *Options, _ Format) (RowWriter, error) {
			return NewCSVWriter(&elsewhere, options.CSVWriter)
		}).Export(sentinelPath)
		return err
	}()
	if !errors.Is(err, ErrInvalidOption) {
		t.Fatalf("expected ErrInvalidOption when custom writer ignores destination, got %v", err)
	}
	preserved, err := os.ReadFile(sentinelPath)
	if err != nil || string(preserved) != "keep-me\n" {
		t.Fatalf("existing file overwritten: %q (%v)", preserved, err)
	}

	// Custom *XLSXWriter preserves multi-sheet boundaries and names.
	sheets := SheetCollection{
		{Name: "North", Data: []OrderedRow{{{Name: "City", Value: "Oslo"}}}},
		{Name: "South", Data: []OrderedRow{{{Name: "City", Value: "Milan"}}}},
	}
	xlsxPath := filepath.Join(dir, "multi.xlsx")
	if _, err := New(sheets).ConfigureWriter(func(w io.Writer, options *Options, format Format) (RowWriter, error) {
		compareOracle(t, "format", format, FormatXLSX)
		return NewXLSXWriter(w, options.XLSXWriter)
	}).Export(xlsxPath); err != nil {
		t.Fatal(err)
	}
	imported, err := New().WithSheetsNames().ImportSheets(xlsxPath)
	if err != nil || len(imported) != 2 || imported[0].Name != "North" || imported[1].Name != "South" {
		t.Fatalf("custom XLSXWriter sheets = %+v (%v)", imported, err)
	}

	// Non-XLSX custom RowWriter rejects multi-sheet exports rather than merging tabs.
	var discard bytes.Buffer
	err = New(sheets).ConfigureWriter(func(w io.Writer, options *Options, _ Format) (RowWriter, error) {
		return NewCSVWriter(w, options.CSVWriter)
	}).ExportToWriter(&discard, FormatXLSX)
	if !errors.Is(err, ErrMultipleSheetsUnsupported) {
		t.Fatalf("expected ErrMultipleSheetsUnsupported, got %v", err)
	}
}

// TestConformanceConfigureWriterFallback checks that nil selects the default
// writer and that the factory's option changes apply to that writer.
func TestConformanceConfigureWriterFallback(t *testing.T) {
	f := New([][]any{{"left", "right"}}).WithoutHeaders().
		ConfigureWriter(func(_ io.Writer, options *Options, format Format) (RowWriter, error) {
			compareOracle(t, "format", format, FormatCSV)
			options.CSVWriter.FieldDelimiter = ';'
			options.CSVWriter.ShouldAddBOM = false
			return nil, nil
		})
	var out bytes.Buffer
	write, err := f.PrepareExport(FormatCSV, nil)
	if err != nil {
		t.Fatal(err)
	}
	if err := write(&out); err != nil {
		t.Fatal(err)
	}
	compareOracle(t, "fallback CSV", out.String(), "left;right\n")
}

// TestConformanceCSVScalarSerialization checks OpenSpout boolean and date
// serialization (including UTC +00:00 and non-UTC offsets) and the package's
// minimal quoting of CSV fields.
func TestConformanceCSVScalarSerialization(t *testing.T) {
	var out bytes.Buffer
	w, err := NewCSVWriter(&out, CSVWriterOptions{EOL: "\r\n"})
	if err != nil {
		t.Fatal(err)
	}
	whenUTC := time.Date(2026, 12, 15, 11, 12, 13, 0, time.UTC)
	whenCET := time.Date(2026, 12, 15, 11, 12, 13, 0, time.FixedZone("CET", 3600))
	row := RowFromValues([]any{true, false, whenUTC, whenCET, "has spaces", "a,b", `a"b`, "a\nb", "a\rb"})
	if err := w.WriteRow(row); err != nil {
		t.Fatal(err)
	}
	if err := w.Close(); err != nil {
		t.Fatal(err)
	}
	compareOracle(t, "typed CSV", out.String(), "1,0,2026-12-15T11:12:13+00:00,2026-12-15T11:12:13+01:00,has spaces,\"a,b\",\"a\"\"b\",\"a\nb\",\"a\rb\"\r\n")
	compareOracle(t, "date header", toStrings([]any{whenCET}), []string{"2026-12-15 11:12:13"})
}
