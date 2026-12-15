package excel_test

import (
	"bytes"
	"fmt"
	"strings"

	"github.com/bowerbird-si/laravel-go-excel"
)

func Example() {
	rows := []excel.OrderedRow{{{Name: "Product", Value: "Notebook"}, {Name: "Count", Value: 3}}}
	var workbook bytes.Buffer
	if err := excel.New(rows).ExportToWriter(&workbook, excel.FormatXLSX); err != nil {
		panic(err)
	}
	sheet, err := excel.New().ImportReader(bytes.NewReader(workbook.Bytes()), int64(workbook.Len()), excel.FormatXLSX)
	if err != nil {
		panic(err)
	}
	fmt.Println(sheet[0]["Product"], sheet[0]["Count"])
	// Output: Notebook 3
}

func ExampleFastExcel_ImportCSVReader() {
	input := strings.NewReader("Product;Count\nNotebook;3\nPencil;8\n")
	rows, err := excel.New().ConfigureCSV(';', '"', "UTF-8", false).LimitRows(1).ImportCSVReader(input)
	if err != nil {
		panic(err)
	}
	fmt.Println(rows[0]["Product"], rows[0]["Count"])
	// Output: Notebook 3
}

func ExampleColumnLetters() {
	letters, err := excel.ColumnLetters(27)
	if err != nil {
		panic(err)
	}
	fmt.Println(letters)
	// Output: AA
}
