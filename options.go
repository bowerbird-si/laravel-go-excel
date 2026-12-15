package excel

import "compress/flate"

const defaultMaxScratchBytes = 512 << 20

// Format identifies the spreadsheet format selected by OpenSpout and FastExcel.
type Format uint8

const (
	// FormatAuto requests spreadsheet format detection.
	FormatAuto Format = iota
	// FormatXLSX selects Excel OOXML workbooks.
	FormatXLSX
	// FormatCSV selects delimited text.
	FormatCSV
	// FormatODS identifies OpenDocument spreadsheets.
	FormatODS
)

// CSVReaderOptions configures the OpenSpout-style CSV reader.
type CSVReaderOptions struct {
	// FieldDelimiter separates fields.
	FieldDelimiter rune
	// FieldEnclosure quotes fields.
	FieldEnclosure rune
	// Encoding selects the input character encoding.
	Encoding string
	// ShouldPreserveEmptyRows emits blank records when true.
	ShouldPreserveEmptyRows bool
	// Limits bounds input resources.
	Limits Limits
}

// DefaultCSVReaderOptions returns UTF-8 comma-delimited CSV options.
func DefaultCSVReaderOptions() CSVReaderOptions {
	return CSVReaderOptions{FieldDelimiter: ',', FieldEnclosure: '"', Encoding: "UTF-8"}
}

// CSVWriterOptions configures the OpenSpout-style CSV writer.
type CSVWriterOptions struct {
	// FieldDelimiter separates fields.
	FieldDelimiter rune
	// FieldEnclosure quotes fields.
	FieldEnclosure rune
	// ShouldAddBOM emits a UTF-8 byte order mark.
	ShouldAddBOM bool
	// EOL is the record separator, "\n" or "\r\n".
	EOL string
	// EscapeFormulas prefixes formula-leading text with an apostrophe.
	EscapeFormulas bool
}

// DefaultCSVWriterOptions returns comma-delimited CSV options with a UTF-8 BOM.
func DefaultCSVWriterOptions() CSVWriterOptions {
	return CSVWriterOptions{FieldDelimiter: ',', FieldEnclosure: '"', ShouldAddBOM: true, EOL: "\n"}
}

// XLSXReaderOptions configures the OpenSpout-style XLSX reader.
type XLSXReaderOptions struct {
	// ShouldFormatDates returns dates as Excel-formatted strings.
	ShouldFormatDates bool
	// ShouldPreserveEmptyRows emits blank and intervening sparse rows.
	ShouldPreserveEmptyRows bool
	// Limits bounds input resources.
	Limits Limits
}

// XLSXWriterOptions configures the OpenSpout-style XLSX writer.
// Start with DefaultXLSXWriterOptions to change an individual setting.
type XLSXWriterOptions struct {
	// TempDir is the parent for private scratch files. Empty uses the OS temporary directory.
	TempDir string
	// MaxScratchBytes bounds serialized worksheet bytes on disk across all sheets.
	// Zero uses the default of 512 MiB.
	MaxScratchBytes int64
	// PreserveImportedFormulas writes formulas read from XLSX instead of their cached values.
	PreserveImportedFormulas bool
	// ShouldUseInlineStrings stores strings with their cells.
	ShouldUseInlineStrings bool
	// ShouldCreateNewSheetsAutomatically rolls over at the Excel row limit.
	ShouldCreateNewSheetsAutomatically bool
	// CompressionLevel is flate.DefaultCompression or a level from zero to nine.
	CompressionLevel int
	// Date1904 selects the 1904 date system.
	Date1904 bool
	// Properties contains document metadata.
	Properties Properties
	// FallbackStyle styles cells without an explicit style.
	FallbackStyle *Style
	// SheetOptions contains default settings for all sheets.
	SheetOptions SheetOptions
	// WorkbookProtection supplies workbook protection attributes.
	WorkbookProtection *WorkbookProtection
	// SheetView sets the default worksheet view.
	SheetView *SheetView
	// AutoFilter sets a default worksheet filter.
	AutoFilter *AutoFilter
	// MergeCells sets default merged ranges.
	MergeCells []MergeCell
	// ColumnWidths sets default column widths.
	ColumnWidths []ColumnWidth
	// ColumnHidden sets default hidden columns.
	ColumnHidden []ColumnHidden
	// ColumnCollapsed sets default collapsed columns.
	ColumnCollapsed []ColumnCollapsed
	// ColumnOutlineLevel sets default column outline levels.
	ColumnOutlineLevel []ColumnOutlineLevel
	// SummaryRowsBelowDetail specifies the default row summary placement.
	SummaryRowsBelowDetail *bool
	// SummaryColumnsRightOfDetail specifies the default column summary placement.
	SummaryColumnsRightOfDetail *bool
	// PageSetup sets default print configuration.
	PageSetup *PageSetup
	// PageMargin sets default print margins.
	PageMargin *PageMargin
	// HeaderFooter sets default print headers and footers.
	HeaderFooter *HeaderFooter
	// SheetProtection sets default worksheet protection.
	SheetProtection *SheetProtection
}

// DefaultXLSXWriterOptions returns inline strings, automatic rollover, and default DEFLATE compression.
func DefaultXLSXWriterOptions() XLSXWriterOptions {
	return XLSXWriterOptions{ShouldUseInlineStrings: true, ShouldCreateNewSheetsAutomatically: true, CompressionLevel: flate.DefaultCompression, MaxScratchBytes: defaultMaxScratchBytes}
}

// Options groups the reader and writer settings used by FastExcel::configureOptions.
type Options struct {
	// CSVReader configures CSV imports.
	CSVReader CSVReaderOptions
	// CSVWriter configures CSV exports.
	CSVWriter CSVWriterOptions
	// XLSXReader configures XLSX imports.
	XLSXReader XLSXReaderOptions
	// XLSXWriter configures XLSX exports.
	XLSXWriter XLSXWriterOptions
}
