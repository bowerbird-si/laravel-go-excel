package excel

import (
	"fmt"
	"strings"
	"time"
	"unicode"
	"unicode/utf8"
)

// Properties contains OpenSpout-style workbook metadata.
type Properties struct {
	// Title specifies the document title.
	Title string
	// Subject specifies the document subject.
	Subject string
	// Creator specifies the creator.
	Creator string
	// Description specifies the document description.
	Description string
	// Keywords specifies search keywords.
	Keywords string
	// Category specifies the document category.
	Category string
	// LastModifiedBy specifies the last editor.
	LastModifiedBy string
	// Created specifies the creation time.
	Created time.Time
	// Modified specifies the modification time.
	Modified time.Time
	// Application specifies the producing application.
	Application string
	// Company specifies the company name.
	Company string
	// Manager specifies the manager name.
	Manager string
	// Custom specifies named custom properties.
	Custom map[string]any
}

// SheetView contains OpenSpout worksheet display settings.
type SheetView struct {
	// RightToLeft specifies right-to-left display.
	RightToLeft bool
	// FreezeRows specifies the number of frozen top rows.
	FreezeRows int
	// FreezeColumns specifies the number of frozen left columns.
	FreezeColumns int
	// TopLeftCell specifies the upper-left visible cell.
	TopLeftCell string
	// ZoomScale specifies zoom as a percentage.
	ZoomScale int
	// ShowGridLines specifies gridline visibility.
	ShowGridLines *bool
	// ShowRowColHeaders specifies row and column heading visibility.
	ShowRowColHeaders *bool
	// ShowZeros specifies zero-value visibility.
	ShowZeros *bool
	// TabSelected specifies worksheet tab selection.
	TabSelected bool
	// View specifies the OOXML view mode.
	View string
}

// AutoFilter specifies an OpenSpout-style filter range, such as "A1:C10".
type AutoFilter struct {
	// Range specifies the filtered cell range.
	Range string
}

// MergeCell specifies an OpenSpout-style merged cell range, such as "A1:B2".
type MergeCell struct {
	// Range specifies the merged cell range.
	Range string
}

// PageSetup contains OpenSpout-style print settings.
type PageSetup struct {
	// Orientation specifies the page orientation.
	Orientation string
	// PaperSize specifies the OOXML paper size code.
	PaperSize int
	// Scale specifies print scale as a percentage.
	Scale int
	// FitToWidth specifies the target page count horizontally.
	FitToWidth *int
	// FitToHeight specifies the target page count vertically.
	FitToHeight *int
	// FirstPageNumber specifies the first printed page number.
	FirstPageNumber int
	// PageOrder specifies the OOXML page order.
	PageOrder string
}

// PageMargin contains OpenSpout-style page margins in inches.
type PageMargin struct {
	// Left specifies the left margin.
	Left float64
	// Right specifies the right margin.
	Right float64
	// Top specifies the top margin.
	Top float64
	// Bottom specifies the bottom margin.
	Bottom float64
	// Header specifies the header margin.
	Header float64
	// Footer specifies the footer margin.
	Footer float64
}

// HeaderFooter contains OpenSpout-style printed header and footer text.
type HeaderFooter struct {
	// OddHeader specifies the oddheader text.
	OddHeader string
	// OddFooter specifies the oddfooter text.
	OddFooter string
	// EvenHeader specifies the evenheader text.
	EvenHeader string
	// EvenFooter specifies the evenfooter text.
	EvenFooter string
	// FirstHeader specifies the firstheader text.
	FirstHeader string
	// FirstFooter specifies the firstfooter text.
	FirstFooter string
}

// WorkbookProtection contains OpenSpout-style workbook protection attributes.
type WorkbookProtection struct {
	// LockStructure specifies structure protection.
	LockStructure bool
	// LockWindows specifies window protection.
	LockWindows bool
	// LockRevision specifies revision protection.
	LockRevision bool
	// WorkbookPassword specifies the encoded legacy workbook password hash.
	WorkbookPassword string
	// RevisionsPassword specifies the encoded legacy revisions password hash.
	RevisionsPassword string
}

// SheetProtection contains OpenSpout-style worksheet protection attributes.
type SheetProtection struct {
	// Sheet specifies whether the sheet is protected.
	Sheet bool
	// Objects specifies whether object editing is protected.
	Objects bool
	// Scenarios specifies whether scenario editing is protected.
	Scenarios bool
	// Password specifies the encoded legacy sheet password hash.
	Password string
	// Attributes specifies additional OOXML action protection attributes.
	Attributes map[string]bool
}

// ColumnWidth sets width for an inclusive one-based OpenSpout-style column range.
type ColumnWidth struct {
	// Min specifies the first column.
	Min int
	// Max specifies the last column, defaulting to Min.
	Max int
	// Width specifies the width setting.
	Width float64
}

// ColumnHidden sets hidden for an inclusive one-based OpenSpout-style column range.
type ColumnHidden struct {
	// Min specifies the first column.
	Min int
	// Max specifies the last column, defaulting to Min.
	Max int
	// Hidden specifies the hidden setting.
	Hidden bool
}

// ColumnCollapsed sets collapsed for an inclusive one-based OpenSpout-style column range.
type ColumnCollapsed struct {
	// Min specifies the first column.
	Min int
	// Max specifies the last column, defaulting to Min.
	Max int
	// Collapsed specifies the collapsed setting.
	Collapsed bool
}

// ColumnOutlineLevel sets level for an inclusive one-based OpenSpout-style column range.
type ColumnOutlineLevel struct {
	// Min specifies the first column.
	Min int
	// Max specifies the last column, defaulting to Min.
	Max int
	// Level specifies the level setting.
	Level int
}

// SheetOptions configures an OpenSpout-style worksheet.
type SheetOptions struct {
	// Hidden specifies worksheet tab visibility.
	Hidden bool
	// VeryHidden specifies worksheet tab visibility without an unhide menu entry.
	VeryHidden bool
	// Active specifies whether to activate this worksheet.
	Active bool
	// View specifies worksheet display.
	View *SheetView
	// AutoFilter specifies worksheet filtering.
	AutoFilter *AutoFilter
	// MergeCells specifies merged ranges.
	MergeCells []MergeCell
	// ColumnWidths specifies column widths.
	ColumnWidths []ColumnWidth
	// ColumnHidden specifies hidden columns.
	ColumnHidden []ColumnHidden
	// ColumnCollapsed specifies collapsed columns.
	ColumnCollapsed []ColumnCollapsed
	// ColumnOutlineLevel specifies column grouping.
	ColumnOutlineLevel []ColumnOutlineLevel
	// SummaryRowsBelowDetail specifies row summary placement.
	SummaryRowsBelowDetail *bool
	// SummaryColumnsRightOfDetail specifies column summary placement.
	SummaryColumnsRightOfDetail *bool
	// PageSetup specifies print configuration.
	PageSetup *PageSetup
	// PageMargin specifies print margins.
	PageMargin *PageMargin
	// HeaderFooter specifies printed headers and footers.
	HeaderFooter *HeaderFooter
	// Protection specifies worksheet protection.
	Protection *SheetProtection
}

// IndexedRow is a streamed OpenSpout-style row with its original sheet position.
type IndexedRow struct {
	// Index specifies the one-based physical row number.
	Index int
	// Row specifies the row and its cells.
	Row Row
}

// ValidateSheetName applies Excel's name rules, like OpenSpout Worksheet::setName.
func ValidateSheetName(name string) error {
	if !utf8.ValidString(name) || name == "" || strings.EqualFold(name, "History") || utf8.RuneCountInString(name) > 31 ||
		strings.ContainsAny(name, `\/?:*[]`) || strings.HasPrefix(name, "'") || strings.HasSuffix(name, "'") ||
		strings.IndexFunc(name, unicode.IsControl) >= 0 {
		return fmt.Errorf("%w: %q", ErrInvalidSheetName, name)
	}
	return nil
}
