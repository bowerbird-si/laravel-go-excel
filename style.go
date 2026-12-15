package excel

import (
	"cmp"
	"fmt"
	"strings"
)

// Color is an RGB or ARGB hexadecimal color like OpenSpout's Color values.
type Color string

const (
	// ColorBlack is opaque black.
	ColorBlack Color = "FF000000"
	// ColorWhite is opaque white.
	ColorWhite Color = "FFFFFFFF"
	// ColorRed is opaque red.
	ColorRed Color = "FFFF0000"
	// ColorGreen is opaque green.
	ColorGreen Color = "FF00FF00"
	// ColorBlue is opaque blue.
	ColorBlue Color = "FF0000FF"
	// ColorYellow is opaque yellow.
	ColorYellow Color = "FFFFFF00"
	// ColorGray is opaque gray.
	ColorGray Color = "FF808080"
	// ColorOrange is opaque orange.
	ColorOrange Color = "FFFFA500"
	// ColorPurple is opaque purple.
	ColorPurple Color = "FF800080"
)

// RGB creates an opaque color, like OpenSpout's Color::rgb.
func RGB(red, green, blue uint8) Color { return Color(fmt.Sprintf("FF%02X%02X%02X", red, green, blue)) }

// BorderPart specifies the OOXML line style and color for one side of an OpenSpout Border.
type BorderPart struct {
	// Style is an OOXML border type, such as "thin", "dashed", or "double".
	Style string
	// Color is the line color.
	Color Color
}

// Border contains the four sides of an OpenSpout Border.
type Border struct {
	// Top is the upper edge.
	Top BorderPart
	// Right is the right edge.
	Right BorderPart
	// Bottom is the lower edge.
	Bottom BorderPart
	// Left is the left edge.
	Left BorderPart
}

// Style describes a cell or row's appearance, like OpenSpout's Style.
// For example, Style{FontBold: true, NumberFormat: "0.00"} formats a total.
type Style struct {
	// FontBold enables bold face.
	FontBold bool
	// FontItalic enables italic face.
	FontItalic bool
	// FontUnderline enables a single underline.
	FontUnderline bool
	// FontStrike enables strikethrough.
	FontStrike bool
	// FontName selects a typeface.
	FontName string
	// FontSize is the size in points.
	FontSize float64
	// FontColor is the text color.
	FontColor Color
	// BackgroundColor is a solid fill.
	BackgroundColor Color
	// HorizontalAlignment is an OOXML horizontal alignment, such as "center".
	HorizontalAlignment string
	// VerticalAlignment is an OOXML vertical alignment, such as "top".
	VerticalAlignment string
	// WrapText enables wrapping.
	WrapText bool
	// ShrinkToFit shrinks text to fit the cell.
	ShrinkToFit bool
	// TextRotation sets the OOXML text rotation from 0 to 180, or 255 for stacked text.
	TextRotation int
	// NumberFormat is an Excel format code.
	NumberFormat string
	// DateFormat is an Excel date format code and takes precedence over NumberFormat.
	DateFormat string
	// Border defines the four cell edges.
	Border Border
}

// inheritStyle overlays a FastExcel cell style on the row style. Zero values
// in the cell style leave the corresponding row settings in effect.
func inheritStyle(cell, row *Style) *Style {
	if cell == nil || row == nil {
		return cell
	}
	s := *cell
	s.FontBold = s.FontBold || row.FontBold
	s.FontItalic = s.FontItalic || row.FontItalic
	s.FontUnderline = s.FontUnderline || row.FontUnderline
	s.FontStrike = s.FontStrike || row.FontStrike
	s.FontName = cmp.Or(s.FontName, row.FontName)
	s.FontSize = cmp.Or(s.FontSize, row.FontSize)
	s.FontColor = cmp.Or(s.FontColor, row.FontColor)
	s.BackgroundColor = cmp.Or(s.BackgroundColor, row.BackgroundColor)
	s.HorizontalAlignment = cmp.Or(s.HorizontalAlignment, row.HorizontalAlignment)
	s.VerticalAlignment = cmp.Or(s.VerticalAlignment, row.VerticalAlignment)
	s.WrapText = s.WrapText || row.WrapText
	s.ShrinkToFit = s.ShrinkToFit || row.ShrinkToFit
	s.TextRotation = cmp.Or(s.TextRotation, row.TextRotation)
	if s.NumberFormat == "" && s.DateFormat == "" {
		s.NumberFormat, s.DateFormat = row.NumberFormat, row.DateFormat
	}
	if s.Border == (Border{}) {
		s.Border = row.Border
	}
	return &s
}

// Hyperlink is an OpenSpout-style cell link, with a URL or internal location.
type Hyperlink struct {
	// URL is the external target.
	URL string
	// Location is the workbook-internal reference.
	Location string
	// Tooltip is the displayed tip.
	Tooltip string
}

// HyperlinkToURL creates an external OpenSpout-style hyperlink, such as HyperlinkToURL("https://example.com").
func HyperlinkToURL(url string) Hyperlink { return Hyperlink{URL: url} }

// HyperlinkToCell creates an internal hyperlink to a cell such as "C4" on sheet.
func HyperlinkToCell(sheet, cell string) Hyperlink {
	if sheet == "" {
		return Hyperlink{Location: cell}
	}
	return Hyperlink{Location: "'" + strings.ReplaceAll(sheet, "'", "''") + "'!" + cell}
}

// HyperlinkToSheet creates an internal hyperlink to A1 of sheet.
func HyperlinkToSheet(sheet string) Hyperlink { return HyperlinkToCell(sheet, "A1") }

// WithTooltip returns a copy of the OpenSpout-style hyperlink with a tooltip.
func (h Hyperlink) WithTooltip(text string) Hyperlink { h.Tooltip = text; return h }

// TextRun is styled text in an OpenSpout-style cell comment.
type TextRun struct {
	// Text is the run's content.
	Text string
	// Style supplies optional font settings.
	Style *Style
}

// Comment is an OpenSpout-style spreadsheet comment.
type Comment struct {
	// Author is the displayed comment author.
	Author string
	// Text is the plain text used when Runs is empty.
	Text string
	// Runs contains ordered rich-text runs.
	Runs []TextRun
}
