package excel

import (
	"fmt"
	"strconv"
	"strings"
)

const defaultXLSXFontSize = 12

type styleTable struct {
	styles []Style
	ids    map[Style]int
}

func (t *styleTable) register(style Style) (int, error) {
	if style == (Style{}) {
		return 0, nil
	}
	if id, ok := t.ids[style]; ok {
		return id, nil
	}
	rotation := style.TextRotation
	if !validNonnegative(style.FontSize) || !validNumberFormat(style.NumberFormat) || !validNumberFormat(style.DateFormat) ||
		(rotation < 0 || rotation > 180) && rotation != 255 || len(t.styles) >= 65535 {
		return 0, ErrInvalidOption
	}
	if t.ids == nil {
		t.ids = make(map[Style]int)
	}
	t.styles = append(t.styles, style)
	t.ids[style] = len(t.styles)
	return len(t.styles), nil
}

func (t *styleTable) write(x *xmlOutput) error {
	formats := make(map[string]int)
	var ordered []string
	formatIDs := make([]int, len(t.styles))
	for i, s := range t.styles {
		format := s.NumberFormat
		if s.DateFormat != "" {
			format = s.DateFormat
		}
		if format == "" {
			continue
		}
		id, ok := formats[format]
		if !ok {
			id = 164 + len(ordered)
			formats[format] = id
			ordered = append(ordered, format)
		}
		formatIDs[i] = id
	}
	x.printf(`<styleSheet xmlns="%s">`, sheetNS)
	if len(ordered) > 0 {
		x.printf(`<numFmts count="%d">`, len(ordered))
		for i, format := range ordered {
			x.printf(`<numFmt numFmtId="%d" formatCode="%s"/>`, 164+i, escapeOOXMLText(format))
		}
		x.raw("</numFmts>")
	}
	x.printf(`<fonts count="%d">`, len(t.styles)+1)
	writeFont(x, Style{}, false)
	for _, s := range t.styles {
		writeFont(x, s, false)
	}
	x.printf(`</fonts><fills count="%d"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>`, len(t.styles)+2)
	for _, s := range t.styles {
		if s.BackgroundColor == "" {
			x.raw(`<fill><patternFill patternType="none"/></fill>`)
			continue
		}
		x.printf(`<fill><patternFill patternType="solid"><fgColor rgb="%s"/><bgColor indexed="64"/></patternFill></fill>`, styleColor(s.BackgroundColor))
	}
	x.printf(`</fills><borders count="%d">`, len(t.styles)+1)
	writeBorder(x, Border{})
	for _, s := range t.styles {
		writeBorder(x, s.Border)
	}
	x.printf(`</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="%d"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`, len(t.styles)+1)
	for i, s := range t.styles {
		x.printf(`<xf numFmtId="%d" fontId="%d" fillId="%d" borderId="%d" xfId="0" applyFont="1" applyFill="1" applyBorder="1"`, formatIDs[i], i+1, i+2, i+1)
		x.boolAttribute("applyNumberFormat", formatIDs[i] > 0)
		alignment := s.HorizontalAlignment != "" || s.VerticalAlignment != "" || s.WrapText || s.ShrinkToFit || s.TextRotation != 0
		if !alignment {
			x.raw("/>")
			continue
		}
		x.raw(` applyAlignment="1"><alignment`)
		if s.HorizontalAlignment != "" {
			x.attribute("horizontal", s.HorizontalAlignment)
		}
		if s.VerticalAlignment != "" {
			x.attribute("vertical", s.VerticalAlignment)
		}
		x.boolAttribute("wrapText", s.WrapText)
		x.boolAttribute("shrinkToFit", s.ShrinkToFit)
		if s.TextRotation != 0 {
			x.printf(` textRotation="%d"`, s.TextRotation)
		}
		x.raw("/></xf>")
	}
	x.raw(`</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`)
	return nil
}

func styleColor(c Color) string {
	value := strings.TrimPrefix(strings.ToUpper(string(c)), "#")
	if len(value) == 6 {
		value = "FF" + value
	}
	if len(value) != 8 {
		return string(ColorBlack)
	}
	if _, err := strconv.ParseUint(value, 16, 32); err != nil {
		return string(ColorBlack)
	}
	return value
}

func writeFont(x *xmlOutput, s Style, rich bool) {
	tag, name := "font", "name"
	if rich {
		tag, name = "rPr", "rFont"
	}
	x.printf("<%s>", tag)
	if s.FontBold {
		x.raw("<b/>")
	}
	if s.FontItalic {
		x.raw("<i/>")
	}
	if s.FontUnderline {
		x.raw("<u/>")
	}
	if s.FontStrike {
		x.raw("<strike/>")
	}
	if s.FontColor != "" {
		x.printf(`<color rgb="%s"/>`, styleColor(s.FontColor))
	}
	size := s.FontSize
	if size <= 0 {
		size = defaultXLSXFontSize
	}
	font := s.FontName
	if font == "" {
		font = "Calibri"
	}
	x.printf(`<sz val="%g"/><%s val="%s"/></%s>`, size, name, escapeXML(font), tag)
}

func writeBorder(x *xmlOutput, b Border) {
	x.raw("<border>")
	for _, side := range []struct {
		name string
		part BorderPart
	}{{"left", b.Left}, {"right", b.Right}, {"top", b.Top}, {"bottom", b.Bottom}} {
		x.printf("<%s", side.name)
		if side.part.Style == "" {
			x.raw("/>")
			continue
		}
		x.attribute("style", side.part.Style)
		x.raw(">")
		if side.part.Color != "" {
			x.printf(`<color rgb="%s"/>`, styleColor(side.part.Color))
		}
		x.raw(fmt.Sprintf("</%s>", side.name))
	}
	x.raw("<diagonal/></border>")
}
