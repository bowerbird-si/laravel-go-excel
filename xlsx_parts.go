package excel

import (
	"archive/zip"
	"fmt"
	"io"
	"maps"
	"os"
	"slices"
	"strconv"
	"strings"
	"time"
)

func (w *XLSXWriter) writeContentTypes(x *xmlOutput) error {
	x.raw(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`)
	override := func(part, kind string) {
		x.printf(`<Override PartName="/%s" ContentType="application/vnd.%s+xml"/>`, part, kind)
	}
	override("xl/workbook.xml", "openxmlformats-officedocument.spreadsheetml.sheet.main")
	override("xl/styles.xml", "openxmlformats-officedocument.spreadsheetml.styles")
	override("docProps/core.xml", "openxmlformats-package.core-properties")
	override("docProps/app.xml", "openxmlformats-officedocument.extended-properties")
	if len(w.opt.Properties.Custom) > 0 {
		override("docProps/custom.xml", "openxmlformats-officedocument.custom-properties")
	}
	if !w.opt.ShouldUseInlineStrings {
		override("xl/sharedStrings.xml", "openxmlformats-officedocument.spreadsheetml.sharedStrings")
	}
	for _, s := range w.sheets {
		if len(s.comments) > 0 {
			x.raw(`<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>`)
			break
		}
	}
	for i, s := range w.sheets {
		override(fmt.Sprintf("xl/worksheets/sheet%d.xml", i+1), "openxmlformats-officedocument.spreadsheetml.worksheet")
		if len(s.comments) > 0 {
			override(fmt.Sprintf("xl/comments%d.xml", i+1), "openxmlformats-officedocument.spreadsheetml.comments")
		}
	}
	x.raw("</Types>")
	return nil
}

func (x *xmlOutput) relationship(id, kind, target string, external bool) {
	x.printf(`<Relationship Id="%s"`, id)
	x.attribute("Type", kind)
	x.attribute("Target", target)
	if external {
		x.attribute("TargetMode", "External")
	}
	x.raw("/>")
}

func (w *XLSXWriter) writeRootRelationships(x *xmlOutput) error {
	x.printf(`<Relationships xmlns="%s">`, packageRelNS)
	x.relationship("rId1", officeRelNS+"/officeDocument", "xl/workbook.xml", false)
	x.relationship("rId2", packageRelNS+"/metadata/core-properties", "docProps/core.xml", false)
	x.relationship("rId3", officeRelNS+"/extended-properties", "docProps/app.xml", false)
	if len(w.opt.Properties.Custom) > 0 {
		x.relationship("rId4", officeRelNS+"/custom-properties", "docProps/custom.xml", false)
	}
	x.raw("</Relationships>")
	return nil
}

func (w *XLSXWriter) writeWorkbookRelationships(x *xmlOutput) error {
	x.printf(`<Relationships xmlns="%s">`, packageRelNS)
	for i := range w.sheets {
		x.relationship(fmt.Sprintf("rId%d", i+1), officeRelNS+"/worksheet", fmt.Sprintf("worksheets/sheet%d.xml", i+1), false)
	}
	x.relationship("styles", officeRelNS+"/styles", "styles.xml", false)
	if !w.opt.ShouldUseInlineStrings {
		x.relationship("strings", officeRelNS+"/sharedStrings", "sharedStrings.xml", false)
	}
	x.raw("</Relationships>")
	return nil
}

func (w *XLSXWriter) writeWorkbook(x *xmlOutput, active int) error {
	x.printf(`<workbook xmlns="%s" xmlns:r="%s"><workbookPr`, sheetNS, officeRelNS)
	x.boolAttribute("date1904", w.opt.Date1904)
	x.raw("/>")
	if p := w.opt.WorkbookProtection; p != nil {
		x.raw("<workbookProtection")
		x.boolAttribute("lockStructure", p.LockStructure)
		x.boolAttribute("lockWindows", p.LockWindows)
		x.boolAttribute("lockRevision", p.LockRevision)
		if p.WorkbookPassword != "" {
			x.attribute("workbookPassword", p.WorkbookPassword)
		}
		if p.RevisionsPassword != "" {
			x.attribute("revisionsPassword", p.RevisionsPassword)
		}
		x.raw("/>")
	}
	x.printf(`<bookViews><workbookView activeTab="%d"/></bookViews><sheets>`, active)
	for i, s := range w.sheets {
		x.printf(`<sheet name="%s" sheetId="%d" r:id="rId%d"`, escapeOOXMLText(s.name), i+1, i+1)
		switch {
		case s.options.VeryHidden:
			x.attribute("state", "veryHidden")
		case s.options.Hidden:
			x.attribute("state", "hidden")
		}
		x.raw("/>")
	}
	x.raw("</sheets></workbook>")
	return nil
}

func (p Properties) writeCore(x *xmlOutput) error {
	x.raw(`<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">`)
	for _, field := range []struct{ name, value string }{{"dc:title", p.Title}, {"dc:subject", p.Subject}, {"dc:creator", p.Creator}, {"cp:keywords", p.Keywords}, {"dc:description", p.Description}, {"cp:lastModifiedBy", p.LastModifiedBy}, {"cp:category", p.Category}} {
		if field.value != "" {
			x.textElement(field.name, field.value)
		}
	}
	for _, field := range []struct {
		name  string
		value time.Time
	}{{"created", p.Created}, {"modified", p.Modified}} {
		if !field.value.IsZero() {
			x.printf(`<dcterms:%s xsi:type="dcterms:W3CDTF">%s</dcterms:%s>`, field.name, field.value.UTC().Format(time.RFC3339), field.name)
		}
	}
	x.raw("</cp:coreProperties>")
	return nil
}

func (p Properties) writeApp(x *xmlOutput) error {
	x.raw(`<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">`)
	if p.Application != "" {
		x.textElement("Application", p.Application)
	}
	if p.Company != "" {
		x.textElement("Company", p.Company)
	}
	if p.Manager != "" {
		x.textElement("Manager", p.Manager)
	}
	x.raw("</Properties>")
	return nil
}

func (p Properties) writeCustom(x *xmlOutput) error {
	x.raw(`<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`)
	for i, name := range slices.Sorted(maps.Keys(p.Custom)) {
		x.printf(`<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="%d" name="%s">`, i+2, escapeXML(name))
		value := p.Custom[name]
		tag, text := "vt:lpwstr", textValue(value)
		switch v := value.(type) {
		case bool:
			tag = "vt:bool"
		case int, int8, int16, int32, int64:
			tag = "vt:i8"
		case uint, uint8, uint16, uint32, uint64:
			tag = "vt:ui8"
		case float32, float64:
			tag = "vt:r8"
		case time.Time:
			tag, text = "vt:filetime", v.UTC().Format(time.RFC3339)
		}
		x.textElement(tag, text)
		x.raw("</property>")
	}
	x.raw("</Properties>")
	return nil
}

func (s *XLSXWriteSheet) writeParts(z *zip.Writer, index int, active bool) error {
	if err := writeZipXML(z, fmt.Sprintf("xl/worksheets/sheet%d.xml", index), func(x *xmlOutput) error { return s.writeSheet(x, active, s.writeRows) }); err != nil {
		return err
	}
	hasExternal := false
	for _, link := range s.links {
		if link.link.URL != "" {
			hasExternal = true
			break
		}
	}
	if hasExternal || len(s.comments) > 0 {
		if err := writeZipXML(z, fmt.Sprintf("xl/worksheets/_rels/sheet%d.xml.rels", index), func(x *xmlOutput) error {
			x.printf(`<Relationships xmlns="%s">`, packageRelNS)
			for i, link := range s.links {
				if link.link.URL != "" {
					x.relationship(fmt.Sprintf("link%d", i+1), officeRelNS+"/hyperlink", link.link.URL, true)
				}
			}
			if len(s.comments) > 0 {
				x.relationship("comments", officeRelNS+"/comments", fmt.Sprintf("../comments%d.xml", index), false)
				x.relationship("drawing", officeRelNS+"/vmlDrawing", fmt.Sprintf("../drawings/vmlDrawing%d.vml", index), false)
			}
			x.raw("</Relationships>")
			return nil
		}); err != nil {
			return err
		}
	}
	if len(s.comments) > 0 {
		if err := writeZipXML(z, fmt.Sprintf("xl/comments%d.xml", index), s.writeComments); err != nil {
			return err
		}
		return writeZipXML(z, fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", index), s.writeVML)
	}
	return nil
}

func (s *XLSXWriteSheet) writeSheet(x *xmlOutput, active bool, rows func(*xmlOutput) error) error {
	o := s.options
	x.printf(`<worksheet xmlns="%s" xmlns:r="%s">`, sheetNS, officeRelNS)
	if o.SummaryRowsBelowDetail != nil || o.SummaryColumnsRightOfDetail != nil || (o.PageSetup != nil && (o.PageSetup.FitToWidth != nil || o.PageSetup.FitToHeight != nil)) {
		x.raw("<sheetPr><outlinePr")
		x.optionalBool("summaryBelow", o.SummaryRowsBelowDetail)
		x.optionalBool("summaryRight", o.SummaryColumnsRightOfDetail)
		x.raw("/>")
		if o.PageSetup != nil && (o.PageSetup.FitToWidth != nil || o.PageSetup.FitToHeight != nil) {
			x.raw(`<pageSetUpPr fitToPage="1"/>`)
		}
		x.raw("</sheetPr>")
	}
	if err := writeSheetView(x, o.View, active); err != nil {
		return err
	}
	x.raw(`<sheetFormatPr defaultRowHeight="15"/>`)
	if err := writeColumns(x, o); err != nil {
		return err
	}
	x.raw("<sheetData>")
	if err := rows(x); err != nil {
		return err
	}
	x.raw("</sheetData>")
	if err := writeSheetProtection(x, o.Protection); err != nil {
		return err
	}
	if o.AutoFilter != nil {
		if err := validateRange(o.AutoFilter.Range); err != nil {
			return err
		}
		x.printf(`<autoFilter ref="%s"/>`, escapeXML(o.AutoFilter.Range))
	}
	if len(o.MergeCells) > 0 {
		x.printf(`<mergeCells count="%d">`, len(o.MergeCells))
		for _, merge := range o.MergeCells {
			if err := validateRange(merge.Range); err != nil {
				return err
			}
			x.printf(`<mergeCell ref="%s"/>`, escapeXML(merge.Range))
		}
		x.raw("</mergeCells>")
	}
	if len(s.links) > 0 {
		x.raw("<hyperlinks>")
		for i, item := range s.links {
			h := item.link
			if h.URL == "" && h.Location == "" {
				continue
			}
			x.printf(`<hyperlink ref="%s"`, item.ref)
			if h.URL != "" {
				x.printf(` r:id="link%d"`, i+1)
			}
			if h.Location != "" {
				x.attribute("location", h.Location)
			}
			if h.Tooltip != "" {
				x.attribute("tooltip", h.Tooltip)
			}
			x.raw("/>")
		}
		x.raw("</hyperlinks>")
	}
	if err := writePageOptions(x, o); err != nil {
		return err
	}
	if len(s.comments) > 0 {
		x.raw(`<legacyDrawing r:id="drawing"/>`)
	}
	x.raw("</worksheet>")
	return nil
}

func (s *XLSXWriteSheet) writeRows(x *xmlOutput) (err error) {
	f, err := os.Open(s.path)
	if err != nil {
		return err
	}
	closed := false
	defer func() {
		if !closed {
			_ = f.Close()
		}
	}()
	if x.err == nil {
		_, x.err = io.Copy(x.w, f)
	}
	closed = true
	if err = f.Close(); err != nil {
		return err
	}
	return nil
}

func validateRange(value string) error {
	a, b, found := strings.Cut(value, ":")
	ac, ar, err := ParseCellRef(a)
	if err != nil || !found {
		return err
	}
	bc, br, err := ParseCellRef(b)
	if err != nil || bc < ac || br < ar {
		return ErrInvalidColumnRef
	}
	return nil
}

func (x *xmlOutput) optionalBool(name string, value *bool) {
	if value != nil {
		x.attribute(name, strconv.FormatBool(*value))
	}
}

func writeSheetView(x *xmlOutput, view *SheetView, active bool) error {
	if view == nil {
		view = &SheetView{}
	}
	x.raw(`<sheetViews><sheetView workbookViewId="0"`)
	if view.RightToLeft {
		x.attribute("rightToLeft", "true")
	}
	x.boolAttribute("tabSelected", view.TabSelected || active)
	x.optionalBool("showGridLines", view.ShowGridLines)
	x.optionalBool("showRowColHeaders", view.ShowRowColHeaders)
	x.optionalBool("showZeros", view.ShowZeros)
	if view.ZoomScale != 0 {
		if view.ZoomScale < 10 || view.ZoomScale > 400 {
			return ErrInvalidOption
		}
		x.printf(` zoomScale="%d"`, view.ZoomScale)
	}
	if view.View != "" {
		x.attribute("view", view.View)
	}
	if view.TopLeftCell != "" {
		if _, _, err := ParseCellRef(view.TopLeftCell); err != nil {
			return err
		}
		x.attribute("topLeftCell", view.TopLeftCell)
	}
	if view.FreezeRows == 0 && view.FreezeColumns == 0 {
		x.raw("/></sheetViews>")
		return nil
	}
	topLeft, err := FormatCellRef(view.FreezeColumns+1, view.FreezeRows+1)
	if err != nil {
		return err
	}
	pane := "bottomRight"
	switch {
	case view.FreezeRows == 0:
		pane = "topRight"
	case view.FreezeColumns == 0:
		pane = "bottomLeft"
	}
	x.raw("><pane")
	if view.FreezeColumns > 0 {
		x.printf(` xSplit="%d"`, view.FreezeColumns)
	}
	if view.FreezeRows > 0 {
		x.printf(` ySplit="%d"`, view.FreezeRows)
	}
	x.printf(` topLeftCell="%s" activePane="%s" state="frozen"/><selection pane="%s" activeCell="%s" sqref="%s"/></sheetView></sheetViews>`, topLeft, pane, pane, topLeft, topLeft)
	return nil
}

type columnAttributes struct {
	width                       float64
	hasWidth, hidden, collapsed bool
	outline                     int
}

func editColumns(columns []columnAttributes, lo, hi int, edit func(*columnAttributes)) error {
	if hi == 0 {
		hi = lo
	}
	if lo < 1 || hi < lo || hi > len(columns) {
		return ErrInvalidColumnRef
	}
	for i := lo - 1; i < hi; i++ {
		edit(&columns[i])
	}
	return nil
}

func writeColumns(x *xmlOutput, o SheetOptions) error {
	if len(o.ColumnWidths)+len(o.ColumnHidden)+len(o.ColumnCollapsed)+len(o.ColumnOutlineLevel) == 0 {
		return nil
	}
	columns := make([]columnAttributes, maxExcelColumns)
	for _, c := range o.ColumnWidths {
		if !validNonnegative(c.Width) || c.Width > 255 {
			return ErrInvalidOption
		}
		if err := editColumns(columns, c.Min, c.Max, func(col *columnAttributes) { col.width = c.Width; col.hasWidth = true }); err != nil {
			return err
		}
	}
	for _, c := range o.ColumnHidden {
		if err := editColumns(columns, c.Min, c.Max, func(col *columnAttributes) { col.hidden = c.Hidden }); err != nil {
			return err
		}
	}
	for _, c := range o.ColumnCollapsed {
		if err := editColumns(columns, c.Min, c.Max, func(col *columnAttributes) { col.collapsed = c.Collapsed }); err != nil {
			return err
		}
	}
	for _, c := range o.ColumnOutlineLevel {
		if c.Level < 0 || c.Level > 7 {
			return ErrInvalidOption
		}
		if err := editColumns(columns, c.Min, c.Max, func(col *columnAttributes) { col.outline = c.Level }); err != nil {
			return err
		}
	}
	open := false
	for i := 0; i < len(columns); {
		c := columns[i]
		if c == (columnAttributes{}) {
			i++
			continue
		}
		end := i + 1
		for end < len(columns) && columns[end] == c {
			end++
		}
		if !open {
			x.raw("<cols>")
			open = true
		}
		x.printf(`<col min="%d" max="%d"`, i+1, end)
		if c.hasWidth {
			x.printf(` width="%g" customWidth="1"`, c.width)
		} else {
			x.raw(` width="8.43"`)
		}
		x.boolAttribute("hidden", c.hidden)
		x.boolAttribute("collapsed", c.collapsed)
		if c.outline > 0 {
			x.printf(` outlineLevel="%d"`, c.outline)
		}
		x.raw("/>")
		i = end
	}
	if open {
		x.raw("</cols>")
	}
	return nil
}

func writeSheetProtection(x *xmlOutput, p *SheetProtection) error {
	if p == nil {
		return nil
	}
	x.raw("<sheetProtection")
	x.boolAttribute("sheet", p.Sheet)
	x.boolAttribute("objects", p.Objects)
	x.boolAttribute("scenarios", p.Scenarios)
	if p.Password != "" {
		x.attribute("password", p.Password)
	}
	for _, key := range slices.Sorted(maps.Keys(p.Attributes)) {
		switch key {
		case "formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows", "insertHyperlinks", "deleteColumns", "deleteRows", "selectLockedCells", "sort", "autoFilter", "pivotTables", "selectUnlockedCells":
			x.attribute(key, strconv.FormatBool(p.Attributes[key]))
		default:
			return fmt.Errorf("%w: sheet protection attribute %q", ErrInvalidOption, key)
		}
	}
	x.raw("/>")
	return nil
}

func writePageOptions(x *xmlOutput, o SheetOptions) error {
	if m := o.PageMargin; m != nil {
		for _, value := range []float64{m.Left, m.Right, m.Top, m.Bottom, m.Header, m.Footer} {
			if !validNonnegative(value) {
				return ErrInvalidOption
			}
		}
		x.printf(`<pageMargins left="%g" right="%g" top="%g" bottom="%g" header="%g" footer="%g"/>`, m.Left, m.Right, m.Top, m.Bottom, m.Header, m.Footer)
	}
	if p := o.PageSetup; p != nil {
		x.raw("<pageSetup")
		if p.Orientation != "" {
			x.attribute("orientation", p.Orientation)
		}
		if p.PageOrder != "" {
			x.attribute("pageOrder", p.PageOrder)
		}
		if p.PaperSize > 0 {
			x.printf(` paperSize="%d"`, p.PaperSize)
		}
		if p.Scale > 0 {
			x.printf(` scale="%d"`, p.Scale)
		}
		if p.FitToWidth != nil {
			if *p.FitToWidth < 0 {
				return ErrInvalidOption
			}
			x.printf(` fitToWidth="%d"`, *p.FitToWidth)
		}
		if p.FitToHeight != nil {
			if *p.FitToHeight < 0 {
				return ErrInvalidOption
			}
			x.printf(` fitToHeight="%d"`, *p.FitToHeight)
		}
		if p.FirstPageNumber > 0 {
			x.printf(` firstPageNumber="%d" useFirstPageNumber="1"`, p.FirstPageNumber)
		}
		x.raw("/>")
	}
	if h := o.HeaderFooter; h != nil {
		x.raw("<headerFooter")
		x.boolAttribute("differentOddEven", h.EvenHeader != "" || h.EvenFooter != "")
		x.boolAttribute("differentFirst", h.FirstHeader != "" || h.FirstFooter != "")
		x.raw(">")
		for _, field := range []struct{ name, value string }{{"oddHeader", h.OddHeader}, {"oddFooter", h.OddFooter}, {"evenHeader", h.EvenHeader}, {"evenFooter", h.EvenFooter}, {"firstHeader", h.FirstHeader}, {"firstFooter", h.FirstFooter}} {
			if field.value != "" {
				x.textElement(field.name, field.value)
			}
		}
		x.raw("</headerFooter>")
	}
	return nil
}

func (s *XLSXWriteSheet) writeComments(x *xmlOutput) error {
	x.printf(`<comments xmlns="%s"><authors>`, sheetNS)
	authors := make(map[string]int)
	for _, item := range s.comments {
		name := item.comment.Author
		if _, ok := authors[name]; !ok {
			authors[name] = len(authors)
			x.textElement("author", name)
		}
	}
	x.raw("</authors><commentList>")
	for _, item := range s.comments {
		c := item.comment
		x.printf(`<comment ref="%s" authorId="%d"><text>`, item.ref, authors[c.Author])
		if len(c.Runs) == 0 {
			x.printf(`<t xml:space="preserve">%s</t>`, escapeOOXMLText(c.Text))
		}
		for _, run := range c.Runs {
			x.raw("<r>")
			if run.Style != nil {
				writeFont(x, *run.Style, true)
			}
			x.printf(`<t xml:space="preserve">%s</t></r>`, escapeOOXMLText(run.Text))
		}
		x.raw("</text></comment>")
	}
	x.raw("</commentList></comments>")
	return nil
}

func (s *XLSXWriteSheet) writeVML(x *xmlOutput) error {
	x.raw(`<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`)
	for i, c := range s.comments {
		x.printf(`<v:shape id="_x0000_s%d" type="#_x0000_t202" style="position:absolute;width:108pt;height:59pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill><x:Row>%d</x:Row><x:Column>%d</x:Column></x:ClientData></v:shape>`, 1025+i, c.row, c.col)
	}
	x.raw("</xml>")
	return nil
}
