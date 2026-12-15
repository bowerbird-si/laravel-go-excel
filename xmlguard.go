package excel

import (
	"bufio"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"regexp"
	"strconv"
	"strings"
	"unicode/utf16"
)

type xmlBudget struct {
	r    *bufio.Reader
	left int64
}

func (r *xmlBudget) ReadByte() (byte, error) {
	if r.left <= 0 {
		return 0, fmt.Errorf("%w: XML token too large", ErrUnsafeXML)
	}
	r.left--
	return r.r.ReadByte()
}

func (r *xmlBudget) Read(p []byte) (int, error) {
	if len(p) == 0 {
		return 0, nil
	}
	b, err := r.ReadByte()
	if err != nil {
		return 0, err
	}
	p[0] = b
	return 1, nil
}

type xmlGuard struct {
	decoder *xml.Decoder
	budget  *xmlBudget
	limits  Limits
	depth   int
}

func newXMLGuard(r io.Reader, limits Limits) *xmlGuard {
	budget := &xmlBudget{r: bufio.NewReader(r)}
	dec := xml.NewDecoder(budget)
	dec.Strict = true
	return &xmlGuard{decoder: dec, budget: budget, limits: limits}
}

func (g *xmlGuard) token() (xml.Token, error) {
	// Entities increase the raw token length relative to decoded text.
	g.budget.left = g.limits.MaxEntryBytes
	if g.budget.left > 4096 && int64(g.limits.MaxCellBytes) <= (g.budget.left-4096)/6 {
		g.budget.left = int64(g.limits.MaxCellBytes)*6 + 4096
	}
	tok, err := g.decoder.Token()
	if err != nil {
		if errors.Is(err, io.EOF) || errors.Is(err, ErrUnsafeXML) || errors.Is(err, ErrZipBomb) || errors.Is(err, ErrInvalidArchive) {
			return nil, err
		}
		return nil, fmt.Errorf("%w: %w", ErrUnsafeXML, err)
	}
	switch t := tok.(type) {
	case xml.Directive:
		return nil, fmt.Errorf("%w: XML directive", ErrUnsafeXML)
	case xml.StartElement:
		g.depth++
		if g.depth > g.limits.MaxXMLDepth {
			return nil, fmt.Errorf("%w: XML depth", ErrUnsafeXML)
		}
		for _, a := range t.Attr {
			if len(a.Value) > g.limits.MaxCellBytes {
				return nil, fmt.Errorf("%w: XML attribute size", ErrUnsafeXML)
			}
		}
	case xml.EndElement:
		g.depth--
	case xml.CharData:
		if len(t) > g.limits.MaxCellBytes {
			return nil, fmt.Errorf("%w: XML text size", ErrUnsafeXML)
		}
	}
	return tok, nil
}

func (g *xmlGuard) walk(root string, visit func(xml.Token, int) error) error {
	seen := false
	for {
		tok, err := g.token()
		if errors.Is(err, io.EOF) {
			if !seen {
				return fmt.Errorf("%w: missing %s", ErrInvalidArchive, root)
			}
			return nil
		}
		if err != nil {
			return err
		}
		depth := g.depth
		switch element := tok.(type) {
		case xml.StartElement:
			if depth == 1 {
				if seen || element.Name.Local != root {
					return fmt.Errorf("%w: expected %s", ErrInvalidArchive, root)
				}
				seen = true
			}
		case xml.EndElement:
			depth++
		case xml.CharData:
			if depth == 0 && strings.TrimSpace(string(element)) != "" {
				return ErrInvalidArchive
			}
		}
		if err := visit(tok, depth); err != nil {
			return err
		}
	}
}

func attr(el xml.StartElement, name string) string {
	for _, a := range el.Attr {
		if a.Name.Local == name {
			return a.Value
		}
	}
	return ""
}

func xmlBool(s string) bool { return s == "1" || s == "true" }

func escapeXML(value string) string {
	var out strings.Builder
	_ = xml.EscapeText(&out, []byte(strings.Map(func(r rune) rune {
		if r == 9 || r == 10 || r == 13 || r >= 0x20 && r <= 0xd7ff || r >= 0xe000 && r <= 0xfffd || r >= 0x10000 && r <= 0x10ffff {
			return r
		}
		return -1
	}, value)))
	return out.String()
}

var ooxmlEscapePattern = regexp.MustCompile(`_x[0-9A-Fa-f]{4}_`)

func escapeOOXMLText(value string) string {
	return escapeXML(ooxmlEscapePattern.ReplaceAllStringFunc(value, func(s string) string { return "_x005F_" + s[1:] }))
}

func ooxmlCode(value string) (rune, bool) {
	if len(value) < 7 || value[0:2] != "_x" || value[6] != '_' {
		return 0, false
	}
	n, err := strconv.ParseUint(value[2:6], 16, 16)
	return rune(n), err == nil
}

func decodeOOXMLText(value string) string {
	if !strings.Contains(value, "_x") {
		return value
	}
	var out strings.Builder
	for i := 0; i < len(value); {
		code, ok := ooxmlCode(value[i:])
		if !ok {
			out.WriteByte(value[i])
			i++
			continue
		}
		i += 7
		if code >= 0xd800 && code <= 0xdbff {
			if low, ok := ooxmlCode(value[i:]); ok && low >= 0xdc00 && low <= 0xdfff {
				code = utf16.DecodeRune(code, low)
				i += 7
			}
		}
		out.WriteRune(code)
	}
	return out.String()
}
