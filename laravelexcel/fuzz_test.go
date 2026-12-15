package laravelexcel

import (
	"mime"
	"strings"
	"testing"
	"unicode/utf8"
)

// FuzzSanitizeDownloadFilename verifies attachment headers remain ASCII and
// decode to a single safe filename for arbitrary input.
func FuzzSanitizeDownloadFilename(f *testing.F) {
	for _, seed := range []string{
		"bad\r\nX-Injected: 1.xlsx", "../../etc/passwd.csv", "猫.xlsx",
		"C:\\Users\\Public\\book.xlsx", "a\x00\x7f\".csv", "%0D%0A.csv",
		"bob's sheet.xlsx", "", "..", "..csv", "\xff.csv",
	} {
		f.Add(seed)
	}
	f.Fuzz(func(t *testing.T, input string) {
		name := sanitizeDownloadFilename(input)
		header := downloadDisposition(name)
		for _, r := range header {
			if r < 0x20 || r > 0x7e || r == '/' || r == '\\' {
				t.Fatalf("unsafe header %q", header)
			}
		}
		kind, params, err := mime.ParseMediaType(header)
		if err != nil || kind != "attachment" || params["filename"] != name {
			t.Fatalf("header %q = %s, %q, %v; want attachment with %q", header, kind, params, err, name)
		}
		if !utf8.ValidString(name) || name == "" || strings.ContainsAny(name, "/\\\"\r\n\x00") {
			t.Fatalf("unsafe filename %q", name)
		}
	})
}
