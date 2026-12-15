package laravelexcel

import (
	"context"
	"path"
	"strings"
	"unicode"

	"github.com/bowerbird-si/laravel-go-excel"
	"go.laravel.com/web"
)

// Download streams data as an XLSX or CSV attachment, like FastExcel::download.
func Download(ctx context.Context, filename string, data any, configure ...func(*excel.FastExcel)) *web.Response {
	return DownloadFrom(configureFastExcel(Data(ctx, data), configure), filename)
}

// DownloadWithCallback maps each row before streaming, like FastExcel::download(filename, callback).
func DownloadWithCallback(ctx context.Context, filename string, data any, fn any, configure ...func(*excel.FastExcel)) *web.Response {
	return DownloadFromWithCallback(configureFastExcel(Data(ctx, data), configure), filename, fn)
}

// DownloadFrom streams a configured FastExcel as an attachment, like FastExcel::download.
func DownloadFrom(fx *excel.FastExcel, filename string) *web.Response {
	return DownloadFromWithCallback(fx, filename, nil)
}

// DownloadFromWithCallback streams a configured FastExcel, applying fn to each
// row as in FastExcel::download(filename, callback).
func DownloadFromWithCallback(fx *excel.FastExcel, filename string, fn any) *web.Response {
	name := sanitizeDownloadFilename(filename)
	var format excel.Format
	var contentType string
	switch strings.ToLower(path.Ext(name)) {
	case ".xlsx":
		format = excel.FormatXLSX
		contentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
	case ".csv":
		format = excel.FormatCSV
		contentType = "text/csv; charset=utf-8"
	default:
		return web.Fail(excel.ErrUnsupportedFormat)
	}
	write, err := fx.PrepareExport(format, fn)
	if err != nil {
		return web.Fail(err)
	}
	return web.Stream(write).
		WithHeader("Content-Disposition", downloadDisposition(name)).
		WithHeader("Content-Type", contentType).
		WithHeader("X-Content-Type-Options", "nosniff")
}

func sanitizeDownloadFilename(filename string) string {
	name := filename[strings.LastIndexAny(filename, "/\\")+1:]
	name = strings.Map(func(r rune) rune {
		if unicode.Is(unicode.Cc, r) || unicode.Is(unicode.Cf, r) || r == '"' {
			return -1
		}
		return r
	}, name)
	name = strings.TrimSpace(name)
	if strings.Trim(name, ".") == "" {
		return "export.xlsx"
	}
	ext := path.Ext(name)
	if (strings.EqualFold(ext, ".xlsx") || strings.EqualFold(ext, ".csv")) &&
		strings.Trim(strings.TrimSuffix(name, ext), ". ") == "" {
		return "export" + strings.ToLower(ext)
	}
	return name
}

func downloadDisposition(name string) string {
	fallback := strings.Map(func(r rune) rune {
		if r > 0x7e || r == '%' {
			return '_'
		}
		return r
	}, name)
	const hex = "0123456789ABCDEF"
	var extended strings.Builder
	for i := range len(name) {
		c := name[i]
		if c >= 'A' && c <= 'Z' || c >= 'a' && c <= 'z' || c >= '0' && c <= '9' ||
			strings.ContainsRune("!#$&+-.^_`|~", rune(c)) {
			extended.WriteByte(c)
		} else {
			extended.WriteByte('%')
			extended.WriteByte(hex[c>>4])
			extended.WriteByte(hex[c&0x0f])
		}
	}
	return `attachment; filename="` + fallback + `"; filename*=UTF-8''` + extended.String()
}
