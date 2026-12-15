package excel

import (
	"bytes"
	"io"
	"mime"
	"net/http"
	"path/filepath"
	"strings"
	"unicode/utf8"
)

// DetectFormat identifies a spreadsheet path as FastExcel does before opening it.
func DetectFormat(path string) (Format, error) {
	if format := extensionFormat(path); format != FormatAuto {
		return format, nil
	}
	f, err := openRegularFile(path, false)
	if err != nil {
		return FormatAuto, err
	}
	defer f.Close()
	info, err := f.Stat()
	if err != nil {
		return FormatAuto, err
	}
	format := DetectFormatReader(f, info.Size(), path, "")
	if format == FormatAuto {
		return format, ErrUnsupportedFormat
	}
	return format, nil
}

func extensionFormat(filename string) Format {
	switch strings.ToLower(filepath.Ext(filename)) {
	case ".xlsx":
		return FormatXLSX
	case ".csv":
		return FormatCSV
	case ".ods":
		return FormatODS
	default:
		return FormatAuto
	}
}

// DetectFormatReader identifies a workbook using extension, MIME type, then file content.
func DetectFormatReader(r io.ReaderAt, size int64, filename, mediaType string) Format {
	return DetectFormatReaderWithLimits(r, size, filename, mediaType, DefaultLimits())
}

// DetectFormatReaderWithLimits identifies a workbook and bounds ZIP content inspection with limits.
// ZIP files that cannot be inspected are classified as XLSX so the reader can report the archive error.
func DetectFormatReaderWithLimits(r io.ReaderAt, size int64, filename, mediaType string, limits Limits) Format {
	if format := extensionFormat(filename); format != FormatAuto {
		return format
	}
	mediaType, _, _ = mime.ParseMediaType(mediaType)
	switch mediaType {
	case "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":
		return FormatXLSX
	case "application/vnd.oasis.opendocument.spreadsheet":
		return FormatODS
	case "text/csv", "application/csv", "text/plain":
		return FormatCSV
	}
	if r == nil || size < 0 {
		return FormatAuto
	}
	var buf [512]byte
	n, _ := r.ReadAt(buf[:min(size, int64(len(buf)))], 0)
	data := buf[:n]
	if bytes.HasPrefix(data, oleSignature) {
		return FormatXLSX
	}
	if len(data) >= 4 && (bytes.Equal(data[:4], []byte("PK\x03\x04")) || bytes.Equal(data[:4], []byte("PK\x05\x06"))) {
		if limits.Validate() != nil {
			return FormatXLSX
		}
		if z, err := openGuardedZip(r, size, limits.withDefaults()); err == nil &&
			z.files["mimetype"] != nil && z.files["mimetype"].UncompressedSize64 <= 128 {
			if part, err := z.open("mimetype"); err == nil {
				mimeBytes, readErr := io.ReadAll(io.LimitReader(part, 129))
				part.Close()
				if readErr == nil && len(mimeBytes) <= 128 && strings.TrimSpace(string(mimeBytes)) == "application/vnd.oasis.opendocument.spreadsheet" {
					return FormatODS
				}
			}
		}
		return FormatXLSX
	}
	if bytes.HasPrefix(data, []byte{0xff, 0xfe}) || bytes.HasPrefix(data, []byte{0xfe, 0xff}) ||
		(strings.HasPrefix(http.DetectContentType(data), "text/plain") && looksLikeText(data)) {
		return FormatCSV
	}
	return FormatAuto
}

func looksLikeText(data []byte) bool {
	for len(data) > 0 {
		if len(data) < utf8.UTFMax && !utf8.FullRune(data) {
			return true
		}
		r, n := utf8.DecodeRune(data)
		if r == utf8.RuneError && n == 1 {
			return false
		}
		data = data[n:]
	}
	return true
}
