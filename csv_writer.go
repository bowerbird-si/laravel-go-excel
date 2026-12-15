package excel

import (
	"bufio"
	"errors"
	"fmt"
	"io"
	"os"
	"strings"
	"time"
	"unicode"
)

// CSVWriter writes delimited rows like OpenSpout's CSV Writer.
type CSVWriter struct {
	w      *bufio.Writer
	closer io.Closer
	opt    CSVWriterOptions
	err    error
	closed bool
}

// NewCSVWriter opens an OpenSpout-style CSV writer. The caller owns w.
func NewCSVWriter(w io.Writer, options ...CSVWriterOptions) (*CSVWriter, error) {
	if w == nil || len(options) > 1 {
		return nil, ErrInvalidOption
	}
	o, err := csvWriterOptions(options)
	if err != nil {
		return nil, err
	}
	result := &CSVWriter{w: bufio.NewWriter(w), opt: o}
	if o.ShouldAddBOM {
		if _, err = result.w.WriteString("\xef\xbb\xbf"); err != nil {
			return nil, err
		}
	}
	return result, nil
}

func csvWriterOptions(options []CSVWriterOptions) (CSVWriterOptions, error) {
	o := DefaultCSVWriterOptions()
	if len(options) > 0 {
		o = options[0]
	}
	var err error
	o.FieldDelimiter, o.FieldEnclosure, err = csvRunes(o.FieldDelimiter, o.FieldEnclosure)
	if o.EOL == "" {
		o.EOL = "\n"
	}
	if o.EOL != "\n" && o.EOL != "\r\n" {
		err = ErrInvalidOption
	}
	return o, err
}

// CreateCSVFile creates or truncates a file for an OpenSpout-style CSV export.
func CreateCSVFile(path string, options ...CSVWriterOptions) (*CSVWriter, error) {
	if len(options) > 1 {
		return nil, ErrInvalidOption
	}
	if _, err := csvWriterOptions(options); err != nil {
		return nil, err
	}
	f, err := os.OpenFile(path, os.O_WRONLY|os.O_CREATE|os.O_TRUNC, 0600)
	if err != nil {
		return nil, err
	}
	writer, err := NewCSVWriter(f, options...)
	if err != nil {
		f.Close()
		return nil, err
	}
	writer.closer = f
	return writer, nil
}

// WriteRow writes a CSV row, like OpenSpout Writer::addRow.
func (w *CSVWriter) WriteRow(row Row) error {
	if w == nil || w.w == nil || w.closed {
		return ErrWriterNotOpened
	}
	if w.err != nil {
		return w.err
	}
	delimiter, enclosure := string(w.opt.FieldDelimiter), string(w.opt.FieldEnclosure)
	for i, c := range row.Cells {
		if i > 0 {
			w.write(delimiter)
		}
		value := csvTextValue(c.Value)
		if w.opt.EscapeFormulas && shouldEscapeCSVCell(c) && formulaPrefix(value) {
			value = "'" + value
		}
		if (len(row.Cells) == 1 && value == "") || strings.ContainsAny(value, delimiter+enclosure+"\r\n") {
			w.write(enclosure)
			for {
				before, after, found := strings.Cut(value, enclosure)
				w.write(before)
				if !found {
					break
				}
				w.write(enclosure + enclosure)
				value = after
			}
			w.write(enclosure)
		} else {
			w.write(value)
		}
	}
	w.write(w.opt.EOL)
	return w.err
}

func (w *CSVWriter) write(value string) {
	if w.err == nil {
		_, w.err = w.w.WriteString(value)
	}
}

func shouldEscapeCSVCell(c Cell) bool {
	switch c.Value.(type) {
	case nil:
		return c.Kind != CellEmpty
	case int, int8, int16, int32, int64, uint, uint8, uint16, uint32, uint64, float32, float64:
		return c.Kind != CellNumeric
	case bool:
		return c.Kind != CellBoolean
	case time.Time:
		return c.Kind != CellDateTime
	case time.Duration:
		return c.Kind != CellDateInterval
	default:
		return true
	}
}

func csvTextValue(value any) string {
	switch v := value.(type) {
	case bool:
		if v {
			return "1"
		}
		return "0"
	case time.Time:
		return v.Format("2006-01-02T15:04:05-07:00")
	default:
		return textValue(value)
	}
}

func formulaPrefix(value string) bool {
	if value == "" {
		return false
	}
	if strings.ContainsRune("=+-@\t\r", rune(value[0])) {
		return true
	}
	trimmed := strings.TrimLeftFunc(value, func(r rune) bool {
		return unicode.IsSpace(r) || unicode.Is(unicode.Cf, r)
	})
	return trimmed != "" && strings.ContainsRune("=+-@\t\r", rune(trimmed[0]))
}

func textValue(value any) string {
	switch v := value.(type) {
	case nil:
		return ""
	case string:
		return v
	case time.Time:
		return v.Format("2006-01-02 15:04:05")
	case []byte:
		return string(v)
	default:
		return fmt.Sprint(v)
	}
}

// Close flushes CSV output and closes owned files, like OpenSpout Writer::close.
func (w *CSVWriter) Close() error {
	if w == nil || w.w == nil || w.closed {
		return nil
	}
	w.closed = true
	err := w.err
	if err == nil {
		err = w.w.Flush()
	}
	if w.closer != nil {
		err = errors.Join(err, w.closer.Close())
	}
	return err
}
