package excel

import (
	"bufio"
	"errors"
	"fmt"
	"io"
	"iter"
	"strings"
	"unicode/utf8"

	"golang.org/x/text/encoding"
	"golang.org/x/text/encoding/charmap"
	"golang.org/x/text/encoding/japanese"
	"golang.org/x/text/encoding/korean"
	"golang.org/x/text/encoding/simplifiedchinese"
	"golang.org/x/text/encoding/traditionalchinese"
	textunicode "golang.org/x/text/encoding/unicode"
)

// CSVReader streams CSV rows like OpenSpout's CSV Reader.
type CSVReader struct {
	r                     *bufio.Reader
	closer                io.Closer
	opt                   CSVReaderOptions
	index, cells          int
	closed, reading, done bool
}

// NewCSVReader opens an OpenSpout-style CSV stream. The caller owns r.
func NewCSVReader(r io.Reader, options ...CSVReaderOptions) (*CSVReader, error) {
	o := DefaultCSVReaderOptions()
	if len(options) > 0 {
		o = options[0]
	}
	if r == nil || len(options) > 1 {
		return nil, ErrInvalidOption
	}
	if err := o.Limits.Validate(); err != nil {
		return nil, err
	}
	o.Limits = o.Limits.withDefaults()
	var err error
	o.FieldDelimiter, o.FieldEnclosure, err = csvRunes(o.FieldDelimiter, o.FieldEnclosure)
	if err != nil {
		return nil, err
	}
	name := strings.NewReplacer("-", "", "_", "", " ", "").Replace(strings.ToUpper(o.Encoding))
	decoder, ok := csvEncoding(name)
	if !ok {
		return nil, fmt.Errorf("%w: CSV encoding %s", ErrInvalidOption, o.Encoding)
	}
	if decoder != nil {
		r = decoder.NewDecoder().Reader(r)
	}
	buf := bufio.NewReader(r)
	// Strip the BOM after decoding, regardless of the character encoding.
	if bom, _ := buf.Peek(3); string(bom) == "\xef\xbb\xbf" {
		_, _ = buf.Discard(3)
	}
	return &CSVReader{r: buf, opt: o}, nil
}

func csvEncoding(name string) (encoding.Encoding, bool) {
	switch name {
	case "", "UTF8":
		return nil, true
	case "UTF16LE":
		return textunicode.UTF16(textunicode.LittleEndian, textunicode.IgnoreBOM), true
	case "UTF16BE":
		return textunicode.UTF16(textunicode.BigEndian, textunicode.IgnoreBOM), true
	case "ISO88591", "LATIN1":
		return charmap.ISO8859_1, true
	case "ISO885915":
		return charmap.ISO8859_15, true
	case "WINDOWS1252", "CP1252":
		return charmap.Windows1252, true
	case "GBK":
		return simplifiedchinese.GBK, true
	case "GB18030":
		return simplifiedchinese.GB18030, true
	case "SHIFTJIS", "SJIS":
		return japanese.ShiftJIS, true
	case "EUCJP":
		return japanese.EUCJP, true
	case "EUCKR":
		return korean.EUCKR, true
	case "BIG5":
		return traditionalchinese.Big5, true
	default:
		return nil, false
	}
}

func csvRunes(delimiter, enclosure rune) (rune, rune, error) {
	if delimiter == 0 {
		delimiter = ','
	}
	if enclosure == 0 {
		enclosure = '"'
	}
	if delimiter == enclosure || !validCSVSeparator(delimiter) || !validCSVSeparator(enclosure) {
		return 0, 0, ErrInvalidOption
	}
	return delimiter, enclosure, nil
}

func validCSVSeparator(r rune) bool {
	return utf8.ValidRune(r) && r != utf8.RuneError && r != '\n' && r != '\r'
}

// OpenCSVFile opens a regular file for OpenSpout-style CSV streaming.
func OpenCSVFile(path string, options ...CSVReaderOptions) (*CSVReader, error) {
	return openCSVFile(path, false, options)
}

// OpenCSVFileNoFollow opens a CSV upload and rejects a symlink at path.
func OpenCSVFileNoFollow(path string, options ...CSVReaderOptions) (*CSVReader, error) {
	return openCSVFile(path, true, options)
}

func openCSVFile(path string, noFollow bool, options []CSVReaderOptions) (*CSVReader, error) {
	f, err := openRegularFile(path, noFollow)
	if err != nil {
		return nil, err
	}
	reader, err := NewCSVReader(f, options...)
	if err != nil {
		f.Close()
		return nil, err
	}
	reader.closer = f
	return reader, nil
}

// Rows yields one-based CSV rows, like OpenSpout Reader::getSheetIterator and getRowIterator.
// After an early stop, a subsequent call resumes at the next record.
func (r *CSVReader) Rows() iter.Seq2[IndexedRow, error] {
	return func(yield func(IndexedRow, error) bool) {
		if r == nil || r.r == nil || r.closed || r.reading {
			yield(IndexedRow{}, ErrReaderNotOpened)
			return
		}
		r.reading = true
		defer func() { r.reading = false }()
		for !r.done && !r.closed {
			row, blank, err := r.record()
			if err != nil {
				r.done = true
				if !errors.Is(err, io.EOF) {
					yield(IndexedRow{}, fmt.Errorf("CSV row %d: %w", r.index+1, err))
				}
				return
			}
			r.index++
			if r.index > r.opt.Limits.MaxRows {
				r.done = true
				yield(IndexedRow{}, ErrLimitExceeded)
				return
			}
			if (!blank || r.opt.ShouldPreserveEmptyRows) && !yield(IndexedRow{Index: r.index, Row: row}, nil) {
				return
			}
		}
	}
}

// Close closes a CSV file opened by OpenCSVFile, like OpenSpout Reader::close.
func (r *CSVReader) Close() error {
	if r == nil || r.closed {
		return nil
	}
	r.closed = true
	if r.closer != nil {
		return r.closer.Close()
	}
	return nil
}

type csvState uint8

const (
	csvFieldStart csvState = iota
	csvUnquoted
	csvQuoted
	csvAfterQuote
)

func (r *CSVReader) record() (Row, bool, error) {
	var row Row
	var field strings.Builder
	var state csvState
	var size int
	appendCell := func() error {
		if len(row.Cells) >= r.opt.Limits.MaxColumns || r.cells >= r.opt.Limits.MaxCells {
			return ErrLimitExceeded
		}
		r.cells++
		row.Cells = append(row.Cells, StringCell(field.String()))
		field.Reset()
		return nil
	}
	for {
		c, width, err := r.r.ReadRune()
		if err != nil {
			if !errors.Is(err, io.EOF) || size == 0 {
				return Row{}, false, err
			}
			if state == csvQuoted {
				return Row{}, false, errors.New("unterminated quoted field")
			}
			return rowWithLastCell(&row, appendCell)
		}
		if c == utf8.RuneError && width == 1 {
			return Row{}, false, errors.New("invalid UTF-8")
		}
		if state != csvQuoted && (c == '\n' || c == '\r') {
			if c == '\r' {
				if next, _ := r.r.Peek(1); len(next) != 1 || next[0] != '\n' {
					return Row{}, false, errors.New("bare carriage return outside a quoted field")
				}
				_, _ = r.r.Discard(1)
			}
			if size == 0 {
				if r.opt.ShouldPreserveEmptyRows {
					if err := appendCell(); err != nil {
						return Row{}, false, err
					}
					row.Cells[0] = EmptyCell()
					return row, true, nil
				}
				return Row{}, true, nil
			}
			return rowWithLastCell(&row, appendCell)
		}
		if width > r.opt.Limits.MaxCSVRecordBytes-size {
			return Row{}, false, ErrLimitExceeded
		}
		size += width
		if state == csvQuoted {
			if c == r.opt.FieldEnclosure {
				state = csvAfterQuote
			} else {
				field.WriteRune(c)
			}
			continue
		}
		if c == r.opt.FieldDelimiter {
			if err := appendCell(); err != nil {
				return Row{}, false, err
			}
			state = csvFieldStart
			continue
		}
		if c == r.opt.FieldEnclosure {
			switch state {
			case csvFieldStart:
				state = csvQuoted
			case csvAfterQuote:
				field.WriteRune(c)
				state = csvQuoted
			default:
				return Row{}, false, errors.New("unexpected quote in unquoted field")
			}
			continue
		}
		if state == csvAfterQuote {
			return Row{}, false, errors.New("unexpected data after closing quote")
		}
		state = csvUnquoted
		field.WriteRune(c)
	}
}

func rowWithLastCell(row *Row, appendCell func() error) (Row, bool, error) {
	err := appendCell()
	return *row, false, err
}
