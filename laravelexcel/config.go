package laravelexcel

import (
	"errors"
	"fmt"
	"os"
	"strconv"
	"strings"
	"unicode/utf8"

	"github.com/bowerbird-si/laravel-go-excel"
	"go.laravel.com/config"
)

// Config holds application defaults for FastExcel and its OpenSpout-style engines.
type Config struct {
	// Limits bounds resource use when importing untrusted spreadsheets.
	Limits excel.Limits
	// EscapeFormulas sets FastExcel::escapeFormulas for XLSX and CSV exports.
	EscapeFormulas bool
	// EscapeCSVFormulas overrides EscapeFormulas for CSV when non-nil.
	EscapeCSVFormulas *bool
	// CSVDelimiter separates fields, as in FastExcel::configureCsv.
	CSVDelimiter rune
	// CSVEnclosure quotes fields, as in FastExcel::configureCsv.
	CSVEnclosure rune
	// CSVEncoding selects the import encoding, as in FastExcel::configureCsv.
	CSVEncoding string
	// CSVAddBOM enables the UTF-8 BOM on export, as in FastExcel::configureCsv.
	CSVAddBOM bool
	// CSVEOL sets the CSV export record separator to LF or CRLF.
	CSVEOL string
	// UseInlineStrings stores XLSX strings inline instead of in a shared table.
	UseInlineStrings bool
	// TempDir sets the parent directory for XLSX writer scratch files.
	TempDir string
	// MaxScratchBytes bounds the serialized worksheet data stored in scratch files.
	MaxScratchBytes int64
	// PreserveImportedFormulas allows XLSX exports to write formulas from imported cells.
	PreserveImportedFormulas bool
}

// DefaultConfig returns FastExcel defaults with formula escaping enabled.
func DefaultConfig() Config {
	reader := excel.DefaultCSVReaderOptions()
	writer := excel.DefaultCSVWriterOptions()
	return Config{
		Limits:           excel.DefaultLimits(),
		EscapeFormulas:   excel.DefaultEscapeFormulas,
		CSVDelimiter:     reader.FieldDelimiter,
		CSVEnclosure:     reader.FieldEnclosure,
		CSVEncoding:      reader.Encoding,
		CSVAddBOM:        writer.ShouldAddBOM,
		CSVEOL:           writer.EOL,
		UseInlineStrings: excel.DefaultXLSXWriterOptions().ShouldUseInlineStrings,
		MaxScratchBytes:  excel.DefaultXLSXWriterOptions().MaxScratchBytes,
	}
}

// Validate reports invalid settings before the application starts.
func (c Config) Validate() error {
	if err := c.Limits.Validate(); err != nil {
		return err
	}
	if c.CSVDelimiter == 0 || c.CSVEnclosure == 0 {
		return fmt.Errorf("%w: CSV delimiter and enclosure must be non-NUL runes", excel.ErrInvalidOption)
	}
	if _, err := excel.NewCSVReader(strings.NewReader(""), excel.CSVReaderOptions{
		FieldDelimiter: c.CSVDelimiter,
		FieldEnclosure: c.CSVEnclosure,
		Encoding:       c.CSVEncoding,
	}); err != nil {
		return fmt.Errorf("CSV import settings: %w", err)
	}
	if c.CSVEOL != "\n" && c.CSVEOL != "\r\n" {
		return fmt.Errorf("%w: CSV EOL must be LF or CRLF", excel.ErrInvalidOption)
	}
	if c.MaxScratchBytes < 0 {
		return fmt.Errorf("%w: MaxScratchBytes", excel.ErrInvalidOption)
	}
	if c.TempDir != "" {
		info, err := os.Stat(c.TempDir)
		if err != nil {
			return fmt.Errorf("%w: XLSX temporary directory: %w", excel.ErrInvalidOption, err)
		}
		if !info.IsDir() {
			return fmt.Errorf("%w: XLSX temporary path must be a directory", excel.ErrInvalidOption)
		}
	}
	return nil
}

// NewFastExcel creates a fresh FastExcel with c's settings and optional export data,
// like the PHP fastexcel() helper.
func (c Config) NewFastExcel(data ...any) *excel.FastExcel {
	fx := excel.New(data...).WithLimits(c.Limits).
		ConfigureCSV(c.CSVDelimiter, c.CSVEnclosure, c.CSVEncoding, c.CSVAddBOM).
		EscapeFormulas(c.EscapeFormulas).
		ConfigureOptions(func(o *excel.Options) {
			o.CSVWriter.EOL = c.CSVEOL
			o.XLSXWriter.ShouldUseInlineStrings = c.UseInlineStrings
			o.XLSXWriter.TempDir = c.TempDir
			o.XLSXWriter.MaxScratchBytes = c.MaxScratchBytes
			o.XLSXWriter.PreserveImportedFormulas = c.PreserveImportedFormulas
		})
	if c.EscapeCSVFormulas != nil {
		fx.EscapeCSVFormulas(*c.EscapeCSVFormulas)
	}
	return fx
}

func (c Config) clone() Config {
	if c.EscapeCSVFormulas != nil {
		value := *c.EscapeCSVFormulas
		c.EscapeCSVFormulas = &value
	}
	return c
}

func (c *Config) readFrom(env *config.Env) {
	c.EscapeFormulas = env.Bool("EXCEL_ESCAPE_FORMULAS", c.EscapeFormulas)
	if _, ok := env.Lookup("EXCEL_ESCAPE_CSV_FORMULAS"); ok {
		value := env.Bool("EXCEL_ESCAPE_CSV_FORMULAS", c.EscapeFormulas)
		c.EscapeCSVFormulas = &value
	}
	c.CSVDelimiter = env.Value("EXCEL_CSV_DELIMITER", c.CSVDelimiter, parseCSVSeparator)
	c.CSVEnclosure = env.Value("EXCEL_CSV_ENCLOSURE", c.CSVEnclosure, parseCSVSeparator)
	c.CSVEncoding = env.String("EXCEL_CSV_ENCODING", c.CSVEncoding)
	c.CSVAddBOM = env.Bool("EXCEL_CSV_BOM", c.CSVAddBOM)
	c.CSVEOL = env.Value("EXCEL_CSV_EOL", c.CSVEOL, parseCSVEOL)
	c.UseInlineStrings = env.Bool("EXCEL_INLINE_STRINGS", c.UseInlineStrings)
	c.TempDir = env.String("EXCEL_TEMP_DIR", c.TempDir)
	c.MaxScratchBytes = env.Value("EXCEL_MAX_SCRATCH_BYTES", c.MaxScratchBytes, parseLimitBytes)
	c.PreserveImportedFormulas = env.Bool("EXCEL_PRESERVE_IMPORTED_FORMULAS", c.PreserveImportedFormulas)

	l := &c.Limits
	l.MaxArchiveBytes = env.Value("EXCEL_MAX_ARCHIVE_BYTES", l.MaxArchiveBytes, parseLimitBytes)
	l.MaxZipEntries = env.Int("EXCEL_MAX_ZIP_ENTRIES", l.MaxZipEntries)
	l.MaxEntryBytes = env.Value("EXCEL_MAX_ENTRY_BYTES", l.MaxEntryBytes, parseLimitBytes)
	l.MaxTotalUncompressedBytes = env.Value("EXCEL_MAX_TOTAL_UNCOMPRESSED_BYTES", l.MaxTotalUncompressedBytes, parseLimitBytes)
	l.MaxCompressionRatio = env.Value("EXCEL_MAX_COMPRESSION_RATIO", l.MaxCompressionRatio, parseRatio)
	l.RatioCheckFloorBytes = env.Value("EXCEL_RATIO_CHECK_FLOOR_BYTES", l.RatioCheckFloorBytes, parseLimitBytes)
	l.MaxCells = env.Int("EXCEL_MAX_CELLS", l.MaxCells)
	l.MaxHeaderBytes = env.Int("EXCEL_MAX_HEADER_BYTES", l.MaxHeaderBytes)
	l.MaxMaterializedBytes = env.Value("EXCEL_MAX_MATERIALIZED_BYTES", l.MaxMaterializedBytes, parseLimitBytes)
	l.MaxRows = env.Int("EXCEL_MAX_ROWS", l.MaxRows)
	l.MaxColumns = env.Int("EXCEL_MAX_COLUMNS", l.MaxColumns)
	l.MaxSheets = env.Int("EXCEL_MAX_SHEETS", l.MaxSheets)
	l.MaxCellBytes = env.Int("EXCEL_MAX_CELL_BYTES", l.MaxCellBytes)
	l.MaxCSVRecordBytes = env.Int("EXCEL_MAX_CSV_RECORD_BYTES", l.MaxCSVRecordBytes)
	l.MaxSharedStrings = env.Int("EXCEL_MAX_SHARED_STRINGS", l.MaxSharedStrings)
	l.MaxSharedStringsBytes = env.Value("EXCEL_MAX_SHARED_STRINGS_BYTES", l.MaxSharedStringsBytes, parseLimitBytes)
	l.MaxStyles = env.Int("EXCEL_MAX_STYLES", l.MaxStyles)
	l.MaxXMLDepth = env.Int("EXCEL_MAX_XML_DEPTH", l.MaxXMLDepth)
}

func parseCSVSeparator(raw string) (rune, error) {
	if raw == `\t` {
		return '\t', nil
	}
	value, size := utf8.DecodeRuneInString(raw)
	if value == utf8.RuneError || value == 0 || size != len(raw) {
		return 0, errors.New("must be one CSV separator rune")
	}
	return value, nil
}

func parseCSVEOL(raw string) (string, error) {
	switch raw {
	case `\n`, "\n":
		return "\n", nil
	case `\r\n`, "\r\n":
		return "\r\n", nil
	default:
		return "", errors.New("must be LF (\\n) or CRLF (\\r\\n)")
	}
}

func parseLimitBytes(raw string) (int64, error) {
	value, err := strconv.ParseInt(raw, 10, 64)
	if err != nil || value < 0 {
		return 0, errors.New("must be a nonnegative byte count")
	}
	return value, nil
}

func parseRatio(raw string) (float64, error) {
	value, err := strconv.ParseFloat(raw, 64)
	if err != nil || (excel.Limits{MaxCompressionRatio: value}).Validate() != nil {
		return 0, errors.New("must be a finite nonnegative compression ratio")
	}
	return value, nil
}
