package excel

import (
	"fmt"
	"math"
)

// Limits bounds work on untrusted spreadsheets. Zero fields use DefaultLimits.
type Limits struct {
	// MaxArchiveBytes controls the maximum raw ZIP archive size in bytes.
	MaxArchiveBytes int64
	// MaxZipEntries controls ZIP directory entries.
	MaxZipEntries int
	// MaxEntryBytes controls uncompressed bytes per ZIP entry.
	MaxEntryBytes int64
	// MaxTotalUncompressedBytes controls uncompressed bytes across unique entries.
	MaxTotalUncompressedBytes int64
	// MaxCompressionRatio controls the uncompressed-to-compressed size ratio.
	MaxCompressionRatio float64
	// RatioCheckFloorBytes controls the minimum decoded size for ratio checks.
	RatioCheckFloorBytes int64
	// MaxXMLDepth controls XML element nesting.
	MaxXMLDepth int
	// MaxSharedStrings controls shared string entries.
	MaxSharedStrings int
	// MaxSharedStringsBytes controls decoded shared string bytes.
	MaxSharedStringsBytes int64
	// MaxStyles controls style entries (numFmts and cellXfs) parsed from styles.xml.
	MaxStyles int
	// MaxCellBytes controls bytes per cell and XML token.
	MaxCellBytes int
	// MaxCSVRecordBytes controls decoded bytes per CSV record.
	MaxCSVRecordBytes int
	// MaxColumns controls columns per record.
	MaxColumns int
	// MaxRows controls physical rows per sheet.
	MaxRows int
	// MaxCells bounds logical cells across a workbook, including sparse padding.
	MaxCells int
	// MaxHeaderBytes bounds the bytes in normalized header keys per sheet.
	MaxHeaderBytes int
	// MaxMaterializedBytes bounds the estimated size of FastExcel import collections.
	MaxMaterializedBytes int64
	// MaxSheets controls worksheets per workbook.
	MaxSheets int
}

// DefaultLimits returns the default spreadsheet resource limits.
func DefaultLimits() Limits {
	return Limits{
		MaxArchiveBytes:           50 << 20,
		MaxZipEntries:             1000,
		MaxEntryBytes:             100 << 20,
		MaxTotalUncompressedBytes: 250 << 20,
		MaxCompressionRatio:       100,
		RatioCheckFloorBytes:      1 << 20,
		MaxXMLDepth:               64,
		MaxSharedStrings:          2_000_000,
		MaxSharedStringsBytes:     64 << 20,
		MaxStyles:                 65_536,
		MaxCellBytes:              1 << 20,
		MaxCSVRecordBytes:         4 << 20,
		MaxColumns:                maxExcelColumns,
		MaxRows:                   maxExcelRows,
		MaxCells:                  5_000_000,
		MaxHeaderBytes:            4 << 20,
		MaxMaterializedBytes:      128 << 20,
		MaxSheets:                 256,
	}
}

// Validate reports invalid limits. For example, Limits{MaxRows: -1}.Validate fails.
func (l Limits) Validate() error {
	switch {
	case l.MaxArchiveBytes < 0:
		return fmt.Errorf("%w: MaxArchiveBytes", ErrInvalidOption)
	case l.MaxZipEntries < 0:
		return fmt.Errorf("%w: MaxZipEntries", ErrInvalidOption)
	case l.MaxEntryBytes < 0:
		return fmt.Errorf("%w: MaxEntryBytes", ErrInvalidOption)
	case l.MaxTotalUncompressedBytes < 0:
		return fmt.Errorf("%w: MaxTotalUncompressedBytes", ErrInvalidOption)
	case l.MaxCompressionRatio < 0:
		return fmt.Errorf("%w: MaxCompressionRatio", ErrInvalidOption)
	case l.RatioCheckFloorBytes < 0:
		return fmt.Errorf("%w: RatioCheckFloorBytes", ErrInvalidOption)
	case l.MaxXMLDepth < 0:
		return fmt.Errorf("%w: MaxXMLDepth", ErrInvalidOption)
	case l.MaxSharedStrings < 0:
		return fmt.Errorf("%w: MaxSharedStrings", ErrInvalidOption)
	case l.MaxSharedStringsBytes < 0:
		return fmt.Errorf("%w: MaxSharedStringsBytes", ErrInvalidOption)
	case l.MaxStyles < 0:
		return fmt.Errorf("%w: MaxStyles", ErrInvalidOption)
	case l.MaxCellBytes < 0:
		return fmt.Errorf("%w: MaxCellBytes", ErrInvalidOption)
	case l.MaxCSVRecordBytes < 0:
		return fmt.Errorf("%w: MaxCSVRecordBytes", ErrInvalidOption)
	case l.MaxColumns < 0:
		return fmt.Errorf("%w: MaxColumns", ErrInvalidOption)
	case l.MaxRows < 0:
		return fmt.Errorf("%w: MaxRows", ErrInvalidOption)
	case l.MaxCells < 0:
		return fmt.Errorf("%w: MaxCells", ErrInvalidOption)
	case l.MaxHeaderBytes < 0:
		return fmt.Errorf("%w: MaxHeaderBytes", ErrInvalidOption)
	case l.MaxMaterializedBytes < 0:
		return fmt.Errorf("%w: MaxMaterializedBytes", ErrInvalidOption)
	case l.MaxSheets < 0:
		return fmt.Errorf("%w: MaxSheets", ErrInvalidOption)
	case math.IsNaN(l.MaxCompressionRatio) || math.IsInf(l.MaxCompressionRatio, 0):
		return fmt.Errorf("%w: MaxCompressionRatio", ErrInvalidOption)
	case l.MaxRows > maxExcelRows || l.MaxColumns > maxExcelColumns:
		return fmt.Errorf("%w: Excel worksheet dimensions", ErrInvalidOption)
	}
	return nil
}

func (l Limits) withDefaults() Limits {
	d := DefaultLimits()
	if l.MaxArchiveBytes == 0 {
		l.MaxArchiveBytes = d.MaxArchiveBytes
	}
	if l.MaxZipEntries == 0 {
		l.MaxZipEntries = d.MaxZipEntries
	}
	if l.MaxEntryBytes == 0 {
		l.MaxEntryBytes = d.MaxEntryBytes
	}
	if l.MaxTotalUncompressedBytes == 0 {
		l.MaxTotalUncompressedBytes = d.MaxTotalUncompressedBytes
	}
	if l.MaxCompressionRatio == 0 {
		l.MaxCompressionRatio = d.MaxCompressionRatio
	}
	if l.RatioCheckFloorBytes == 0 {
		l.RatioCheckFloorBytes = d.RatioCheckFloorBytes
	}
	if l.MaxXMLDepth == 0 {
		l.MaxXMLDepth = d.MaxXMLDepth
	}
	if l.MaxSharedStrings == 0 {
		l.MaxSharedStrings = d.MaxSharedStrings
	}
	if l.MaxSharedStringsBytes == 0 {
		l.MaxSharedStringsBytes = d.MaxSharedStringsBytes
	}
	if l.MaxStyles == 0 {
		l.MaxStyles = d.MaxStyles
	}
	if l.MaxCellBytes == 0 {
		l.MaxCellBytes = d.MaxCellBytes
	}
	if l.MaxCSVRecordBytes == 0 {
		l.MaxCSVRecordBytes = d.MaxCSVRecordBytes
	}
	if l.MaxColumns == 0 {
		l.MaxColumns = d.MaxColumns
	}
	if l.MaxRows == 0 {
		l.MaxRows = d.MaxRows
	}
	if l.MaxCells == 0 {
		l.MaxCells = d.MaxCells
	}
	if l.MaxHeaderBytes == 0 {
		l.MaxHeaderBytes = d.MaxHeaderBytes
	}
	if l.MaxMaterializedBytes == 0 {
		l.MaxMaterializedBytes = d.MaxMaterializedBytes
	}
	if l.MaxSheets == 0 {
		l.MaxSheets = d.MaxSheets
	}
	return l
}
