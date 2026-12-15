package excel

import "errors"

var (
	// ErrUnsupportedFormat indicates the spreadsheet format is unsupported.
	ErrUnsupportedFormat = errors.New("excel: the spreadsheet format is unsupported")
	// ErrZipBomb indicates an archive exceeds a decompression limit.
	ErrZipBomb = errors.New("excel: an archive exceeds a decompression limit")
	// ErrUnsafeXML indicates XML contains a directive or exceeds a parsing limit.
	ErrUnsafeXML = errors.New("excel: XML contains a directive or exceeds a parsing limit")
	// ErrInvalidArchive indicates the workbook archive is malformed.
	ErrInvalidArchive = errors.New("excel: the workbook archive is malformed")
	// ErrLimitExceeded indicates a configured resource limit was exceeded.
	ErrLimitExceeded = errors.New("excel: a configured resource limit was exceeded")
	// ErrInvalidSheetName indicates a worksheet name is invalid or duplicated.
	ErrInvalidSheetName = errors.New("excel: a worksheet name is invalid or duplicated")
	// ErrSheetNotFound indicates the requested worksheet does not exist.
	ErrSheetNotFound = errors.New("excel: the requested worksheet does not exist")
	// ErrInvalidColumnRef indicates a column or cell reference is invalid.
	ErrInvalidColumnRef = errors.New("excel: a column or cell reference is invalid")
	// ErrMultipleSheetsUnsupported indicates the format permits only one worksheet.
	ErrMultipleSheetsUnsupported = errors.New("excel: the format permits only one worksheet")
	// ErrTransposeLazyUnsupported indicates transposition requires materialized rows.
	ErrTransposeLazyUnsupported = errors.New("excel: transposition requires materialized rows")
	// ErrInvalidOption indicates an option or supplied value is invalid.
	ErrInvalidOption = errors.New("excel: an option or supplied value is invalid")
	// ErrNonRegularFile indicates the path does not identify an allowed regular file.
	ErrNonRegularFile = errors.New("excel: the path does not identify an allowed regular file")
	// ErrWriterNotOpened indicates the writer is closed or uninitialized.
	ErrWriterNotOpened = errors.New("excel: the writer is closed or uninitialized")
	// ErrWriterAlreadyOpened indicates the writer is already open.
	ErrWriterAlreadyOpened = errors.New("excel: the writer is already open")
	// ErrReaderNotOpened indicates the reader is closed or uninitialized.
	ErrReaderNotOpened = errors.New("excel: the reader is closed or uninitialized")
	// ErrEncryptedFile indicates the workbook uses an unsupported encrypted container.
	ErrEncryptedFile = errors.New("excel: the workbook uses an unsupported encrypted container")
)
