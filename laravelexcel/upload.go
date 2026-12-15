package laravelexcel

import (
	"context"
	"fmt"
	"iter"

	"github.com/bowerbird-si/laravel-go-excel"
	"go.laravel.com/web"
)

// ImportUpload reads the selected sheet from an UploadedFile, like FastExcel::import.
func ImportUpload(ctx context.Context, upload *web.Upload, configure ...func(*excel.FastExcel)) ([]excel.Record, error) {
	if err := validateUpload(upload); err != nil {
		return nil, err
	}
	return configureFastExcel(From(ctx), configure).ImportFileNoFollow(upload.Path(), upload.Name, "")
}

// ImportUploadWithCallback maps rows of an UploadedFile, like FastExcel::import(file, callback).
func ImportUploadWithCallback(ctx context.Context, upload *web.Upload, fn any, configure ...func(*excel.FastExcel)) ([]any, error) {
	if err := validateUpload(upload); err != nil {
		return nil, err
	}
	return configureFastExcel(From(ctx), configure).ImportFileNoFollowWithCallback(upload.Path(), upload.Name, "", fn)
}

// ImportUploadLazy streams rows of an UploadedFile, like FastExcel::importLazy.
// Consume the iterator before the handler returns, while the temporary file exists.
func ImportUploadLazy(ctx context.Context, upload *web.Upload, configure ...func(*excel.FastExcel)) iter.Seq2[excel.Record, error] {
	if err := validateUpload(upload); err != nil {
		return func(yield func(excel.Record, error) bool) { yield(nil, err) }
	}
	return configureFastExcel(From(ctx), configure).ImportFileLazyNoFollow(upload.Path(), upload.Name, "")
}

// ImportUploadSheets reads all sheets of an UploadedFile, like FastExcel::importSheets.
func ImportUploadSheets(ctx context.Context, upload *web.Upload, configure ...func(*excel.FastExcel)) ([]excel.ImportedSheet[excel.Record], error) {
	if err := validateUpload(upload); err != nil {
		return nil, err
	}
	return configureFastExcel(From(ctx), configure).ImportFileSheetsNoFollow(upload.Path(), upload.Name, "")
}

// ImportUploadSheetsWithCallback maps rows from each sheet of an UploadedFile,
// like FastExcel::importSheets(file, callback).
func ImportUploadSheetsWithCallback(ctx context.Context, upload *web.Upload, fn any, configure ...func(*excel.FastExcel)) ([]excel.ImportedSheet[any], error) {
	if err := validateUpload(upload); err != nil {
		return nil, err
	}
	return configureFastExcel(From(ctx), configure).ImportFileSheetsNoFollowWithCallback(upload.Path(), upload.Name, "", fn)
}

func validateUpload(upload *web.Upload) error {
	// Upload.ContentType reopens the path without O_NOFOLLOW. Let the core
	// sniff the file using the same securely opened descriptor it imports.
	if upload == nil || upload.Path() == "" {
		return fmt.Errorf("%w: missing temporary upload file", excel.ErrInvalidOption)
	}
	return nil
}
