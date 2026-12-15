package laravelexcel

import (
	"context"
	"errors"
	"fmt"
	"slices"

	"github.com/bowerbird-si/laravel-go-excel"
	laravel "go.laravel.com"
)

// Package installs FastExcel in a Laravel for Go application, like PHP's
// FastExcelServiceProvider. Its zero value installs the defaults.
type Package struct {
	configure []func(*Config)
}

var _ laravel.Package = (*Package)(nil)

// New creates a FastExcelServiceProvider equivalent. Configuration callbacks run
// in order after the EXCEL_* environment settings have been read.
func New(configure ...func(*Config)) *Package {
	return &Package{configure: slices.Clone(configure)}
}

type service struct {
	config Config
}

// Register validates the application settings and installs immutable FastExcel defaults.
func (p *Package) Register(app *laravel.Registrar) error {
	if p == nil {
		return errors.New("laravelexcel: nil package")
	}
	cfg := DefaultConfig()
	cfg.readFrom(app.Env())
	if err := app.Env().Err(); err != nil {
		return fmt.Errorf("laravelexcel: %w", err)
	}
	if err := cfg.Validate(); err != nil {
		return fmt.Errorf("laravelexcel: environment settings: %w", err)
	}
	for _, change := range p.configure {
		if change != nil {
			change(&cfg)
		}
	}
	if err := cfg.Validate(); err != nil {
		return fmt.Errorf("laravelexcel: %w", err)
	}
	app.Services(&service{config: cfg.clone()})
	return nil
}

// From returns a fresh FastExcel configured for the application, like PHP's
// Facades\FastExcel. It panics if ctx has no application that registered Package.
func From(ctx context.Context) *excel.FastExcel {
	return laravel.ServicesOf[*service](ctx).config.NewFastExcel()
}

// Data returns a fresh FastExcel with an export source, like PHP's
// FastExcel::data($data) and fastexcel($data).
func Data(ctx context.Context, data any) *excel.FastExcel {
	return From(ctx).Data(data)
}

// ConfigFrom returns a copy of the validated configuration, using the same
// application context as From.
func ConfigFrom(ctx context.Context) Config {
	return laravel.ServicesOf[*service](ctx).config.clone()
}

func configureFastExcel(fx *excel.FastExcel, configure []func(*excel.FastExcel)) *excel.FastExcel {
	for _, change := range configure {
		if change != nil {
			change(fx)
		}
	}
	return fx
}
