package laravelexcel_test

import (
	"github.com/bowerbird-si/laravel-go-excel"
	"github.com/bowerbird-si/laravel-go-excel/laravelexcel"
	laravel "go.laravel.com"
	"go.laravel.com/config"
	"go.laravel.com/routing"
	"go.laravel.com/web"
)

// Example registers FastExcel and exposes spreadsheet download and upload routes.
func Example() {
	_ = laravel.Options{
		Packages: []laravel.Package{laravelexcel.New()},
		Routes: laravel.Routes{
			API: func(route *routing.Router, _ *config.Config) {
				route.Get("/products.xlsx", func(r *web.Request) *web.Response {
					products := []excel.Record{{"Name": "Desk", "Quantity": 4}}
					return laravelexcel.Download(r.Context(), "products.xlsx", products)
				})
				route.Post("/products", func(r *web.Request) *web.Response {
					form, err := r.Bind[struct {
						File *web.Upload `json:"file"`
					}]()
					if err != nil {
						return web.Fail(err)
					}
					rows, err := laravelexcel.ImportUpload(r.Context(), form.File)
					if err != nil {
						return web.Fail(err)
					}
					return web.JSON(rows)
				})
			},
		},
	}
}
