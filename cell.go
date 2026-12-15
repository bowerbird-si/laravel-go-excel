package excel

import (
	"fmt"
	"strings"
	"time"
)

// CellKind identifies the corresponding OpenSpout Cell subtype.
type CellKind uint8

const (
	// CellEmpty corresponds to OpenSpout EmptyCell.
	CellEmpty CellKind = iota
	// CellString corresponds to OpenSpout StringCell.
	CellString
	// CellNumeric corresponds to OpenSpout NumericCell.
	CellNumeric
	// CellBoolean corresponds to OpenSpout BooleanCell.
	CellBoolean
	// CellDateTime corresponds to OpenSpout DateTimeCell.
	CellDateTime
	// CellDateInterval corresponds to OpenSpout DateIntervalCell.
	CellDateInterval
	// CellFormula corresponds to OpenSpout FormulaCell.
	CellFormula
	// CellError corresponds to OpenSpout ErrorCell.
	CellError
)

// Cell holds an OpenSpout-style typed value and its presentation.
type Cell struct {
	// Kind identifies the value type.
	Kind CellKind
	// Value is the typed value or formula expression.
	Value any
	// ComputedValue is the cached value of a formula.
	ComputedValue any
	// Style overrides the row and workbook styles.
	Style *Style
	// Comment attaches a spreadsheet note.
	Comment *Comment
	// Hyperlink attaches a link.
	Hyperlink *Hyperlink
	imported  bool
}

// IsImported reports whether the cell is a formula read from an XLSX workbook.
func (c Cell) IsImported() bool { return c.imported }

func (c Cell) withoutImportedFormula() Cell {
	if c.Kind != CellFormula || !c.imported {
		return c
	}
	cached := c.ComputedValue
	// Cached values from the reader are scalars. Keep caller-modified caches inert too.
	if value, ok := cached.(Cell); ok {
		cached = textValue(value.Value)
	}
	return CellFromValue(cached, WithDetectFormulas(false), WithCellStyle(c.Style),
		WithCellComment(c.Comment), WithCellHyperlink(c.Hyperlink))
}

// Row holds OpenSpout-style cells and optional row presentation.
type Row struct {
	// Cells are ordered from column A.
	Cells []Cell
	// Style applies to cells without their own style.
	Style *Style
	// Height sets a custom height in points when positive.
	Height float64
	// Hidden hides the row.
	Hidden bool
	// Collapsed marks a collapsed group.
	Collapsed bool
	// OutlineLevel is the grouping level from 0 to 7.
	OutlineLevel int
}

// CellOption configures CellFromValue, the counterpart of OpenSpout Cell::fromValue.
type CellOption func(*cellOptions)

type cellOptions struct {
	style          *Style
	comment        *Comment
	hyperlink      *Hyperlink
	detectFormulas bool
}

// WithCellStyle supplies the style for CellFromValue.
func WithCellStyle(style *Style) CellOption { return func(o *cellOptions) { o.style = style } }

// WithCellComment attaches an OpenSpout-style comment to CellFromValue.
func WithCellComment(comment *Comment) CellOption {
	return func(o *cellOptions) { o.comment = comment }
}

// WithCellHyperlink attaches an OpenSpout-style hyperlink to CellFromValue.
func WithCellHyperlink(link *Hyperlink) CellOption {
	return func(o *cellOptions) { o.hyperlink = link }
}

// WithDetectFormulas opts in to interpreting strings beginning with "=" as formulas.
func WithDetectFormulas(enabled bool) CellOption {
	return func(o *cellOptions) { o.detectFormulas = enabled }
}

// CellFromValue converts a Go value to a cell, like OpenSpout Cell::fromValue.
// CellFromValue("=1+2") produces a string cell unless formula detection is enabled.
func CellFromValue(v any, opts ...CellOption) Cell {
	var o cellOptions
	for _, opt := range opts {
		opt(&o)
	}
	var c Cell
	switch value := v.(type) {
	case Cell:
		c = value
	case nil:
		c = EmptyCell()
	case string:
		c = StringCell(value)
		if o.detectFormulas && strings.HasPrefix(value, "=") {
			c = FormulaCell(value)
		}
	case []byte:
		c = StringCell(string(value))
	case bool:
		c = BoolCell(value)
	case time.Time:
		c = DateTimeCell(value)
	case time.Duration:
		c = DateIntervalCell(value)
	case int, int8, int16, int32, int64, uint, uint8, uint16, uint32, uint64, uintptr, float32, float64:
		c = Cell{Kind: CellNumeric, Value: value}
	default:
		c = StringCell(fmt.Sprint(value))
	}
	if o.style != nil {
		c.Style = o.style
	}
	if o.comment != nil {
		c.Comment = o.comment
	}
	if o.hyperlink != nil {
		c.Hyperlink = o.hyperlink
	}
	return c
}

// EmptyCell constructs the equivalent of an OpenSpout EmptyCell.
func EmptyCell() Cell { return Cell{} }

// StringCell constructs an OpenSpout StringCell, preserving leading "=" as text.
func StringCell(value string) Cell { return Cell{Kind: CellString, Value: value} }

// IntCell constructs an OpenSpout NumericCell from an integer without rounding.
func IntCell(value int64) Cell { return Cell{Kind: CellNumeric, Value: value} }

// NumericCell constructs an OpenSpout NumericCell from a floating-point value.
func NumericCell(value float64) Cell { return Cell{Kind: CellNumeric, Value: value} }

// BoolCell constructs an OpenSpout BooleanCell.
func BoolCell(value bool) Cell { return Cell{Kind: CellBoolean, Value: value} }

// DateTimeCell constructs an OpenSpout DateTimeCell from a wall-clock time.
func DateTimeCell(value time.Time) Cell { return Cell{Kind: CellDateTime, Value: value} }

// DateIntervalCell constructs an OpenSpout DateIntervalCell from a duration.
func DateIntervalCell(value time.Duration) Cell { return Cell{Kind: CellDateInterval, Value: value} }

// FormulaCell constructs an OpenSpout FormulaCell with an optional cached value.
func FormulaCell(expression string, computed ...any) Cell {
	c := Cell{Kind: CellFormula, Value: expression}
	if len(computed) > 0 {
		c.ComputedValue = computed[0]
	}
	return c
}

// ErrorCell constructs an OpenSpout ErrorCell, for example ErrorCell("#DIV/0!").
func ErrorCell(value string) Cell { return Cell{Kind: CellError, Value: value} }

// RowFromValues converts values like OpenSpout Row::fromValues.
func RowFromValues(values []any, opts ...CellOption) Row {
	cells := make([]Cell, len(values))
	for i, value := range values {
		cells[i] = CellFromValue(value, opts...)
	}
	return Row{Cells: cells}
}

func cellValue(cell Cell) any {
	if cell.Kind == CellFormula {
		return cell.ComputedValue
	}
	return cell.Value
}
