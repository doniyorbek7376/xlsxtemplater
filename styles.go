package xlsxtemplater

import (
	"errors"
	"fmt"
	"strings"

	"codeberg.org/tealeg/xlsx/v4"
	"github.com/vensas/hypaxel/go"
)

// ErrUnsupportedFormat reports template formatting that cannot be written to the output.
var ErrUnsupportedFormat = errors.New("xlsxtemplater: unsupported cell format")

// maxRowHeight is Excel's limit in points.
const maxRowHeight = 409

const (
	// A width counts digits of the workbook's base font, which hypaxel fixes to Calibri 11
	// (7 pixels) and templates are laid out for Arial 11 (8 pixels), as v0.0.12 wrote it.
	widthScale = 8.0 / 7

	// defaultColumnWidth is a column without a width of its own, in Arial 11 digits.
	defaultColumnWidth = 9

	// maxColumnWidth is Excel's limit in digits.
	maxColumnWidth = 255
)

var borderStyles = map[string]hypaxel.BorderStyle{
	"":                 hypaxel.BorderNone,
	"none":             hypaxel.BorderNone,
	"thin":             hypaxel.BorderThin,
	"medium":           hypaxel.BorderMedium,
	"dashed":           hypaxel.BorderDashed,
	"dotted":           hypaxel.BorderDotted,
	"thick":            hypaxel.BorderThick,
	"double":           hypaxel.BorderDouble,
	"hair":             hypaxel.BorderHair,
	"mediumDashed":     hypaxel.BorderMediumDashed,
	"dashDot":          hypaxel.BorderDashDot,
	"mediumDashDot":    hypaxel.BorderMediumDashDot,
	"dashDotDot":       hypaxel.BorderDashDotDot,
	"mediumDashDotDot": hypaxel.BorderMediumDashDotDot,
	"slantDashDot":     hypaxel.BorderSlantDashDot,
}

var horizontalAligns = map[string]hypaxel.HAlign{
	"":                 hypaxel.AlignGeneral,
	"general":          hypaxel.AlignGeneral,
	"left":             hypaxel.AlignLeft,
	"center":           hypaxel.AlignCenter,
	"right":            hypaxel.AlignRight,
	"fill":             hypaxel.AlignFill,
	"justify":          hypaxel.AlignJustify,
	"centerContinuous": hypaxel.AlignCenterContinuous,
	"distributed":      hypaxel.AlignDistributed,
}

var verticalAligns = map[string]hypaxel.VAlign{
	"":            hypaxel.VAlignBottom,
	"bottom":      hypaxel.VAlignBottom,
	"top":         hypaxel.VAlignTop,
	"center":      hypaxel.VAlignCenter,
	"justify":     hypaxel.VAlignJustify,
	"distributed": hypaxel.VAlignDistributed,
}

// convertStyle turns a template cell's style and number format into an output style.
func convertStyle(style *xlsx.Style, numFmt string) (hypaxel.Style, error) {
	out := hypaxel.Style{NumberFormat: numFmt}
	if isGeneral(numFmt) {
		out.NumberFormat = hypaxel.FormatGeneral
	}

	var err error
	if out.Font, err = convertFont(style.Font); err != nil {
		return hypaxel.Style{}, err
	}

	if out.Fill, err = convertFill(style.Fill); err != nil {
		return hypaxel.Style{}, err
	}

	if out.Border, err = convertBorder(style.Border); err != nil {
		return hypaxel.Style{}, err
	}

	if out.Alignment, err = convertAlignment(style.Alignment); err != nil {
		return hypaxel.Style{}, err
	}

	return out, nil
}

func isGeneral(numFmt string) bool {
	return numFmt == "" || strings.EqualFold(numFmt, hypaxel.FormatGeneral)
}

// convertFont drops a font without a name, as v0.0.12 did: such cells are plain Arial 11.
func convertFont(font xlsx.Font) (hypaxel.Font, error) {
	if font.Name == "" {
		return hypaxel.Font{Name: "Arial", Size: 11}, nil
	}

	color, err := parseColor(font.Color)
	if err != nil {
		return hypaxel.Font{}, fmt.Errorf("font: %w", err)
	}

	return hypaxel.Font{
		Name:      font.Name,
		Size:      font.Size,
		Bold:      font.Bold,
		Italic:    font.Italic,
		Underline: font.Underline,
		Strike:    font.Strike,
		Color:     color,
	}, nil
}

func convertFill(fill xlsx.Fill) (hypaxel.Color, error) {
	switch fill.PatternType {
	case "", "none":
		return 0, nil
	case "solid":
		color, err := parseColor(fill.FgColor)
		if err != nil {
			return 0, fmt.Errorf("fill: %w", err)
		}

		return color, nil
	default:
		return 0, fmt.Errorf("%w: fill pattern %q", ErrUnsupportedFormat, fill.PatternType)
	}
}

func convertBorder(border xlsx.Border) (hypaxel.Border, error) {
	var out hypaxel.Border

	for _, side := range []struct {
		style, color string
		line         *hypaxel.BorderLine
	}{
		{border.Left, border.LeftColor, &out.Left},
		{border.Right, border.RightColor, &out.Right},
		{border.Top, border.TopColor, &out.Top},
		{border.Bottom, border.BottomColor, &out.Bottom},
	} {
		style, ok := borderStyles[side.style]
		if !ok {
			return hypaxel.Border{}, fmt.Errorf("%w: border %q", ErrUnsupportedFormat, side.style)
		}

		if style == hypaxel.BorderNone {
			continue
		}

		color, err := parseColor(side.color)
		if err != nil {
			return hypaxel.Border{}, fmt.Errorf("border: %w", err)
		}

		*side.line = hypaxel.BorderLine{Style: style, Color: color}
	}

	return out, nil
}

func convertAlignment(align xlsx.Alignment) (hypaxel.Alignment, error) {
	horizontal, ok := horizontalAligns[align.Horizontal]
	if !ok {
		return hypaxel.Alignment{}, fmt.Errorf("%w: horizontal alignment %q", ErrUnsupportedFormat, align.Horizontal)
	}

	vertical, ok := verticalAligns[align.Vertical]
	if !ok {
		return hypaxel.Alignment{}, fmt.Errorf("%w: vertical alignment %q", ErrUnsupportedFormat, align.Vertical)
	}

	if align.Indent < 0 || align.Indent > 255 {
		return hypaxel.Alignment{}, fmt.Errorf("%w: indent %d", ErrUnsupportedFormat, align.Indent)
	}

	// 255 is vertical text
	if r := align.TextRotation; r < 0 || r > 180 && r != 255 {
		return hypaxel.Alignment{}, fmt.Errorf("%w: text rotation %d", ErrUnsupportedFormat, r)
	}

	return hypaxel.Alignment{
		Horizontal:  horizontal,
		Vertical:    vertical,
		WrapText:    align.WrapText,
		ShrinkToFit: align.ShrinkToFit,
		Indent:      uint8(align.Indent),
		Rotation:    uint8(align.TextRotation),
	}, nil
}

// parseColor reads RRGGBB or AARRGGBB; empty is "not set". Some templates hold a doubled
// alpha (FFFF000000), so only the last 8 digits of a longer value count.
func parseColor(argb string) (hypaxel.Color, error) {
	if argb == "" {
		return 0, nil
	}

	color, err := hypaxel.ParseColor(argb[max(0, len(argb)-8):])
	if err != nil {
		return 0, fmt.Errorf("%w: color %q", ErrUnsupportedFormat, argb)
	}

	return color, nil
}

func rowHeight(points float64) float64 {
	return min(points, maxRowHeight)
}

// columnWidth turns a template's width, 0 for none, into one of the same size in the output.
func columnWidth(width float64) float64 {
	if width == 0 {
		width = defaultColumnWidth
	}

	return min(width*widthScale, maxColumnWidth)
}

type columnLayout struct {
	width  float64
	hidden bool
	style  hypaxel.Style
}

// sheetLayout is what a sheet declares ahead of its rows.
type sheetLayout struct {
	columns                   []columnLayout
	frozenRows, frozenColumns int
}

func newSheetLayout(sheet *xlsx.Sheet) (sheetLayout, error) {
	var (
		layout sheetLayout
		err    error
	)

	sheet.Cols.ForEach(func(_ int, col *xlsx.Col) {
		if err != nil {
			return
		}

		column := columnLayout{hidden: col.Hidden != nil && *col.Hidden}
		if col.Width != nil {
			column.width = *col.Width
			column.hidden = column.hidden || *col.Width == 0
		}

		if style := col.GetStyle(); style != nil {
			if column.style, err = convertStyle(style, ""); err != nil {
				err = fmt.Errorf("column %d: %w", col.Min, err)
				return
			}
		}

		last := min(col.Max, hypaxel.MaxColumns)
		for len(layout.columns) < last {
			layout.columns = append(layout.columns, columnLayout{})
		}

		for i := max(col.Min, 1); i <= last; i++ {
			layout.columns[i-1] = column
		}
	})

	for len(layout.columns) < min(sheet.MaxCol, hypaxel.MaxColumns) {
		layout.columns = append(layout.columns, columnLayout{})
	}

	for i := range layout.columns {
		layout.columns[i].width = columnWidth(layout.columns[i].width)
	}

	for _, view := range sheet.SheetViews {
		if view.Pane != nil && view.Pane.State == "frozen" {
			layout.frozenRows, layout.frozenColumns = int(view.Pane.YSplit), int(view.Pane.XSplit)
		}
	}

	return layout, err
}

// options registers the column styles with w, so they are valid for this writer only.
func (l sheetLayout) options(w *hypaxel.Writer) hypaxel.SheetOptions {
	options := hypaxel.SheetOptions{
		Columns:       make([]hypaxel.Column, len(l.columns)),
		FrozenRows:    l.frozenRows,
		FrozenColumns: l.frozenColumns,
	}

	for i, column := range l.columns {
		options.Columns[i] = hypaxel.Column{Width: column.width, Hidden: column.hidden}
		if column.style != (hypaxel.Style{}) {
			options.Columns[i].Style = w.AddStyle(column.style)
		}
	}

	return options
}
