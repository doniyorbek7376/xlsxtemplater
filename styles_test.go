package xlsxtemplater

import (
	"bytes"
	"errors"
	"math"
	"testing"

	"codeberg.org/tealeg/xlsx/v4"
	"github.com/vensas/hypaxel/go"
)

func TestParseColor(t *testing.T) {
	tests := []struct {
		in      string
		want    hypaxel.Color
		wantErr error
	}{
		{"", 0, nil},
		{"FF112233", 0xFF112233, nil},
		{"112233", 0xFF112233, nil},
		{"FFFF000000", 0xFF000000, nil}, // 10 digits: the last 8 count
		{"red", 0, ErrUnsupportedFormat},
		{"XXXXXXXXXX", 0, ErrUnsupportedFormat},
	}

	for _, tt := range tests {
		got, err := parseColor(tt.in)
		if got != tt.want || !errors.Is(err, tt.wantErr) {
			t.Errorf("parseColor(%q) = %X, %v; want %X, %v", tt.in, got, err, tt.want, tt.wantErr)
		}
	}
}

func TestConvertStyle(t *testing.T) {
	style := &xlsx.Style{
		Font: xlsx.Font{Size: 14, Name: "Cambria", Color: "FF3366CC", Bold: true, Italic: true, Underline: true, Strike: true},
		Fill: *xlsx.NewFill("solid", "FFFFEB9C", "FF000000"),
		Border: xlsx.Border{
			Left: "thin", LeftColor: "FF112233", Right: "medium", RightColor: "FF445566",
			Top: "double", TopColor: "FF778899", Bottom: "none", BottomColor: "FFAABBCC",
		},
		Alignment: xlsx.Alignment{
			Horizontal: "right", Vertical: "center", WrapText: true, ShrinkToFit: true, Indent: 2, TextRotation: 90,
		},
	}

	want := hypaxel.Style{
		NumberFormat: "0.00",
		Font: hypaxel.Font{
			Name: "Cambria", Size: 14, Bold: true, Italic: true, Underline: true, Strike: true, Color: 0xFF3366CC,
		},
		Fill: 0xFFFFEB9C,
		Border: hypaxel.Border{
			Left:  hypaxel.BorderLine{Style: hypaxel.BorderThin, Color: 0xFF112233},
			Right: hypaxel.BorderLine{Style: hypaxel.BorderMedium, Color: 0xFF445566},
			Top:   hypaxel.BorderLine{Style: hypaxel.BorderDouble, Color: 0xFF778899},
		},
		Alignment: hypaxel.Alignment{
			Horizontal: hypaxel.AlignRight, Vertical: hypaxel.VAlignCenter,
			WrapText: true, ShrinkToFit: true, Indent: 2, Rotation: 90,
		},
	}

	got, err := convertStyle(style, "0.00")
	if err != nil {
		t.Fatal(err)
	}

	if got != want {
		t.Errorf("got  %+v\nwant %+v", got, want)
	}
}

func TestConvertStyleNames(t *testing.T) {
	borders := map[string]hypaxel.BorderStyle{
		"": hypaxel.BorderNone, "none": hypaxel.BorderNone, "thin": hypaxel.BorderThin, "medium": hypaxel.BorderMedium,
		"dashed": hypaxel.BorderDashed, "dotted": hypaxel.BorderDotted, "thick": hypaxel.BorderThick,
		"double": hypaxel.BorderDouble, "hair": hypaxel.BorderHair, "mediumDashed": hypaxel.BorderMediumDashed,
		"dashDot": hypaxel.BorderDashDot, "mediumDashDot": hypaxel.BorderMediumDashDot,
		"dashDotDot": hypaxel.BorderDashDotDot, "mediumDashDotDot": hypaxel.BorderMediumDashDotDot,
		"slantDashDot": hypaxel.BorderSlantDashDot,
	}
	for name, want := range borders {
		got, err := convertStyle(&xlsx.Style{Border: xlsx.Border{Left: name}}, "")
		if err != nil || got.Border.Left.Style != want {
			t.Errorf("border %q = %v, %v; want %v", name, got.Border.Left.Style, err, want)
		}
	}

	horizontal := map[string]hypaxel.HAlign{
		"": hypaxel.AlignGeneral, "general": hypaxel.AlignGeneral, "left": hypaxel.AlignLeft, "center": hypaxel.AlignCenter,
		"right": hypaxel.AlignRight, "fill": hypaxel.AlignFill, "justify": hypaxel.AlignJustify,
		"centerContinuous": hypaxel.AlignCenterContinuous, "distributed": hypaxel.AlignDistributed,
	}
	for name, want := range horizontal {
		got, err := convertStyle(&xlsx.Style{Alignment: xlsx.Alignment{Horizontal: name}}, "")
		if err != nil || got.Alignment.Horizontal != want {
			t.Errorf("horizontal %q = %v, %v; want %v", name, got.Alignment.Horizontal, err, want)
		}
	}

	vertical := map[string]hypaxel.VAlign{
		"": hypaxel.VAlignBottom, "bottom": hypaxel.VAlignBottom, "top": hypaxel.VAlignTop, "center": hypaxel.VAlignCenter,
		"justify": hypaxel.VAlignJustify, "distributed": hypaxel.VAlignDistributed,
	}
	for name, want := range vertical {
		got, err := convertStyle(&xlsx.Style{Alignment: xlsx.Alignment{Vertical: name}}, "")
		if err != nil || got.Alignment.Vertical != want {
			t.Errorf("vertical %q = %v, %v; want %v", name, got.Alignment.Vertical, err, want)
		}
	}

	for _, pattern := range []string{"", "none"} {
		got, err := convertStyle(&xlsx.Style{Fill: *xlsx.NewFill(pattern, "FFFFEB9C", "")}, "")
		if err != nil || got.Fill != 0 {
			t.Errorf("pattern %q = %v, %v; want no fill", pattern, got.Fill, err)
		}
	}

	for _, format := range []string{"", "general", "General", "GENERAL"} {
		got, err := convertStyle(&xlsx.Style{}, format)
		if err != nil || got.NumberFormat != "General" {
			t.Errorf("number format %q = %q, %v; want General", format, got.NumberFormat, err)
		}
	}
}

func TestConvertStyleUnsupported(t *testing.T) {
	tests := map[string]xlsx.Style{
		"pattern":      {Fill: *xlsx.NewFill("lightGray", "", "")},
		"border":       {Border: xlsx.Border{Top: "wavy"}},
		"border color": {Border: xlsx.Border{Top: "thin", TopColor: "red"}},
		"font color":   {Font: xlsx.Font{Name: "Calibri", Color: "red"}},
		"fill color":   {Fill: *xlsx.NewFill("solid", "red", "")},
		"horizontal":   {Alignment: xlsx.Alignment{Horizontal: "middle"}},
		"vertical":     {Alignment: xlsx.Alignment{Vertical: "middle"}},
		"indent":       {Alignment: xlsx.Alignment{Indent: 256}},
		"rotation":     {Alignment: xlsx.Alignment{TextRotation: 200}},
	}

	for name, style := range tests {
		t.Run(name, func(t *testing.T) {
			if _, err := convertStyle(&style, ""); !errors.Is(err, ErrUnsupportedFormat) {
				t.Errorf("err = %v; want ErrUnsupportedFormat", err)
			}
		})
	}
}

func TestRowHeight(t *testing.T) {
	for in, want := range map[float64]float64{0: 0, 42.5: 42.5, 409: 409, 500: 409} {
		if got := rowHeight(in); got != want {
			t.Errorf("rowHeight(%v) = %v; want %v", in, got, want)
		}
	}
}

func TestSheetLayout(t *testing.T) {
	file := xlsx.NewFile()
	sheet := addSheet(file, "Sheet1")
	sheet.SetColWidth(2, 4, 20)
	last := xlsx.NewColForRange(5, 16384)
	last.SetWidth(9)
	isHidden := true
	last.Hidden = &isHidden
	sheet.SetColParameters(last)
	sheet.SheetViews = []xlsx.SheetView{{Pane: &xlsx.Pane{YSplit: 4, XSplit: 1, State: "frozen"}}}

	layout, err := newSheetLayout(sheet)
	if err != nil {
		t.Fatal(err)
	}

	if layout.frozenRows != 4 || layout.frozenColumns != 1 {
		t.Errorf("frozen = %d rows, %d columns; want 4, 1", layout.frozenRows, layout.frozenColumns)
	}

	if len(layout.columns) != 16384 {
		t.Fatalf("%d columns; want 16384", len(layout.columns))
	}

	for i, want := range map[int]columnLayout{0: {width: 72. / 7}, 1: {width: 160. / 7}, 3: {width: 160. / 7}, 4: {width: 72. / 7, hidden: true}, 16383: {width: 72. / 7, hidden: true}} {
		if got := layout.columns[i]; math.Abs(got.width-want.width) > 1e-9 || got.hidden != want.hidden {
			t.Errorf("column %d = %+v; want %+v", i+1, got, want)
		}
	}

	w := hypaxel.NewWriter(&bytes.Buffer{})
	if _, err := w.AddSheetOptions("Sheet1", layout.options(w)); err != nil {
		t.Errorf("hypaxel refuses the layout: %v", err)
	}

	sheet.SheetViews[0].Pane.State = "split"
	if layout, _ = newSheetLayout(sheet); layout.frozenRows != 0 || layout.frozenColumns != 0 {
		t.Errorf("a split pane gave %d frozen rows, %d columns", layout.frozenRows, layout.frozenColumns)
	}
}

// Widths count base-font digits: 8 pixels in Arial 11 of v0.0.12, 7 in Calibri 11 of hypaxel.
func TestSheetLayoutKeepsPixelWidths(t *testing.T) {
	file := xlsx.NewFile()
	sheet := addSheet(file, "Sheet1")
	sheet.SetColWidth(2, 2, 25.87)
	sheet.SetColWidth(3, 3, 250)
	addRow(sheet, "a", "b", "c", "d", "e")

	layout, err := newSheetLayout(sheet)
	if err != nil {
		t.Fatal(err)
	}

	// a column without a width was 72 pixels; 255 is the format's limit
	want := []float64{72. / 7, 25.87 * 8 / 7, 255, 72. / 7, 72. / 7}
	if len(layout.columns) != len(want) {
		t.Fatalf("%d columns; want %d", len(layout.columns), len(want))
	}

	for i, column := range layout.columns {
		if math.Abs(column.width-want[i]) > 1e-9 {
			t.Errorf("column %d: width = %v; want %v", i+1, column.width, want[i])
		}
	}
}

// Excel hides a column of width 0; hypaxel takes 0 as "default width".
func TestSheetLayoutZeroWidthIsHidden(t *testing.T) {
	sheet := addSheet(xlsx.NewFile(), "Sheet1")
	sheet.SetColWidth(1, 1, 0)

	layout, err := newSheetLayout(sheet)
	if err != nil {
		t.Fatal(err)
	}

	if !layout.columns[0].hidden {
		t.Error("the column is visible")
	}
}

// Some templates have fonts without a name; v0.0.12 wrote those cells in plain Arial 11.
func TestConvertStyleFontWithoutName(t *testing.T) {
	got, err := convertStyle(&xlsx.Style{Font: xlsx.Font{Size: 10, Bold: true, Color: "FF3366CC"}}, "")
	if err != nil {
		t.Fatal(err)
	}

	if want := (hypaxel.Font{Name: "Arial", Size: 11}); got.Font != want {
		t.Errorf("font = %+v; want %+v", got.Font, want)
	}
}
