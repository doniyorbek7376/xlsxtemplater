package xlsxtemplater

import (
	"encoding/json"
	"flag"
	"math"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"codeberg.org/tealeg/xlsx/v4"
	"github.com/vensas/hypaxel/go"
)

// The golden files hold what v0.0.12 (tealeg/xlsx) produced. Do not re-record them
// to make a test pass: a difference is a change in the output.
var update = flag.Bool("update", false, "record testdata/golden")

type workbookDump struct {
	Sheets []sheetDump
}

type sheetDump struct {
	Name                      string
	FrozenRows, FrozenColumns float64
	Columns                   map[int]columnDump
	Heights                   map[int]float64
	Merges                    []string
	Cells                     []cellDump
}

type columnDump struct {
	Width  float64
	Hidden bool
}

type cellDump struct {
	Ref    string
	Type   string
	Value  string
	NumFmt string
	Font   xlsx.Font
	Fill   xlsx.Fill
	Border xlsx.Border
	Align  xlsx.Alignment
}

// buildTemplate saves a template made by build and returns its path.
func buildTemplate(t testing.TB, build func(*xlsx.File)) string {
	t.Helper()

	file := xlsx.NewFile()
	build(file)

	path := filepath.Join(t.TempDir(), "template.xlsx")
	if err := file.Save(path); err != nil {
		t.Fatal(err)
	}

	return path
}

// dumpWorkbook reads a workbook into a form that does not depend on the library that wrote it.
func dumpWorkbook(t testing.TB, path string) workbookDump {
	t.Helper()

	file, err := xlsx.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}

	dump := workbookDump{}
	for i, sheet := range file.Sheets {
		dump.Sheets = append(dump.Sheets, dumpSheet(t, sheet, inlineTexts(t, path, i)))
	}

	return dump
}

// inlineTexts reads the texts of a sheet by cell: tealeg/xlsx trims spaces and line breaks
// around the ones that are stored in the cell itself.
func inlineTexts(t testing.TB, path string, sheet int) map[string]string {
	t.Helper()

	reader, err := hypaxel.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = reader.Close() }()

	rows, err := reader.RowsAt(sheet)
	if err != nil {
		t.Fatal(err)
	}

	texts := map[string]string{}
	for rows.Next() {
		for column, value := range rows.Row().Cells() {
			texts[hypaxel.CellRef(rows.Row().Index(), column)] = value.Text()
		}
	}

	if err := rows.Err(); err != nil {
		t.Fatal(err)
	}

	return texts
}

func dumpSheet(t testing.TB, sheet *xlsx.Sheet, inline map[string]string) sheetDump {
	t.Helper()

	dump := sheetDump{Name: sheet.Name, Columns: map[int]columnDump{}, Heights: map[int]float64{}}

	for _, view := range sheet.SheetViews {
		if view.Pane != nil && view.Pane.State == "frozen" {
			dump.FrozenRows, dump.FrozenColumns = view.Pane.YSplit, view.Pane.XSplit
		}
	}

	sheet.Cols.ForEach(func(_ int, col *xlsx.Col) {
		column := columnDump{Hidden: col.Hidden != nil && *col.Hidden}
		if col.Width != nil {
			column.Width = *col.Width
		}

		for i := col.Min; i <= min(col.Max, 200); i++ {
			dump.Columns[i] = column
		}
	})

	rowNumber := 0
	err := sheet.ForEachRow(func(row *xlsx.Row) error {
		rowNumber++
		if height := row.GetHeight(); height != 0 {
			dump.Heights[rowNumber] = height
		}

		column := 0

		return row.ForEachCell(func(cell *xlsx.Cell) error {
			column++
			ref := getCellName(column, rowNumber)
			if cell.HMerge > 0 || cell.VMerge > 0 {
				dump.Merges = append(dump.Merges, ref+":"+getCellName(column+cell.HMerge, rowNumber+cell.VMerge))
			}

			if d, ok := dumpCell(t, ref, cell, inline); ok {
				dump.Cells = append(dump.Cells, d)
			}

			return nil
		})
	})
	if err != nil {
		t.Fatal(err)
	}

	return dump
}

func dumpCell(t testing.TB, ref string, cell *xlsx.Cell, inline map[string]string) (cellDump, bool) {
	t.Helper()

	kind, value := "number", cell.Value

	switch cell.Type() {
	case xlsx.CellTypeString:
		kind = "text"
	case xlsx.CellTypeInline:
		kind, value = "text", inline[ref]
	default:
		// 1e-07 and 0.0000001 are the same number
		if number, err := strconv.ParseFloat(value, 64); err == nil {
			value = strconv.FormatFloat(number, 'f', -1, 64)
		}
	}

	// Bare cells under merged ranges, and the ones the reader pads short rows with
	// (they have no number format), are not in the sheet for a user.
	if value == "" && (kind != "text" || cell.NumFmt == "") {
		return cellDump{}, false
	}

	style := cell.GetStyle()
	dump := cellDump{
		Ref: ref, Type: kind, Value: value, NumFmt: cell.NumFmt,
		Font: style.Font, Fill: style.Fill, Border: style.Border, Align: style.Alignment,
	}

	if strings.EqualFold(dump.NumFmt, "general") {
		dump.NumFmt = "General"
	}

	// not rendered by Excel for a font that has a name
	dump.Font.Family, dump.Font.Charset = 0, 0
	if dump.Font.Color == "" {
		dump.Font.Color = "FF000000"
	}

	if dump.Fill.PatternType != "solid" {
		dump.Fill = xlsx.Fill{}
	}
	// a solid fill shows only its foreground colour
	dump.Fill.BgColor = ""

	for _, side := range []struct{ style, color *string }{
		{&dump.Border.Left, &dump.Border.LeftColor},
		{&dump.Border.Right, &dump.Border.RightColor},
		{&dump.Border.Top, &dump.Border.TopColor},
		{&dump.Border.Bottom, &dump.Border.BottomColor},
	} {
		if *side.style == "none" || *side.style == "" {
			*side.style, *side.color = "", ""
		} else if *side.color == "" {
			*side.color = "FF000000"
		}
	}

	if dump.Align.Horizontal == "general" {
		dump.Align.Horizontal = ""
	}

	if dump.Align.Vertical == "bottom" {
		dump.Align.Vertical = ""
	}

	return dump, true
}

func addSheet(file *xlsx.File, name string) *xlsx.Sheet {
	sheet, err := file.AddSheet(name)
	if err != nil {
		panic(err)
	}

	return sheet
}

func addRow(sheet *xlsx.Sheet, values ...string) *xlsx.Row {
	row := sheet.AddRow()
	for _, value := range values {
		row.AddCell().SetString(value)
	}

	return row
}

// oneSheet is a template of plain rows on Sheet1.
func oneSheet(rows ...[]string) func(*xlsx.File) {
	return func(file *xlsx.File) {
		sheet := addSheet(file, "Sheet1")
		for _, row := range rows {
			addRow(sheet, row...)
		}
	}
}

func boxed(border string) *xlsx.Style {
	style := xlsx.NewStyle()
	style.Border = *xlsx.NewBorder(border, border, border, border)
	style.ApplyBorder = true

	return style
}

type goldenCase struct {
	name    string
	build   func(*xlsx.File)
	content any
}

func goldenCases() []goldenCase {
	type m = map[string]any

	return []goldenCase{
		{
			"plain",
			oneSheet(
				[]string{"Title", "{{ .name }}", "Дата: {{ .date }}"},
				[]string{"{{ .date | format_date }}", "{{ .name | upper }}", "{{ .user.name }}"},
			),
			m{"name": "Анальгин", "date": "2026-12-23", "user": m{"name": "A & B <c>"}},
		},
		{
			"numbers",
			func(file *xlsx.File) {
				sheet := addSheet(file, "Sheet1")
				for _, key := range []string{"int", "float", "neg", "d11", "d12", "zeros", "tiny", "nil", "empty", "bool"} {
					row := addRow(sheet, key, "{{ ."+key+" }}", "{{ ."+key+" | format_number }}", "{{ ."+key+" | format_number }}")
					row.GetCell(3).SetFormat("0.00")
				}
				addRow(sheet, "round", "{{ round .float 1 }}", "{{ .float }} сум", "{{ multiply .int 2 }}")
			},
			m{
				"int": 1500000, "float": 12345.678, "neg": -12.5, "d11": "12345678901", "d12": "123456789012",
				"zeros": "0012", "tiny": 1e-7, "nil": nil, "empty": "", "bool": true,
			},
		},
		{
			"range_nested",
			oneSheet(
				[]string{"{{ range .groups }}"},
				[]string{"Группа {{ .name }}"},
				[]string{"{{ range .items }}"},
				[]string{"{{ if .big }}"},
				[]string{"", "big {{ .n }}"},
				[]string{"{{ else }}"},
				[]string{"", "small", "{{ .n }}"},
				[]string{"{{ end }}"},
				[]string{"{{ end }}"},
				[]string{"Итого {{ .name }}"},
				[]string{"{{ end }}"},
				[]string{"{{ if gt .total 1 }}"},
				[]string{"total {{ .total }}"},
				[]string{"{{ end }}"},
				[]string{"конец"},
			),
			m{"total": 2, "groups": []m{
				{"name": "A", "items": []m{{"n": 1, "big": true}, {"n": 2, "big": false}}},
				{"name": "B", "items": []m{{"n": 3, "big": true}}},
			}},
		},
		{
			"range_missing_empty",
			oneSheet(
				[]string{"{{ range .missing }}"},
				[]string{"missing", "{{ .x }}"},
				[]string{"{{ end }}"},
				[]string{"{{ range .empty }}"},
				[]string{"empty", "{{ .x }}"},
				[]string{"{{ end }}"},
				[]string{"after"},
			),
			m{"empty": []m{}},
		},
		{
			"merge_across",
			func(file *xlsx.File) {
				sheet := addSheet(file, "Sheet1")
				row := addRow(sheet, "a", "{{ .x }}", "", "", "", "", "second", "", "", "", "", "", "", "", "after")
				for _, cell := range []int{1, 2, 3, 4, 5, 6, 7} {
					row.GetCell(cell).SetStyle(boxed("thin"))
				}
				row.GetCell(1).Merge(4, 0)
				row.GetCell(6).Merge(7, 0)
				addRow(sheet, "1", "2", "3", "4", "5", "6", "7", "8")
			},
			m{"x": "merged"},
		},
		{
			"merge_down",
			func(file *xlsx.File) {
				sheet := addSheet(file, "Sheet1")
				addRow(sheet, "№", "Товар", "", "Сумма").GetCell(0).Merge(0, 1)
				addRow(sheet, "", "Имя", "Код", "UZS")
				addRow(sheet, "{{ range .items }}")
				addRow(sheet, "{{ .n }}", "{{ .name }}", "", "{{ .n }}").GetCell(1).Merge(1, 0)
				addRow(sheet, "{{ end }}")
				addRow(sheet, "Итого", "", "", "6").GetCell(0).Merge(2, 0)
			},
			m{"items": []m{{"n": 1, "name": "a"}, {"n": 2, "name": "b"}, {"n": 3, "name": "c"}}},
		},
		{
			"merges_over_empty_rows",
			func(file *xlsx.File) {
				sheet := addSheet(file, "Sheet1")
				title := addRow(sheet, "{{ .title }}")
				title.SetHeight(20)
				title.GetCell(0).Merge(3, 1)
				addRow(sheet).SetHeight(60)
				addRow(sheet, "{{ range .items }}")
				addRow(sheet, "{{ .name }}", "x").GetCell(0).Merge(0, 1)
				addRow(sheet).SetHeight(33)
				addRow(sheet, "{{ end }}")
				addRow(sheet).SetHeight(44)
				addRow(sheet, "last")
			},
			m{"title": "Отчёт", "items": []m{{"name": "a"}, {"name": "b"}}},
		},
		{
			"gaps_empty_rows",
			func(file *xlsx.File) {
				sheet := addSheet(file, "Sheet1")
				addRow(sheet)
				row := addRow(sheet, "", "x", "", "y", "", "")
				for i := range 6 {
					row.GetCell(i).SetStyle(boxed("medium"))
				}
				addRow(sheet)
				addRow(sheet, "", "").SetHeight(33)
				addRow(sheet, "z")
				addRow(sheet)
				addRow(sheet)
			},
			m{},
		},
		{"styles", buildStyles, m{"x": 1234.5}},
		{"layout", buildLayout, m{"x": "v"}},
		{
			"broken_template",
			oneSheet(
				[]string{"{{ .a", "{{ .x.y.z }}", "{{ nofunc .x }}", "{{ index .list 9 }}", "ok"},
				[]string{"{{ if nofunc .x }}"},
				[]string{"never"},
				[]string{"{{ else }}"},
				[]string{"broken condition"},
				[]string{"{{ end }}"},
				[]string{"{{ if round .n 0 }}"},
				[]string{"never"},
				[]string{"{{ end }}"},
				[]string{"last"},
			),
			m{"x": "text", "list": []int{1}, "n": 1.0},
		},
		{
			"text_edge",
			oneSheet(
				[]string{"{{ .lines }}", "{{ .spaces }}", "{{ .emoji }}", "{{ .escape }}", "{{ .xml }}", "{{ .tab }}", "{{ .control }}"},
			),
			m{
				"lines": "a\nb", "spaces": "  a  b ", "emoji": "💊 дори", "escape": "_x0041_",
				"xml": `<a href="x">&amp;</a>`, "tab": "a\tb", "control": "a\x01b",
			},
		},
	}
}

func buildStyles(file *xlsx.File) {
	sheet := addSheet(file, "Sheet1")
	row := addRow(sheet, "font", "fill", "borders", "align", "rotate", "{{ .x }}", "{{ .x | format_number }}", "none")

	font := xlsx.NewStyle()
	font.Font = xlsx.Font{Size: 14, Name: "Cambria", Color: "FF3366CC", Bold: true, Italic: true, Underline: true, Strike: true}
	font.ApplyFont = true

	fill := xlsx.NewStyle()
	fill.Fill = *xlsx.NewFill("solid", "FFFFEB9C", "FF000000")
	fill.ApplyFill = true

	borders := xlsx.NewStyle()
	borders.Border = xlsx.Border{
		Left: "thin", LeftColor: "FF112233", Right: "medium", RightColor: "FF445566",
		Top: "double", TopColor: "FF778899", Bottom: "dashed", BottomColor: "FFAABBCC",
	}
	borders.ApplyBorder = true

	align := xlsx.NewStyle()
	align.Alignment = xlsx.Alignment{Horizontal: "right", Vertical: "center", WrapText: true, Indent: 2}
	align.ApplyAlignment = true

	rotate := xlsx.NewStyle()
	rotate.Alignment = xlsx.Alignment{Horizontal: "center", Vertical: "top", TextRotation: 90, ShrinkToFit: true}
	rotate.ApplyAlignment = true

	for i, style := range []*xlsx.Style{font, fill, borders, align, rotate, fill, fill} {
		row.GetCell(i).SetStyle(style)
	}
}

func buildLayout(file *xlsx.File) {
	first := addSheet(file, "Первый")
	first.SetColWidth(1, 1, 5)
	first.SetColWidth(2, 4, 25.5)
	hidden := xlsx.NewColForRange(5, 5)
	hidden.SetWidth(12)
	isHidden := true
	hidden.Hidden = &isHidden
	first.SetColParameters(hidden)
	first.SheetViews = []xlsx.SheetView{{Pane: &xlsx.Pane{
		YSplit: 2, TopLeftCell: "A3", ActivePane: "bottomLeft", State: "frozen",
	}}}

	addRow(first, "{{ .x }}", "2", "3", "4", "5").SetHeight(42.5)
	addRow(first, "a").SetHeight(20)
	addRow(first, "b")

	second := addSheet(file, "Второй")
	second.SetColWidth(3, 3, 40)
	addRow(second, "", "", "{{ .x }}")
}

func TestGolden(t *testing.T) {
	for _, tt := range goldenCases() {
		t.Run(tt.name, func(t *testing.T) {
			generated := filepath.Join(t.TempDir(), "generated.xlsx")
			if err := Generate(buildTemplate(t, tt.build), tt.content, generated); err != nil {
				t.Fatal(err)
			}

			dump := dumpWorkbook(t, generated)
			restoreWidths(dump)

			got, err := json.MarshalIndent(dump, "", " ")
			if err != nil {
				t.Fatal(err)
			}

			golden := filepath.Join("testdata", "golden", tt.name+".json")
			if *update {
				if err := os.MkdirAll(filepath.Dir(golden), 0o755); err != nil {
					t.Fatal(err)
				}

				if err := os.WriteFile(golden, append(got, '\n'), 0o644); err != nil {
					t.Fatal(err)
				}
			}

			want, err := os.ReadFile(golden)
			if err != nil {
				t.Fatal(err)
			}

			compareLines(t, string(want), string(got)+"\n")
		})
	}
}

// restoreWidths turns widths back into the Arial 11 digits of the recorded files, where a
// column of the default width is left out. TestSheetLayoutKeepsPixelWidths checks the scaling.
func restoreWidths(dump workbookDump) {
	for _, sheet := range dump.Sheets {
		for i, column := range sheet.Columns {
			column.Width = math.Round(column.Width/widthScale*1e6) / 1e6
			sheet.Columns[i] = column

			if column == (columnDump{Width: defaultColumnWidth}) {
				delete(sheet.Columns, i)
			}
		}
	}
}

// compareLines reports the first lines that differ.
func compareLines(t *testing.T, want, got string) {
	t.Helper()

	if want == got {
		return
	}

	wantLines, gotLines := strings.Split(want, "\n"), strings.Split(got, "\n")
	for i := range min(len(wantLines), len(gotLines)) {
		if wantLines[i] != gotLines[i] {
			t.Fatalf("line %d:\nwant %s\ngot  %s\nafter:\n%s", i+1, wantLines[i], gotLines[i],
				strings.Join(gotLines[max(0, i-12):i], "\n"))
		}
	}

	t.Fatalf("want %d lines, got %d", len(wantLines), len(gotLines))
}
