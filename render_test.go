package xlsxtemplater

import (
	"bytes"
	"errors"
	"fmt"
	"io"
	"iter"
	"maps"
	"math"
	"os"
	"path/filepath"
	"reflect"
	"slices"
	"strings"
	"sync"
	"testing"
	"text/template"
	"time"

	"codeberg.org/tealeg/xlsx/v4"
	"github.com/vensas/hypaxel/go"
)

func TestRenderToMatchesRender(t *testing.T) {
	for _, tt := range goldenCases() {
		t.Run(tt.name, func(t *testing.T) {
			tmpl, err := ParseTemplate(buildTemplate(t, tt.build))
			if err != nil {
				t.Fatal(err)
			}

			dir := t.TempDir()
			rendered, streamed := filepath.Join(dir, "rendered.xlsx"), filepath.Join(dir, "streamed.xlsx")

			if err := tmpl.Render(tt.content, rendered); err != nil {
				t.Fatal(err)
			}

			var buf bytes.Buffer
			if err := tmpl.RenderTo(tt.content, &buf); err != nil {
				t.Fatal(err)
			}

			if err := os.WriteFile(streamed, buf.Bytes(), 0o644); err != nil {
				t.Fatal(err)
			}

			if !reflect.DeepEqual(dumpWorkbook(t, rendered), dumpWorkbook(t, streamed)) {
				t.Error("RenderTo and Render differ")
			}
		})
	}
}

func TestParseUnsupportedFormat(t *testing.T) {
	tests := []struct {
		name, ref string
		change    func(*xlsx.Sheet)
	}{
		{"pattern fill", "C2", func(sheet *xlsx.Sheet) {
			style := xlsx.NewStyle()
			style.Fill = *xlsx.NewFill("lightGray", "FF000000", "FFFFFFFF")
			style.ApplyFill = true
			addRow(sheet, "a", "b", "c").GetCell(2).SetStyle(style)
		}},
		{"hyperlink", "B2", func(sheet *xlsx.Sheet) {
			addRow(sheet, "a", "b").GetCell(1).SetHyperlink("https://example.com", "link", "")
		}},
	}

	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			_, err := ParseTemplate(buildTemplate(t, func(file *xlsx.File) {
				sheet := addSheet(file, "Отчёт")
				addRow(sheet, "header")
				tt.change(sheet)
			}))
			if !errors.Is(err, ErrUnsupportedFormat) {
				t.Fatalf("err = %v; want ErrUnsupportedFormat", err)
			}

			for _, part := range []string{"Отчёт", tt.ref} {
				if !strings.Contains(err.Error(), part) {
					t.Errorf("%q does not name %s", err, part)
				}
			}
		})
	}
}

// v0.0.12 kept the carriage return, which Excel does not show; the line break is what matters.
func TestCarriageReturnBecomesLineBreak(t *testing.T) {
	generated := filepath.Join(t.TempDir(), "generated.xlsx")
	if err := Generate(buildTemplate(t, oneSheet([]string{"{{ .a }}"})), map[string]any{"a": "a\r\nb"}, generated); err != nil {
		t.Fatal(err)
	}

	if got := dumpWorkbook(t, generated).Sheets[0].Cells[0].Value; got != "a\nb" {
		t.Errorf("got %q; want %q", got, "a\nb")
	}
}

// longText is over Excel's limit for one cell, so writing it fails.
func longText() map[string]any {
	return map[string]any{"a": strings.Repeat("x", hypaxel.MaxCellLength+1)}
}

func TestRenderFailureKeepsOldFile(t *testing.T) {
	tmpl, err := ParseTemplate(buildTemplate(t, oneSheet([]string{"{{ .a }}"})))
	if err != nil {
		t.Fatal(err)
	}

	dir := t.TempDir()
	saveAs := filepath.Join(dir, "report.xlsx")
	if err := os.WriteFile(saveAs, []byte("old"), 0o644); err != nil {
		t.Fatal(err)
	}

	if err := tmpl.Render(longText(), saveAs); !errors.Is(err, hypaxel.ErrTextTooLong) {
		t.Fatalf("err = %v; want ErrTextTooLong", err)
	}

	if got, _ := os.ReadFile(saveAs); string(got) != "old" {
		t.Errorf("the old file now holds %d other bytes", len(got))
	}

	if entries, _ := os.ReadDir(dir); len(entries) != 1 {
		t.Errorf("%d files left; want 1", len(entries))
	}
}

func TestRenderFailureLeavesNothing(t *testing.T) {
	tmpl, err := ParseTemplate(buildTemplate(t, oneSheet([]string{"{{ .a }}"})))
	if err != nil {
		t.Fatal(err)
	}

	dir := t.TempDir()
	if err := tmpl.Render(longText(), filepath.Join(dir, "report.xlsx")); err == nil {
		t.Fatal("no error")
	}

	if entries, _ := os.ReadDir(dir); len(entries) != 0 {
		t.Errorf("%d files left; want none", len(entries))
	}
}

func TestRenderReplacesOldFile(t *testing.T) {
	tmpl, err := ParseTemplate(buildTemplate(t, oneSheet([]string{"{{ .a }}"})))
	if err != nil {
		t.Fatal(err)
	}

	saveAs := filepath.Join(t.TempDir(), "report.xlsx")
	if err := os.WriteFile(saveAs, []byte("old"), 0o644); err != nil {
		t.Fatal(err)
	}

	if err := tmpl.Render(map[string]any{"a": "new"}, saveAs); err != nil {
		t.Fatal(err)
	}

	if got := dumpWorkbook(t, saveAs).Sheets[0].Cells[0].Value; got != "new" {
		t.Errorf("got %q; want %q", got, "new")
	}

	info, err := os.Stat(saveAs)
	if err != nil {
		t.Fatal(err)
	}

	if info.Mode().Perm() != 0o644 {
		t.Errorf("mode = %v; want 0644", info.Mode().Perm())
	}
}

type failingWriter struct{ left int }

var errDiskFull = errors.New("disk full")

func (w *failingWriter) Write(p []byte) (int, error) {
	if len(p) > w.left {
		return 0, errDiskFull
	}
	w.left -= len(p)

	return len(p), nil
}

func TestRenderToWriterError(t *testing.T) {
	tmpl, err := ParseTemplate(buildTemplate(t, oneSheet([]string{"{{ .a }}"})))
	if err != nil {
		t.Fatal(err)
	}

	if err := tmpl.RenderTo(map[string]any{"a": "x"}, &failingWriter{left: 1024}); !errors.Is(err, errDiskFull) {
		t.Errorf("err = %v; want the writer's error", err)
	}
}

func TestRenderConcurrent(t *testing.T) {
	path := buildTemplate(t, func(file *xlsx.File) {
		sheet := addSheet(file, "Sheet1")
		addRow(sheet, "{{ range .items }}")
		addRow(sheet, "{{ .n }}", "{{ .name }}", "", "{{ .n | format_number }}").GetCell(1).Merge(1, 0)
		addRow(sheet, "{{ end }}")
		addRow(sheet, "{{ if .last }}")
		addRow(sheet, "last")
		addRow(sheet, "{{ end }}")
	})

	shared, err := ParseTemplate(path)
	if err != nil {
		t.Fatal(err)
	}

	dir := t.TempDir()

	var wg sync.WaitGroup
	for i := range 8 {
		content := map[string]any{"last": i%2 == 0}
		items := []map[string]any{}
		for n := range 50 + i {
			items = append(items, map[string]any{"n": n * i, "name": fmt.Sprintf("worker %d", i)})
		}
		content["items"] = items

		wg.Go(func() {
			own, common := filepath.Join(dir, fmt.Sprintf("own%d.xlsx", i)), filepath.Join(dir, fmt.Sprintf("shared%d.xlsx", i))
			if err := Generate(path, content, own); err != nil {
				t.Error(err)
				return
			}

			if err := shared.Render(content, common); err != nil {
				t.Error(err)
			}
		})
	}
	wg.Wait()

	for i := range 8 {
		own := dumpWorkbook(t, filepath.Join(dir, fmt.Sprintf("own%d.xlsx", i)))
		common := dumpWorkbook(t, filepath.Join(dir, fmt.Sprintf("shared%d.xlsx", i)))
		if !reflect.DeepEqual(own, common) {
			t.Errorf("render %d differs from its own Generate", i)
		}
	}
}

type stringer struct{}

func (stringer) String() string { return "12" }

type named string

// wrapped is text that must not become a number.
type wrapped struct{ s string }

func (w wrapped) String() string { return w.s }

type pointerStringer struct{ s string }

func (p *pointerStringer) String() string { return p.s }

type stringerError struct{ wrapped }

func (stringerError) Error() string { return "as an error" }

type stringerFormatter struct{ wrapped }

func (stringerFormatter) Format(state fmt.State, _ rune) {
	_, _ = io.WriteString(state, "as formatted")
}

type panicking struct{}

func (panicking) String() string { panic("no text") }

func TestSimpleCellMatchesTemplate(t *testing.T) {
	content := map[string]any{
		"text": "abc", "number": "1234", "decimal": "-12.555", "long": "123456789012", "eleven": "1234567890.1",
		"zeros": "0012", "dash": "-", "dot": "1.", "zero": 0, "int": 7, "int64": int64(-3), "uint": uint32(9),
		"float": 1.255, "tiny": 1e-07, "big": 1e21, "negzero": math.Copysign(0, -1), "empty": "", "nil": nil, "bool": true,
		"stringer": stringer{}, "struct": struct{ A int }{1}, "slice": []int{1}, "named": named("5"), "html": "<b>&",
		"nan": math.NaN(), "inf": math.Inf(1), "error": errDiskFull, "formatted": formattedNumber(5.5), "int8": int8(4),
		"wrapped": wrapped{"0042"}, "wrapped_number": wrapped{"42"}, "wrapped_empty": wrapped{}, "pointer": &wrapped{"p"},
		"nil_pointer": (*wrapped)(nil), "pointer_stringer": &pointerStringer{"p"}, "unaddressable": pointerStringer{"p"},
		"stringer_error": stringerError{wrapped{"s"}}, "formatter": stringerFormatter{wrapped{"s"}}, "panicking": panicking{},
		"time": time.Date(2026, 12, 24, 10, 0, 0, 0, time.UTC),
	}

	keys := []string{"missing"}
	for key := range content {
		keys = append(keys, key)
	}

	for _, key := range keys {
		for _, raw := range []string{"{{ ." + key + " }}", "{{ ." + key + " | format_number }}"} {
			simple := parseCell(t, raw, nil)
			if simple.key != key {
				t.Fatalf("%s: key = %q; the shortcut is off", raw, simple.key)
			}

			full := *simple
			full.key = ""

			if got, want := simple.value(content), full.value(content); got != want {
				t.Errorf("%s: %+v; the template gives %+v", raw, got, want)
			}
		}
	}
}

func TestSimpleCellKey(t *testing.T) {
	for raw, want := range map[string]string{
		"{{ .a }}": "a", "{{.a}}": "a", "{{ .a_1 }}": "a_1", "{{ .a.b }}": "", "{{ .a | upper }}": "", "x {{ .a }}": "",
		"{{ .a }} ": "", "{{ . }}": "", "{{ $.a }}": "", "text": "",
		"{{ .a | format_number }}": "a", "{{ .a  | format_number}}": "a", "{{ .a | format_number }}%": "",
		"{{ .a | format_number | upper }}": "", "{{ .a.b | format_number }}": "", "{{ format_number .a }}": "",
	} {
		if got := parseCell(t, raw, nil).key; got != want {
			t.Errorf("%q: key = %q; want %q", raw, got, want)
		}
	}
}

// A caller's own format_number must run, not the shortcut for the built-in one.
func TestCustomFormatNumber(t *testing.T) {
	cell := parseCell(t, "{{ .a | format_number }}", &Options{CustomFuncMap: template.FuncMap{
		"format_number": func(any) string { return "custom" },
	}})

	if got := cell.value(map[string]any{"a": 5}); got.text != "custom" {
		t.Errorf("value = %+v; want custom", got)
	}
}

// Memory must not grow with the number of rows, so a row of simple cells allocates nothing.
func TestRowsDoNotAllocate(t *testing.T) {
	const rows = 2000

	tmpl, err := ParseTemplate(buildTemplate(t, oneSheet(
		[]string{"{{ range .items }}"},
		[]string{"{{ .text }}", "{{ .decimal }}", "{{ .count }}", "{{ .sum | format_number }}", "{{ .code }}", "static"},
		[]string{"{{ end }}"},
	)))
	if err != nil {
		t.Fatal(err)
	}

	items := make([]map[string]any, rows)
	for i := range items {
		items[i] = map[string]any{"text": "Значение", "decimal": "12.5", "count": 1000 + i, "sum": float64(i) + 0.255, "code": wrapped{"0042"}}
	}
	content := map[string]any{"items": items}

	allocs := testing.AllocsPerRun(3, func() {
		if err := tmpl.RenderTo(content, io.Discard); err != nil {
			t.Fatal(err)
		}
	})

	// the race detector makes pools drop items at random, which costs about 0.5
	if perRow := allocs / rows; perRow >= 1 {
		t.Errorf("%.2f allocations per row; want none", perRow)
	}
}

func parseCell(t *testing.T, raw string, options *Options) *Cell {
	t.Helper()

	tmpl, err := ParseTemplateWithOptions(buildTemplate(t, oneSheet([]string{raw})), options)
	if err != nil {
		t.Fatal(err)
	}

	return tmpl.parsedFile.Sheets[0].Nodes[0].(*Row).Cells[0]
}

// Excel stores a carriage return as _x000D_ and a typed _x0041_ as _x005F_x0041_.
func TestTemplateTextEscapes(t *testing.T) {
	for raw, want := range map[string]string{
		"Name_x000D_\nline 2": "Name\nline 2", "a_x0009_b": "a\tb", "_x005F_x0041_": "_x0041_", "a_x00_b": "a_x00_b",
		"{{ .v }}_x0021_": "v!",
	} {
		generated := filepath.Join(t.TempDir(), "generated.xlsx")
		if err := Generate(buildTemplate(t, oneSheet([]string{raw})), map[string]any{"v": "v"}, generated); err != nil {
			t.Fatal(err)
		}

		if got := inlineTexts(t, generated, 0)["A1"]; got != want {
			t.Errorf("%q: %q; want %q", raw, got, want)
		}
	}
}

func TestRenderPanicLeavesNothing(t *testing.T) {
	tmpl, err := ParseTemplate(buildTemplate(t, oneSheet([]string{"{{ range .items }}"}, []string{"x"}, []string{"{{ end }}"})))
	if err != nil {
		t.Fatal(err)
	}

	dir := t.TempDir()
	func() {
		defer func() {
			if recover() == nil {
				t.Fatal("no panic; the test needs another input")
			}
		}()

		_ = tmpl.Render(map[int]int{1: 1}, filepath.Join(dir, "generated.xlsx"))
	}()

	if entries, _ := os.ReadDir(dir); len(entries) != 0 {
		t.Errorf("left behind: %v", entries)
	}
}

// A range also goes through an iterator, so the caller need not hold all rows.
func TestRangeIterator(t *testing.T) {
	template := buildTemplate(t, oneSheet(
		[]string{"{{ range .items }}"}, []string{"{{ .name }}", "{{ .sum | format_number }}"}, []string{"{{ end }}"}, []string{"end"},
	))
	rows := []map[string]any{{"name": "a", "sum": 1.5}, {"name": "b", "sum": 2}}

	want := filepath.Join(t.TempDir(), "want.xlsx")
	if err := Generate(template, map[string]any{"items": rows}, want); err != nil {
		t.Fatal(err)
	}

	type namedSeq iter.Seq[map[string]any]

	for name, items := range map[string]any{
		"Seq":       slices.Values(rows),
		"named Seq": namedSeq(slices.Values(rows)),
		"Seq2 with an error": iter.Seq2[map[string]any, error](func(yield func(map[string]any, error) bool) {
			for _, row := range rows {
				if !yield(row, nil) {
					return
				}
			}
		}),
	} {
		t.Run(name, func(t *testing.T) {
			got := filepath.Join(t.TempDir(), "got.xlsx")
			if err := Generate(template, map[string]any{"items": items}, got); err != nil {
				t.Fatal(err)
			}

			if got, want := inlineTexts(t, got, 0), inlineTexts(t, want, 0); !maps.Equal(got, want) {
				t.Errorf("%v; want %v", got, want)
			}
		})
	}
}

func TestRangeIteratorNil(t *testing.T) {
	template := buildTemplate(t, oneSheet([]string{"{{ range .items }}"}, []string{"row"}, []string{"{{ end }}"}, []string{"end"}))
	generated := filepath.Join(t.TempDir(), "generated.xlsx")

	if err := Generate(template, map[string]any{"items": iter.Seq[any](nil)}, generated); err != nil {
		t.Fatal(err)
	}

	if got, want := inlineTexts(t, generated, 0), map[string]string{"A1": "end"}; !maps.Equal(got, want) {
		t.Errorf("%v; want %v", got, want)
	}
}

// An error of the iterator is the error of the render, which then leaves no file.
func TestRangeIteratorError(t *testing.T) {
	template := buildTemplate(t, oneSheet([]string{"{{ range .items }}"}, []string{"{{ .name }}"}, []string{"{{ end }}"}))
	failure := errors.New("connection lost")
	dir := t.TempDir()

	stopped := false
	items := iter.Seq2[map[string]any, error](func(yield func(map[string]any, error) bool) {
		if yield(map[string]any{"name": "a"}, nil) {
			stopped = !yield(nil, failure)
		}
	})

	err := Generate(template, map[string]any{"items": items}, filepath.Join(dir, "generated.xlsx"))
	if !errors.Is(err, failure) {
		t.Fatalf("error %v; want %v", err, failure)
	}

	if !stopped {
		t.Error("the iterator was not stopped after its error")
	}

	if left, _ := os.ReadDir(dir); len(left) > 0 {
		t.Errorf("left behind: %v", left)
	}
}
