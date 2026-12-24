package xlsxtemplater

import (
	"bytes"
	"fmt"
	"strings"
	"sync"
	"text/template"

	"github.com/vensas/hypaxel/go"
)

// sheetWriter renders the nodes of one sheet. It only reads them: a parsed template is
// shared by concurrent renders.
type sheetWriter struct {
	writer *hypaxel.Writer
	sheet  *hypaxel.Sheet
	styles map[*Cell]cellStyleIDs
	funcs  template.FuncMap
	// mergedTo is the last row covered by a merge so far.
	mergedTo int
}

// cellStyleIDs are a cell's styles registered with the writer.
type cellStyleIDs struct {
	style, numberStyle hypaxel.StyleID
}

func (f *File) render(writer *hypaxel.Writer, content any, funcs template.FuncMap) error {
	for _, node := range f.Sheets {
		sheet, err := writer.AddSheetOptions(node.Name, node.layout.options(writer))
		if err != nil {
			return err
		}

		s := &sheetWriter{writer: writer, sheet: sheet, styles: map[*Cell]cellStyleIDs{}, funcs: funcs}
		if err := s.writeAll(node.Nodes, content); err != nil {
			return err
		}
	}

	return nil
}

func (s *sheetWriter) writeAll(nodes []Node, content any) error {
	for _, node := range nodes {
		if err := s.write(node, content); err != nil {
			return err
		}
	}

	return nil
}

func (s *sheetWriter) write(node Node, content any) error {
	switch node := node.(type) {
	case *Row:
		return s.writeRow(node, content)
	case *Range:
		return s.writeRange(node, content)
	case *Condition:
		if checkCondition(node.Expr, content, s.funcs) {
			return s.writeAll(node.Body, content)
		}

		return s.writeAll(node.Else, content)
	}

	return nil
}

// writeRange is apart from write, where its loop would cost every row an allocation.
func (s *sheetWriter) writeRange(node *Range, content any) error {
	for item, err := range rangeItems(content, node.Expr) {
		if err != nil {
			return err
		}

		if err := s.writeAll(node.Body, item); err != nil {
			return err
		}
	}

	return nil
}

var (
	conditionCache = make(map[string]*template.Template)
	conditionMu    sync.Mutex
)

func checkCondition(expr string, content any, templateFunctions template.FuncMap) bool {
	checkerTemplate := fmt.Sprintf("{{ %s }}", expr)

	conditionMu.Lock()
	tmpl, ok := conditionCache[checkerTemplate]
	if !ok {
		tmpl, _ = template.New("checker").
			Funcs(templateFunctions).
			Parse(checkerTemplate)
		conditionCache[checkerTemplate] = tmpl
	}
	conditionMu.Unlock()

	if tmpl == nil {
		return false
	}

	buf := bytes.NewBuffer(nil)

	_ = tmpl.Execute(buf, content)

	return buf.String() == "true"
}

func (s *sheetWriter) writeRow(row *Row, content any) error {
	if len(row.Cells) == 0 && s.sheet.Row() >= s.mergedTo {
		// as in v0.0.12, the output has no such row, so a height set on it does not apply
		s.sheet.SkipRows(1)

		return nil
	}

	if err := s.sheet.BeginRow(hypaxel.RowOptions{Height: row.height}); err != nil {
		return err
	}

	// columnIndex counts like the parser: it runs ahead of the sheet after a merge
	columnIndex := 1
	for _, cell := range row.Cells {
		for ; cell.Col > columnIndex; columnIndex++ {
			s.sheet.SkipCells(1)
		}

		s.writeCell(cell, content)

		if cell.hMerge > 0 || cell.vMerge > 0 {
			line, column := s.sheet.Row(), s.sheet.Column()
			s.mergedTo = max(s.mergedTo, line+cell.vMerge)
			if err := s.sheet.MergeCells(line, column, line+cell.vMerge, column+cell.hMerge); err != nil {
				return err
			}
		}

		columnIndex += 1 + cell.hMerge
	}

	return s.sheet.EndRow()
}

func (s *sheetWriter) writeCell(cell *Cell, content any) {
	ids, ok := s.styles[cell]
	if !ok {
		ids = cellStyleIDs{style: s.writer.AddStyle(cell.style), numberStyle: s.writer.AddStyle(cell.numberStyle)}
		s.styles[cell] = ids
	}

	switch value := cell.value(content); {
	case !value.isNumber:
		// also for an empty value: an empty text cell keeps the text to its left from running over it
		s.sheet.WriteString(replaceControls(value.text), ids.style)
	case value.formatted:
		s.sheet.WriteFloat(value.number, ids.numberStyle)
	default:
		s.sheet.WriteFloat(value.number, ids.style)
	}
}

// replaceControls shows characters that XML cannot hold as U+FFFD.
func replaceControls(text string) string {
	if strings.IndexFunc(text, isControl) < 0 {
		return text
	}

	return strings.Map(func(r rune) rune {
		if isControl(r) {
			return '\uFFFD'
		}

		return r
	}, text)
}

func isControl(r rune) bool {
	return r < ' ' && r != '\t' && r != '\n' && r != '\r' || r == '\uFFFE' || r == '\uFFFF'
}
