package xlsxtemplater

import (
	"fmt"
	"regexp"
	"strconv"
	"strings"
	"text/template"

	"codeberg.org/tealeg/xlsx/v4"
)

var (
	rangeRgx = regexp.MustCompile(`\{\{\s*range\s+(.+)\s*\}\}`)
	ifRgx    = regexp.MustCompile(`\{\{\s*if\s+(.+)\s*\}\}`)
	endRgx   = regexp.MustCompile(`\{\{\s*end\s*\}\}`)
	elseRgx  = regexp.MustCompile(`\{\{\s*else\s*\}\}`)
)

func parse(file *xlsx.File, templateFunctions template.FuncMap) (*File, error) {
	sheetNodes := []*Sheet{}
	for _, sheet := range file.Sheets {
		sheetNode, err := parseSheet(sheet, templateFunctions)
		if err != nil {
			return nil, err
		}

		sheetNodes = append(sheetNodes, sheetNode)
	}

	return &File{Sheets: sheetNodes}, nil
}

func parseSheet(sheet *xlsx.Sheet, templateFunctions template.FuncMap) (*Sheet, error) {
	layout, err := newSheetLayout(sheet)
	if err != nil {
		return nil, fmt.Errorf("sheet %q, %w", sheet.Name, err)
	}

	sheetNode := &Sheet{Name: sheet.Name, layout: layout}
	parentStack := []ParentNode{sheetNode}

	emptyRows := []*Row{}

	rowIndex := 0
	err = sheet.ForEachRow(func(row *xlsx.Row) error {
		rowIndex++

		rowNode, err := parseRow(row, rowIndex, templateFunctions)
		if err != nil {
			return fmt.Errorf("sheet %q, %w", sheet.Name, err)
		}

		if rowNode.IsEmpty {
			emptyRows = append(emptyRows, rowNode)

			return nil
		}

		currentParent := lastParent(parentStack)

		for _, emptyRow := range emptyRows {
			currentParent.AddChild(emptyRow)
		}

		emptyRows = emptyRows[:0]

		if rowNode.IsRange {
			rangeNode := &Range{
				Expr: rowNode.Expr,
			}

			currentParent.AddChild(rangeNode)

			parentStack = append(parentStack, rangeNode)

			return nil
		}

		if rowNode.IsIf {
			conditionNode := &Condition{
				Expr: rowNode.Expr,
			}

			currentParent.AddChild(conditionNode)

			parentStack = append(parentStack, conditionNode)

			return nil
		}

		if rowNode.IsElse {
			if currentParent, ok := currentParent.(*Condition); ok {
				currentParent.elseFound = true
			}

			return nil

		}

		if rowNode.IsEnd {
			for _, emptyRow := range emptyRows {
				currentParent.AddChild(emptyRow)
			}

			emptyRows = emptyRows[:0]
			parentStack = parentStack[:len(parentStack)-1]

			return nil
		}

		currentParent.AddChild(rowNode)

		return nil
	})
	if err != nil {
		return nil, err
	}

	return sheetNode, nil
}

var escapeRgx = regexp.MustCompile(`_x[0-9A-Fa-f]{4}_`)

// unescapeText decodes the _xHHHH_ form in which xlsx stores some characters, such as a
// carriage return. tealeg/xlsx leaves it as it is, and hypaxel writes any text literally.
func unescapeText(text string) string {
	return escapeRgx.ReplaceAllStringFunc(text, func(escape string) string {
		code, err := strconv.ParseUint(escape[2:6], 16, 16)
		if err != nil {
			return escape
		}

		return string(rune(code))
	})
}

func parseRow(row *xlsx.Row, rowIndex int, templateFunctions template.FuncMap) (*Row, error) {
	rowNode := &Row{
		Index:  rowIndex,
		height: rowHeight(row.GetHeight()),
	}

	if expr, ok := getRangeExpr(row); ok {
		rowNode.Expr = expr
		rowNode.IsRange = true

		return rowNode, nil
	}

	if expr, ok := getIfExpr(row); ok {
		rowNode.Expr = expr
		rowNode.IsIf = true

		return rowNode, nil
	}

	if isElse(row) {
		rowNode.IsElse = true

		return rowNode, nil
	}

	if isEnd(row) {
		rowNode.IsEnd = true

		return rowNode, nil
	}

	columnIndex := 1
	emptyCells := []*Cell{}
	sheetColumn := 0
	err := row.ForEachCell(func(cell *xlsx.Cell) error {
		cellName := getCellName(columnIndex, rowIndex)
		text := unescapeText(cell.Value)

		cellNode := &Cell{
			CellName: cellName,
			Col:      columnIndex,
			Raw:      text,
			hMerge:   cell.HMerge,
			vMerge:   cell.VMerge,
		}

		// columnIndex runs ahead of the sheet after a merge, so errors count on their own
		sheetColumn++
		if err := cellNode.prepareStyles(cell); err != nil {
			return fmt.Errorf("cell %s: %w", getCellName(sheetColumn, rowIndex), err)
		}

		if strings.Contains(text, "{{") {
			tmpl, err := template.New(cellName).
				Funcs(templateFunctions).
				Funcs(numberFunctions).
				Parse(text)
			if err != nil {
				println("warning: cannot parse template: " + cellName + " " + err.Error())
			} else {
				key, formatNumber := simpleKey(tmpl)
				if !formatNumber || isBuiltinFormatNumber(templateFunctions) {
					cellNode.key, cellNode.formatNumber = key, formatNumber
				}
				markNumberCell(tmpl)
			}

			cellNode.Template = tmpl
		}

		if cell.Value != "" {
			for _, emptyCell := range emptyCells {
				rowNode.Cells = append(rowNode.Cells, emptyCell)
			}
			emptyCells = emptyCells[:0]

			rowNode.Cells = append(rowNode.Cells, cellNode)
		} else {
			emptyCells = append(emptyCells, cellNode)
		}

		columnIndex += 1 + cell.HMerge
		return nil
	})
	if err != nil {
		return nil, err
	}

	if len(rowNode.Cells) == 0 {
		rowNode.IsEmpty = true
	}

	return rowNode, nil
}

// prepareStyles keeps what rendering needs from the template cell.
func (c *Cell) prepareStyles(cell *xlsx.Cell) error {
	if cell.Hyperlink != (xlsx.Hyperlink{}) {
		return fmt.Errorf("%w: hyperlink", ErrUnsupportedFormat)
	}

	style, err := convertStyle(cell.GetStyle(), cell.NumFmt)
	if err != nil {
		return err
	}

	c.style, c.numberStyle = style, style
	if isGeneral(cell.NumFmt) {
		c.numberStyle.NumberFormat = formatNumberNumFmt
	}

	return nil
}

func lastParent(stack []ParentNode) ParentNode {
	if len(stack) == 0 {
		return nil
	}

	return stack[len(stack)-1]
}

func getRangeExpr(row *xlsx.Row) (string, bool) {
	out := ""
	row.ForEachCell(func(cell *xlsx.Cell) error {
		value := cell.Value

		ok := rangeRgx.MatchString(value)
		if ok {
			out = rangeRgx.FindStringSubmatch(value)[1]
		}

		return nil
	})

	return out, out != ""
}

func getIfExpr(row *xlsx.Row) (string, bool) {
	out := ""
	row.ForEachCell(func(cell *xlsx.Cell) error {
		value := cell.Value

		ok := ifRgx.MatchString(value)
		if ok {
			out = ifRgx.FindStringSubmatch(value)[1]
		}

		return nil
	})

	return out, out != ""
}

func isEnd(row *xlsx.Row) bool {
	out := false
	row.ForEachCell(func(cell *xlsx.Cell) error {
		ok := endRgx.MatchString(cell.Value)
		if ok {
			out = ok
		}

		return nil
	})

	return out
}

func isElse(row *xlsx.Row) bool {
	out := false
	row.ForEachCell(func(cell *xlsx.Cell) error {
		ok := elseRgx.MatchString(cell.Value)
		if ok {
			out = ok
		}

		return nil
	})

	return out
}

func getCellName(column, row int) string {
	colName := ""
	for column > 0 {
		column--

		colName = string([]rune{'A' + rune(column%26)}) + colName
		column /= 26
	}

	return fmt.Sprintf("%s%d", colName, row)
}
