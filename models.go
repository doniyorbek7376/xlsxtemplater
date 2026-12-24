package xlsxtemplater

import (
	"bytes"
	"fmt"
	"reflect"
	"strings"
	"sync"
	"text/template"

	"github.com/vensas/hypaxel/go"
)

var bufferPool = sync.Pool{
	New: func() interface{} {
		return &bytes.Buffer{}
	},
}

type NodeType int

const (
	NodeTypeSheet NodeType = iota
	NodeTypeRow
	NodeTypeCell
	NodeTypeRange
	NodeTypeCondition
)

type Node interface {
	Repr() string
}

type ParentNode interface {
	Node
	AddChild(Node)
}

type File struct {
	Sheets []*Sheet
}

type Sheet struct {
	Name  string
	Nodes []Node

	layout sheetLayout
}

func (n *Sheet) AddChild(child Node) {
	n.Nodes = append(n.Nodes, child)
}

type Row struct {
	Index   int
	Cells   []*Cell
	IsRange bool
	IsEmpty bool
	IsEnd   bool
	IsIf    bool
	IsElse  bool
	Expr    string

	height float64
}

type Cell struct {
	CellName string
	Col      int
	Raw      string

	Template *template.Template
	// key is set when the whole cell is {{ .key }}, or {{ .key | format_number }} with formatNumber.
	key          string
	formatNumber bool

	style hypaxel.Style
	// numberStyle is for a format_number value: a General cell shows it with #,##0.00.
	numberStyle    hypaxel.Style
	hMerge, vMerge int
}

// cellValue is what a cell shows: a number when isNumber, otherwise text.
type cellValue struct {
	text   string
	number float64

	isNumber bool
	// formatted tells a format_number value.
	formatted bool
}

func (c *Cell) value(content any) cellValue {
	if value, ok := c.simpleValue(content); ok {
		return value
	}

	text := c.GetValue(content)
	if number, formatted, ok := decodeNumber(text); ok {
		return cellValue{number: number, isNumber: true, formatted: formatted}
	}

	return cellValue{text: text}
}

func (c Cell) GetValue(content any) string {
	if c.Template == nil {
		return c.Raw
	}

	// Skip template execution for static content (no template delimiters)
	if !strings.Contains(c.Raw, "{{") {
		return c.Raw
	}

	buf := bufferPool.Get().(*bytes.Buffer)
	buf.Reset()
	defer bufferPool.Put(buf)

	err := c.Template.Execute(buf, content)
	if err != nil {
		return c.Raw
	}

	return buf.String()
}

// simpleValue reads a cell with a key without running its template, for the values that
// surely print the same way. It does not allocate, unlike a template.
func (c *Cell) simpleValue(content any) (cellValue, bool) {
	if c.key == "" {
		return cellValue{}, false
	}

	values, ok := content.(map[string]any)
	if !ok {
		return cellValue{}, false
	}

	value := values[c.key]
	switch value.(type) {
	case string, int, int32, int64, uint32, uint64, float64:
	default:
		if c.formatNumber {
			return cellValue{}, false
		}

		text, ok := structText(value)

		return cellValue{text: text}, ok
	}

	if number, ok := plainNumberValue(value); ok {
		if c.formatNumber {
			number = roundFormatted(number)
		}

		return cellValue{number: number, isNumber: true, formatted: c.formatNumber}, true
	}

	text, ok := value.(string)

	return cellValue{text: text}, ok
}

// structText is the String of a struct, when that is how a template prints it: fmt prefers
// Format and Error, and reports a panic.
func structText(value any) (text string, ok bool) {
	stringer, ok := value.(fmt.Stringer)
	if !ok || reflect.TypeOf(value).Kind() != reflect.Struct {
		return "", false
	}

	switch value.(type) {
	case fmt.Formatter, error:
		return "", false
	}

	defer func() {
		if recover() != nil {
			text, ok = "", false
		}
	}()

	return stringer.String(), true
}

type Range struct {
	Expr string
	Body []Node
}

func (n *Range) AddChild(child Node) {
	n.Body = append(n.Body, child)
}

type Condition struct {
	elseFound bool
	Expr      string
	Body      []Node
	Else      []Node
}

func (n *Condition) AddChild(child Node) {
	if n.elseFound {
		n.Else = append(n.Else, child)
	} else {
		n.Body = append(n.Body, child)
	}
}

func (n Sheet) Type() NodeType {
	return NodeTypeSheet
}

func (n Sheet) Repr() string {
	var sb strings.Builder

	sb.WriteString("Sheet " + n.Name + "\n")
	for _, child := range n.Nodes {
		childRepr := child.Repr()
		for line := range strings.SplitSeq(childRepr, "\n") {
			sb.WriteString("----" + line)
			sb.WriteString("\n")
		}
	}

	return sb.String()
}

func (n Row) Type() NodeType {
	return NodeTypeRow
}

func (n Row) Repr() string {
	var sb strings.Builder

	sb.WriteString("Row " + fmt.Sprint(n.Index) + "\n")

	for _, cell := range n.Cells {
		sb.WriteString("----" + cell.Repr() + "\n")
	}

	return sb.String()
}

func (n Cell) Type() NodeType {
	return NodeTypeCell
}

func (n Cell) Repr() string {
	return "Cell " + n.CellName + " " + n.Raw + " " + fmt.Sprint(n.Template)
}

func (n Range) Type() NodeType {
	return NodeTypeRange
}

func (n Range) Repr() string {
	var sb strings.Builder
	sb.WriteString("Range " + n.Expr + "\n")

	for _, child := range n.Body {
		childRepr := child.Repr()
		for line := range strings.SplitSeq(childRepr, "\n") {
			sb.WriteString("----" + line)
			sb.WriteString("\n")
		}
	}

	return sb.String()
}

func (n Condition) Type() NodeType {
	return NodeTypeCondition
}

func (n Condition) Repr() string {
	var sb strings.Builder
	sb.WriteString("If " + n.Expr + "\n")
	sb.WriteString("Then\n")

	for _, child := range n.Body {
		childRepr := child.Repr()
		for line := range strings.SplitSeq(childRepr, "\n") {
			sb.WriteString("----" + line)
			sb.WriteString("\n")
		}
	}

	if n.elseFound || len(n.Else) > 0 {
		sb.WriteString("ELSE\n")
	}

	for _, child := range n.Else {
		childRepr := child.Repr()
		for line := range strings.SplitSeq(childRepr, "\n") {
			sb.WriteString("----" + line)
			sb.WriteString("\n")
		}
	}

	return sb.String()
}
