# xlsxtemplater

Generate Excel (.xlsx) files from templates using Go's `text/template` syntax.

## Installation

```bash
go get github.com/doniyorbek7376/xlsxtemplater
```

Requires Go 1.27 or later.

## Usage

```go
err := xlsxtemplater.Generate("template.xlsx", data, "output.xlsx")
```

### Example

```go
content := map[string]any{
    "order": map[string]any{
        "number": "121231",
    },
    "items": []map[string]any{
        {
            "name":     "Foo",
            "price":    1000.25,
            "quantity": 10,
        },
        {
            "name":     "Bar",
            "price":    200.00,
            "quantity": 121.01,
        },
    },
}

err := xlsxtemplater.Generate("template.xlsx", content, "generated.xlsx")
```

### Large exports

Rows are written to the output one by one, so memory does not grow with their number. A parsed
`Template` can be shared between goroutines, and `RenderTo` writes to any `io.Writer`:

```go
tmpl, err := xlsxtemplater.ParseTemplate("template.xlsx")
if err != nil {
    return err
}

err = tmpl.RenderTo(content, w)
```

`range` also goes through an iterator, so the rows can be loaded while they are written instead of
all at once. An error from an `iter.Seq2[T, error]` stops the render, which returns it:

```go
content := map[string]any{
    "items": iter.Seq2[map[string]any, error](func(yield func(map[string]any, error) bool) {
        for rows.Next() {
            item, err := scan(rows)
            if !yield(item, err) || err != nil {
                return
            }
        }
    }),
}
```

A template with two ranges over one iterator runs it twice.

After an error from `RenderTo`, discard what was written. `Render` and `Generate` leave no file
behind and keep an existing one.

### Limits

- `ParseTemplate` returns `ErrUnsupportedFormat`, naming the cell, for hyperlinks, pattern fills other
  than solid, and colours that cannot be read.
- A text longer than 32,767 characters, Excel's limit for a cell, is an error.
- Formulas, rich text, page setup and images of the template are not carried over.

## Template Syntax

Use Go's `text/template` syntax directly in Excel cells:

| Syntax | Description |
|--------|-------------|
| `{{.Field}}` | Access field |
| `{{.Nested.Field}}` | Nested field access |
| `{{range .Items}}...{{end}}` | Loop over a slice or an iterator |
| `{{if .Condition}}...{{end}}` | Conditional |
| `{{if .Condition}}...{{else}}...{{end}}` | If-else |

### Rows as Directives

The `{{range}}`, `{{if}}`, `{{else}}`, and `{{end}}` directives are placed in a single cell in a row. The entire row becomes the directive and is not rendered directly.

## Template Functions

| Function | Description | Example |
|----------|-------------|---------|
| `upper` | Uppercase string | `{{upper .Name}}` |
| `lower` | Lowercase string | `{{lower .Name}}` |
| `title` | Title case | `{{title .Name}}` |
| `round` | Round number | `{{round .Price 2}}` |
| `multiply` | Multiply numbers | `{{multiply .Price .Quantity}}` |
| `format_date` | Reformat date | `{{format_date .Date "2006-01-02" "02.01.2006"}}` |
| `to_number` | Convert to number | `{{to_number .Value}}` |
| `format_number` | Number cell with `#,##0.00` (see Numbers) | `{{format_number 33928.57}}` → numeric `33928.57` |

## Numbers

A cell whose whole content is a single action is written as a numeric cell when
the pipeline's final value is a number; otherwise it is text, as before. Text
around the action (`Total: {{.Sum}}`) always gives a text cell.

A number is a Go number (any int, uint or float kind, named types included), or
a decimal string without leading zeros of at most 11 digits (`"1234"`,
`"-12.5"`). `"0012"`, barcodes and other long digit strings stay text. The cell
keeps its own number format.

`format_number` returns a number, rounded to 2 decimals, that prints as
`"33 928,57"`; a cell holding only it gets `#,##0.00` when its number format is
General. A value that is not a number is returned as text.

## Custom Functions

Pass custom template functions via options:

```go
xlsxtemplater.GenerateWithOptions("template.xlsx", data, "output.xlsx", &xlsxtemplater.Options{
    CustomFuncMap: template.FuncMap{
        "myfunc": func(s string) string { return "custom: " + s },
    },
})
```

## License

MIT