package xlsxtemplater

import (
	"io"
	"os"
	"path/filepath"
	"strings"
	"text/template"

	"github.com/vensas/hypaxel/go"
)

// Template is a parsed tree from given xlsx file.
type Template struct {
	parsedFile        *File
	templateFunctions template.FuncMap
}

func (t Template) String() string {
	var sb strings.Builder

	for _, sheet := range t.parsedFile.Sheets {
		sb.WriteString(sheet.Repr())
		sb.WriteRune('\n')
	}

	return sb.String()
}

// Render generates xlsx file from the content and saves to the disk.
func (t Template) Render(content any, saveAs string) error {
	// a temporary file, so a failed render leaves neither a broken file nor a lost old one
	file, err := os.CreateTemp(filepath.Dir(saveAs), ".xlsxtemplater-*")
	if err != nil {
		return err
	}

	saved := false
	// deferred, so a panic in a template function leaves no file either
	defer func() {
		if !saved {
			_ = file.Close()
			_ = os.Remove(file.Name())
		}
	}()

	if err := t.renderFile(content, file, saveAs); err != nil {
		return err
	}

	saved = true

	return nil
}

func (t Template) renderFile(content any, file *os.File, saveAs string) error {
	err := t.RenderTo(content, file)
	if err == nil {
		// CreateTemp gives access to the owner only
		err = file.Chmod(0o644)
	}

	if closeErr := file.Close(); err == nil {
		err = closeErr
	}

	if err != nil {
		return err
	}

	return os.Rename(file.Name(), saveAs)
}

// RenderTo generates xlsx from the content and writes it to w row by row, without holding the
// workbook in memory. After an error, what was written to w is not a complete file.
func (t Template) RenderTo(content any, w io.Writer) error {
	// tealeg/xlsx cannot open a workbook without cell references
	writer := hypaxel.NewWriter(w, hypaxel.WithCellReferences(true))

	if err := t.parsedFile.render(writer, content, t.templateFunctions); err != nil {
		return err
	}

	return writer.Close()
}
