package xlsxtemplater

import (
	"fmt"
	"path/filepath"
	"runtime"
	"testing"
	"time"

	"codeberg.org/tealeg/xlsx/v4"
)

// BenchmarkRender50k renders 50,000 rows of 16 columns. peak-MB is the most heap in use
// during a render above the content itself.
func BenchmarkRender50k(b *testing.B) {
	const rows, columns = 50_000, 16

	template := buildTemplate(b, func(file *xlsx.File) {
		sheet := addSheet(file, "Sheet1")
		addRow(sheet, "{{ .title }}").GetCell(0).Merge(3, 0)

		header, cells := make([]string, columns), make([]string, columns)
		for i := range columns {
			header[i] = fmt.Sprintf("Колонка %d", i)
			cells[i] = fmt.Sprintf("{{ .c%d }}", i)
			if i >= 12 {
				cells[i] = fmt.Sprintf("{{ .c%d | format_number }}", i)
			}
		}

		addRow(sheet, header...)
		addRow(sheet, "{{ range .items }}")
		row := addRow(sheet, cells...)
		for i := range columns {
			row.GetCell(i).SetStyle(boxed("thin"))
		}
		addRow(sheet, "{{ end }}")
	})

	items := make([]map[string]any, rows)
	for i := range items {
		item := make(map[string]any, columns)
		for c := range columns {
			key := fmt.Sprintf("c%d", c)
			if c >= 12 {
				item[key] = float64(i*c) + 0.25
			} else {
				item[key] = fmt.Sprintf("Значение %d-%d", i, c)
			}
		}
		items[i] = item
	}
	content := map[string]any{"title": "Отчёт", "items": items}
	saveAs := filepath.Join(b.TempDir(), "generated.xlsx")

	var peak uint64
	for b.Loop() {
		peak = max(peak, peakHeap(func() {
			if err := Generate(template, content, saveAs); err != nil {
				b.Fatal(err)
			}
		}))
	}

	b.ReportMetric(float64(peak)/(1<<20), "peak-MB")
}

// peakHeap runs f and returns the most heap in use meanwhile, above what was in use before.
func peakHeap(f func()) uint64 {
	var stats runtime.MemStats

	runtime.GC()
	runtime.ReadMemStats(&stats)
	base := stats.HeapAlloc

	stop, done := make(chan struct{}), make(chan uint64)
	go func() {
		var peak uint64
		ticker := time.NewTicker(5 * time.Millisecond)
		defer ticker.Stop()

		for {
			select {
			case <-stop:
				done <- peak
				return
			case <-ticker.C:
				var stats runtime.MemStats
				runtime.ReadMemStats(&stats)
				if stats.HeapAlloc > base {
					peak = max(peak, stats.HeapAlloc-base)
				}
			}
		}
	}()

	f()
	close(stop)

	return <-done
}
