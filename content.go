package xlsxtemplater

import (
	"iter"
	"reflect"
	"strings"
)

// rangeItems yields what a range over path goes through: the items of a slice, or the value
// itself when it is not one.
func rangeItems(content any, path string) iter.Seq[any] {
	return func(yield func(any) bool) {
		extracted := extractContent(content, path)

		rv := reflect.ValueOf(extracted)
		if rv.Kind() != reflect.Slice && rv.Kind() != reflect.Array {
			yield(extracted)

			return
		}

		for i := range rv.Len() {
			if !yield(rv.Index(i).Interface()) {
				return
			}
		}
	}
}

func extractContent(content any, path string) any {
	path = strings.TrimSpace(path)
	path = strings.TrimPrefix(path, ".")
	val := reflect.ValueOf(content)

	for part := range strings.SplitSeq(path, ".") {
		if val.Kind() == reflect.Pointer {
			val = val.Elem()
		}

		if val.Kind() == reflect.Struct {
			val = val.FieldByName(part)
		} else if val.Kind() == reflect.Map {
			val = val.MapIndex(reflect.ValueOf(part))
		} else {
			return nil
		}
	}

	if val.IsValid() {
		return val.Interface()
	}

	return nil
}
