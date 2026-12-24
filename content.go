package xlsxtemplater

import (
	"iter"
	"reflect"
	"strings"
)

var errorType = reflect.TypeFor[error]()

// rangeItems yields what a range over path goes through: the items of a slice or an iterator
// (iter.Seq, or iter.Seq2 with an error), or the value itself when it is neither.
func rangeItems(content any, path string) iter.Seq2[any, error] {
	return func(yield func(any, error) bool) {
		extracted := extractContent(content, path)

		rv := reflect.ValueOf(extracted)
		switch {
		case rv.Kind() == reflect.Slice || rv.Kind() == reflect.Array:
			for i := range rv.Len() {
				if !yield(rv.Index(i).Interface(), nil) {
					return
				}
			}
		case rv.Kind() == reflect.Func && rv.Type().CanSeq():
			if rv.IsNil() {
				return
			}

			for item := range rv.Seq() {
				if !yield(item.Interface(), nil) {
					return
				}
			}
		case rv.Kind() == reflect.Func && rv.Type().CanSeq2() && rv.Type().In(0).In(1) == errorType:
			if rv.IsNil() {
				return
			}

			for item, itemErr := range rv.Seq2() {
				err, _ := itemErr.Interface().(error)
				if !yield(item.Interface(), err) {
					return
				}
			}
		default:
			yield(extracted, nil)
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
