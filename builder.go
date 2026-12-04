package excelkit

import (
	"io"
	"net/http"
	"reflect"

	"github.com/kordar/kitutil"
	"github.com/xuri/excelize/v2"
)

const contentTypeXLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

// --------------------
// Builder / DSL
// --------------------
type ExportBuilder[T any] struct {
	File         *excelize.File
	source       DataSource[T]
	sheets       []*SheetBuilder[T]
	useStream    bool
	maxRows      int // >0 时限制每个 Sheet 写入的数据行数（不含 interceptor 插入行）
	interceptors []RowInterceptor[T]
}

func New[T any]() *ExportBuilder[T] {
	return &ExportBuilder[T]{File: excelize.NewFile()}
}

func (b *ExportBuilder[T]) UseStream() *ExportBuilder[T] { b.useStream = true; return b }
func (b *ExportBuilder[T]) FromSlice(data []T) *ExportBuilder[T] {
	b.source = &SliceSource[T]{data: data}
	return b
}

// FromChan 使用 channel 作为数据源（适合边查边写）；不可多 Sheet 复用。
func (b *ExportBuilder[T]) FromChan(ch <-chan T) *ExportBuilder[T] {
	b.source = &ChanSource[T]{ch: ch}
	return b
}

// FromSource 注入自定义 DataSource。
func (b *ExportBuilder[T]) FromSource(src DataSource[T]) *ExportBuilder[T] {
	b.source = src
	return b
}

// MaxRows 限制每个 Sheet 最多写入的数据行数（0 表示不限制）。
func (b *ExportBuilder[T]) MaxRows(n int) *ExportBuilder[T] {
	b.maxRows = n
	return b
}

func (b *ExportBuilder[T]) Sheet(name string) *SheetBuilder[T] {
	sheet := &SheetBuilder[T]{parent: b, name: name}
	b.sheets = append(b.sheets, sheet)
	return sheet
}

// AutoSheet 根据结构体 tag 自动生成列；非结构体类型不会添加任何列。
func (b *ExportBuilder[T]) AutoSheet(tag string, name string) *SheetBuilder[T] {
	s := b.Sheet(name)
	var t T
	typ := reflect.TypeOf(t)
	if typ == nil {
		return s
	}
	if typ.Kind() == reflect.Ptr {
		typ = typ.Elem()
	}
	if typ.Kind() != reflect.Struct {
		return s
	}
	for i := 0; i < typ.NumField(); i++ {
		f := typ.Field(i)
		if !f.IsExported() {
			continue
		}
		colName := f.Name
		if v, ok := f.Tag.Lookup(tag); ok {
			if v == "-" {
				continue
			}
			colName = v
		}
		idx := i
		s.Column(colName).Value(func(item T) any {
			val := reflect.ValueOf(item)
			if val.Kind() == reflect.Ptr {
				if val.IsNil() {
					return nil
				}
				val = val.Elem()
			}
			return val.Field(idx).Interface()
		}).End()
	}
	return s
}

func (b *ExportBuilder[T]) AddInterceptor(fn RowInterceptor[T]) *ExportBuilder[T] {
	b.interceptors = append(b.interceptors, fn)
	return b
}

func (b *ExportBuilder[T]) closeFile() {
	if b.File != nil {
		_ = b.File.Close()
	}
}

func (b *ExportBuilder[T]) resetSource() error {
	if b.source == nil {
		return nil
	}
	if r, ok := b.source.(ResettableSource); ok {
		return r.Reset()
	}
	return nil
}

func (b *ExportBuilder[T]) build() error {
	if len(b.sheets) == 0 {
		return nil
	}

	b.closeFile()
	b.File = excelize.NewFile()

	firstSheetName := b.sheets[0].name
	if firstSheetName != "" && firstSheetName != "Sheet1" {
		sheet1Idx, sheet1Err := b.File.GetSheetIndex("Sheet1")
		firstIdx, firstErr := b.File.GetSheetIndex(firstSheetName)
		if sheet1Err == nil && sheet1Idx != -1 && (firstErr != nil || firstIdx == -1) {
			_ = b.File.SetSheetName("Sheet1", firstSheetName)
		}
	}

	for _, sheet := range b.sheets {
		if err := b.resetSource(); err != nil {
			return err
		}
		writer := ExcelWriter[T]{
			File:         b.File,
			Schema:       sheet.ToSchema(),
			Source:       b.source,
			UseStream:    b.useStream,
			MaxRows:      b.maxRows,
			Interceptors: b.interceptors,
			styleCache:   make(map[*Style]int),
		}
		if err := writer.Write(); err != nil {
			return err
		}
	}

	if firstSheetName != "" {
		if idx, err := b.File.GetSheetIndex(firstSheetName); err == nil && idx != -1 {
			b.File.SetActiveSheet(idx)
		}
	}
	return nil
}

func (b *ExportBuilder[T]) Save(filename string) error {
	if err := b.build(); err != nil {
		return err
	}
	defer b.closeFile()
	return b.File.SaveAs(filename)
}

func (b *ExportBuilder[T]) Write(w io.Writer) error {
	if err := b.build(); err != nil {
		return err
	}
	defer b.closeFile()
	return b.File.Write(w)
}

func (b *ExportBuilder[T]) Download(w http.ResponseWriter, filename string, headers ...http.Header) error {
	for _, h := range headers {
		for k, vals := range h {
			w.Header().Del(k)
			for _, vv := range vals {
				w.Header().Add(k, vv)
			}
		}
	}
	if w.Header().Get("Content-Type") == "" {
		w.Header().Set("Content-Type", contentTypeXLSX)
	}
	if w.Header().Get("Content-Disposition") == "" {
		w.Header().Set("Content-Disposition", kitutil.ContentDispositionAttachment(filename))
	}
	if w.Header().Get("Access-Control-Expose-Headers") == "" {
		w.Header().Set("Access-Control-Expose-Headers", "Content-Disposition")
	}

	return b.Write(w)
}
