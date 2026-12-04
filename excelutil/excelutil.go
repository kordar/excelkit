package excelutil

import (
	"net/http"

	"github.com/kordar/excelkit"
	"github.com/kordar/kitutil"
)

// 对外类型与 kitutil 对齐，保持 excelutil.Column / Col 等原有 API。
type (
	Column        = kitutil.Column
	ColumnBuilder = kitutil.ColumnBuilder
)

func Col(key string) *ColumnBuilder                 { return kitutil.Col(key) }
func GetNestedValue(m map[string]any, path string) any { return kitutil.GetNestedValue(m, path) }
func MergeColumns(defaultCols, customCols []Column) []Column {
	return kitutil.MergeColumns(defaultCols, customCols)
}
func EncodeRFC5987(s string) string { return kitutil.EncodeRFC5987(s) }

// ParseColumns 从 struct 解析列（json=key，excel=表头）。
func ParseColumns[T any]() []Column {
	return kitutil.ParseColumns[T]("excel")
}

func ApplyColumns[T any](
	sheet *excelkit.SheetBuilder[map[string]any],
	customCols ...Column,
) {
	if sheet == nil {
		return
	}

	cols := kitutil.MergeColumns(ParseColumns[T](), customCols)
	for _, col := range cols {
		c := col
		if c.Ignore || (c.Key == "" && c.Value == nil) {
			continue
		}
		valFn := c.Value
		if valFn == nil {
			key := c.Key
			valFn = func(m map[string]any) any {
				return kitutil.GetNestedValue(m, key)
			}
		}
		sheet.Column(c.Header).Value(valFn).Index(c.Index).End()
	}
}

func OutputMapDataForStruct[T any](data any, name string, filename string, w http.ResponseWriter, customCols ...Column) error {
	return OutputMapDataForStructWithStyles[T](data, name, filename, w, excelkit.TableHeaderBlueStyle(), excelkit.TableBodyBlueStyle(), customCols...)
}

func OutputMapDataForStructWithTitleSubtitle[T any](
	data any,
	name string,
	title string,
	subtitle string,
	filename string,
	w http.ResponseWriter,
	customCols ...Column,
) error {
	return OutputMapDataForStructWithTitleSubtitleAndStyles[T](
		data, name, title, subtitle, filename, w,
		nil, nil,
		excelkit.TableHeaderBlueStyle(),
		excelkit.TableBodyBlueStyle(),
		customCols...,
	)
}

func OutputMapDataForStructWithTitleSubtitleAndStyles[T any](
	data any,
	name string,
	title string,
	subtitle string,
	filename string,
	w http.ResponseWriter,
	titleStyle *excelkit.Style,
	subtitleStyle *excelkit.Style,
	headerStyle *excelkit.Style,
	bodyStyle *excelkit.Style,
	customCols ...Column,
) error {
	rows, ok := kitutil.ToMapSlice(data)
	if !ok {
		return &excelkitError{Message: "data must be a slice of map[string]any"}
	}

	builder := excelkit.New[map[string]any]().
		FromSlice(rows).
		UseStream()

	sheet := builder.Sheet(name).
		Title(title).
		Subtitle(subtitle).
		TitleStyle(titleStyle).
		SubtitleStyle(subtitleStyle).
		HeaderStyle(headerStyle).
		SheetDefaultStyle(bodyStyle)

	ApplyColumns[T](sheet, customCols...)
	return sheet.EndSheet().Download(w, filename)
}

func OutputMapDataForStructWithStyles[T any](
	data any,
	name string,
	filename string,
	w http.ResponseWriter,
	headerStyle *excelkit.Style,
	bodyStyle *excelkit.Style,
	customCols ...Column,
) error {
	rows, ok := kitutil.ToMapSlice(data)
	if !ok {
		return &excelkitError{Message: "data must be a slice of map[string]any"}
	}

	builder := excelkit.New[map[string]any]().
		FromSlice(rows).
		UseStream()

	sheet := builder.Sheet(name).
		HeaderStyle(headerStyle).
		SheetDefaultStyle(bodyStyle)

	ApplyColumns[T](sheet, customCols...)
	return sheet.EndSheet().Download(w, filename)
}

type excelkitError struct {
	Message string
}

func (e *excelkitError) Error() string { return e.Message }
