package excelkit

import (
	"fmt"

	"github.com/xuri/excelize/v2"
)

// --------------------
// CellContext
// --------------------
type CellContext[T any] struct {
	File     *excelize.File
	Sheet    string
	RowIndex int
	ColIndex int
	RowData  T
}

// --------------------
// Column / SheetSchema
// --------------------
type Column[T any] struct {
	Header string
	Width  float64
	Index  int
	Value  func(T) any
	Style  func(T) *Style
	Render func(*CellContext[T]) error
}

type SheetSchema[T any] struct {
	Name          string
	Columns       []Column[T]
	Title         string
	Subtitle      string
	TitleStyle    *Style
	SubtitleStyle *Style
	HeaderStyle   *Style
	DefaultStyle  *Style
}

// --------------------
// 数据源接口
// --------------------
type DataSource[T any] interface {
	Next() (T, bool, error)
	Close() error
}

// ResettableSource 可重置游标的数据源（多 Sheet / 重复导出时使用）
type ResettableSource interface {
	Reset() error
}

type SliceSource[T any] struct {
	data []T
	idx  int
}

func (s *SliceSource[T]) Next() (T, bool, error) {
	if s.idx >= len(s.data) {
		var zero T
		return zero, false, nil
	}
	v := s.data[s.idx]
	s.idx++
	return v, true, nil
}

func (s *SliceSource[T]) Reset() error {
	s.idx = 0
	return nil
}

func (s *SliceSource[T]) Close() error { return nil }

// ChanSource 从只读 channel 拉取行；单次遍历。
// 未开始读取前 Reset 为 no-op；一旦 Next 过再 Reset（多 Sheet / 重复导出）会报错。
type ChanSource[T any] struct {
	ch      <-chan T
	started bool
}

func (s *ChanSource[T]) Next() (T, bool, error) {
	s.started = true
	v, ok := <-s.ch
	if !ok {
		var zero T
		return zero, false, nil
	}
	return v, true, nil
}

func (s *ChanSource[T]) Reset() error {
	if s.started {
		return fmt.Errorf("excelkit: channel source cannot be reset; use FromSlice for multi-sheet")
	}
	return nil
}

func (s *ChanSource[T]) Close() error { return nil }

// --------------------
// 高级行拦截器
// --------------------
type MergeRange[T any] struct {
	StartRow int
	EndRow   int
	StartCol int
	EndCol   int
	RowData  T
	Style    *Style
}

type RowInterceptor[T any] func(row T, rowIndex int) (write bool, extraRows []T, merge []MergeRange[T])
