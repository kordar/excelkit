package excelkit

import (
	"fmt"
	"sort"

	"github.com/xuri/excelize/v2"
)

// --------------------
// ExcelWriter
// --------------------
type ExcelWriter[T any] struct {
	File           *excelize.File
	Schema         SheetSchema[T]
	Source         DataSource[T]
	UseStream      bool
	MaxRows        int
	Interceptors   []RowInterceptor[T]
	sw             *excelize.StreamWriter
	headerStyleID  int
	defaultStyleID int
	titleStyleID   int
	subStyleID     int
	styleCache     map[*Style]int
}

func (w *ExcelWriter[T]) resolveStyleID(style *Style) (int, error) {
	if style == nil {
		return 0, nil
	}
	if w.styleCache != nil {
		if id, ok := w.styleCache[style]; ok {
			return id, nil
		}
	}
	id, err := style.Build(w.File)
	if err != nil {
		return 0, err
	}
	if w.styleCache != nil {
		w.styleCache[style] = id
	}
	return id, nil
}

func (w *ExcelWriter[T]) Write() error {
	f := w.File
	sheet := w.Schema.Name
	var err error
	if w.UseStream {
		if idx, e := f.GetSheetIndex(sheet); e != nil || idx == -1 {
			if _, e := f.NewSheet(sheet); e != nil {
				return e
			}
		}
		w.sw, err = f.NewStreamWriter(sheet)
		if err != nil {
			return err
		}
	} else {
		if idx, e := f.GetSheetIndex(sheet); e != nil || idx == -1 {
			if _, e := f.NewSheet(sheet); e != nil {
				return e
			}
		}
	}

	sort.SliceStable(w.Schema.Columns, func(i, j int) bool {
		ai, aj := w.Schema.Columns[i].Index, w.Schema.Columns[j].Index
		if ai == 0 && aj == 0 {
			return false
		}
		if ai == 0 {
			return false
		}
		if aj == 0 {
			return true
		}
		return ai < aj
	})

	// StreamWriter 要求 SetColWidth 必须在任何 SetRow 之前。
	if err := w.applyColumnWidths(); err != nil {
		return err
	}

	if w.Schema.HeaderStyle != nil {
		sid, err := w.resolveStyleID(w.Schema.HeaderStyle)
		if err != nil {
			return err
		}
		w.headerStyleID = sid
	}
	if w.Schema.DefaultStyle != nil {
		sid, err := w.resolveStyleID(w.Schema.DefaultStyle)
		if err != nil {
			return err
		}
		w.defaultStyleID = sid
	}

	if w.Schema.Title != "" {
		style := w.Schema.TitleStyle
		if style == nil {
			style = &Style{
				Font:      &excelize.Font{Bold: true, Color: "000000", Size: 16},
				Alignment: &excelize.Alignment{Horizontal: "center", Vertical: "center", WrapText: false},
			}
		}
		sid, err := w.resolveStyleID(style)
		if err != nil {
			return err
		}
		w.titleStyleID = sid
	}
	if w.Schema.Subtitle != "" {
		style := w.Schema.SubtitleStyle
		if style == nil {
			style = &Style{
				Font:      &excelize.Font{Color: "000000", Size: 11},
				Alignment: &excelize.Alignment{Horizontal: "left", Vertical: "center", WrapText: false},
			}
		}
		sid, err := w.resolveStyleID(style)
		if err != nil {
			return err
		}
		w.subStyleID = sid
	}

	headerRow := 1
	if w.Schema.Title != "" {
		headerRow++
	}
	if w.Schema.Subtitle != "" {
		headerRow++
	}

	if w.Schema.Title != "" {
		if err := w.writeMergedBanner(1, w.Schema.Title, w.titleStyleID); err != nil {
			return err
		}
	}

	if w.Schema.Subtitle != "" {
		rowNum := 1
		if w.Schema.Title != "" {
			rowNum = 2
		}
		if err := w.writeMergedBanner(rowNum, w.Schema.Subtitle, w.subStyleID); err != nil {
			return err
		}
	}

	header := make([]interface{}, len(w.Schema.Columns))
	for i, col := range w.Schema.Columns {
		if w.headerStyleID > 0 {
			header[i] = excelize.Cell{Value: col.Header, StyleID: w.headerStyleID}
		} else {
			header[i] = col.Header
		}
	}
	if w.UseStream {
		cell, err := excelize.CoordinatesToCellName(1, headerRow)
		if err != nil {
			return err
		}
		if err := w.sw.SetRow(cell, header); err != nil {
			return err
		}
	} else {
		for i, val := range header {
			cell, err := excelize.CoordinatesToCellName(i+1, headerRow)
			if err != nil {
				return err
			}
			if err := f.SetCellValue(sheet, cell, val); err != nil {
				return err
			}
			if w.headerStyleID > 0 {
				if err := f.SetCellStyle(sheet, cell, cell, w.headerStyleID); err != nil {
					return err
				}
			}
		}
	}

	rowIdx := headerRow + 1
	written := 0
	for {
		if w.MaxRows > 0 && written >= w.MaxRows {
			break
		}
		row, ok, err := w.Source.Next()
		if err != nil {
			return err
		}
		if !ok {
			break
		}

		write := true
		extraRows := make([]T, 0)
		mergeRanges := make([]MergeRange[T], 0)

		for _, interceptor := range w.Interceptors {
			wFlag, extra, merge := interceptor(row, rowIdx)
			if !wFlag {
				write = false
			}
			if extra != nil {
				extraRows = append(extraRows, extra...)
			}
			if merge != nil {
				mergeRanges = append(mergeRanges, merge...)
			}
		}

		rowStyleOverrides := map[int]map[int]int{}
		if w.UseStream {
			for _, m := range mergeRanges {
				if m.Style == nil {
					continue
				}
				styleID, err := w.resolveStyleID(m.Style)
				if err != nil {
					return err
				}
				for r := m.StartRow; r <= m.EndRow; r++ {
					rm := rowStyleOverrides[r]
					if rm == nil {
						rm = map[int]int{}
						rowStyleOverrides[r] = rm
					}
					for c := m.StartCol; c <= m.EndCol; c++ {
						rm[c] = styleID
					}
				}
			}
		}

		for _, m := range mergeRanges {
			startCell, err := excelize.CoordinatesToCellName(m.StartCol, m.StartRow)
			if err != nil {
				return err
			}
			endCell, err := excelize.CoordinatesToCellName(m.EndCol, m.EndRow)
			if err != nil {
				return err
			}
			if w.UseStream && w.sw != nil {
				if err := w.sw.MergeCell(startCell, endCell); err != nil {
					return err
				}
			} else {
				if err := w.File.MergeCell(sheet, startCell, endCell); err != nil {
					return err
				}
			}

			if !w.UseStream && m.Style != nil {
				styleID, err := w.resolveStyleID(m.Style)
				if err != nil {
					return err
				}
				for r := m.StartRow; r <= m.EndRow; r++ {
					for c := m.StartCol; c <= m.EndCol; c++ {
						cell, err := excelize.CoordinatesToCellName(c, r)
						if err != nil {
							return err
						}
						if err := w.File.SetCellStyle(sheet, cell, cell, styleID); err != nil {
							return err
						}
					}
				}
			}
		}

		for _, er := range extraRows {
			if err := w.writeRow(er, rowIdx, rowStyleOverrides[rowIdx]); err != nil {
				return err
			}
			rowIdx++
		}

		if write {
			if err := w.writeRow(row, rowIdx, rowStyleOverrides[rowIdx]); err != nil {
				return err
			}
			rowIdx++
			written++
		}
	}

	if w.UseStream {
		if err := w.sw.Flush(); err != nil {
			return err
		}
	}
	return nil
}

func (w *ExcelWriter[T]) applyColumnWidths() error {
	for i, col := range w.Schema.Columns {
		if col.Width <= 0 {
			continue
		}
		if w.UseStream && w.sw != nil {
			if err := w.sw.SetColWidth(i+1, i+1, col.Width); err != nil {
				return err
			}
			continue
		}
		colName, err := excelize.ColumnNumberToName(i + 1)
		if err != nil {
			return err
		}
		if err := w.File.SetColWidth(w.Schema.Name, colName, colName, col.Width); err != nil {
			return err
		}
	}
	return nil
}

func (w *ExcelWriter[T]) writeMergedBanner(rowNum int, text string, styleID int) error {
	f := w.File
	sheet := w.Schema.Name
	cols := len(w.Schema.Columns)
	if cols == 0 {
		cols = 1
	}
	row := make([]interface{}, cols)
	for i := range row {
		if styleID > 0 {
			if i == 0 {
				row[i] = excelize.Cell{Value: text, StyleID: styleID}
			} else {
				row[i] = excelize.Cell{Value: "", StyleID: styleID}
			}
		} else if i == 0 {
			row[i] = text
		} else {
			row[i] = ""
		}
	}
	startCell, err := excelize.CoordinatesToCellName(1, rowNum)
	if err != nil {
		return err
	}
	endCell, err := excelize.CoordinatesToCellName(cols, rowNum)
	if err != nil {
		return err
	}
	if w.UseStream {
		if err := w.sw.SetRow(startCell, row); err != nil {
			return err
		}
		return w.sw.MergeCell(startCell, endCell)
	}
	for i := range row {
		cell, err := excelize.CoordinatesToCellName(i+1, rowNum)
		if err != nil {
			return err
		}
		val := text
		if i != 0 {
			val = ""
		}
		if err := f.SetCellValue(sheet, cell, val); err != nil {
			return err
		}
		if styleID > 0 {
			if err := f.SetCellStyle(sheet, cell, cell, styleID); err != nil {
				return err
			}
		}
	}
	return f.MergeCell(sheet, startCell, endCell)
}

func (w *ExcelWriter[T]) writeRow(row T, rowIdx int, styleOverrides map[int]int) error {
	f := w.File
	sheet := w.Schema.Name
	values := make([]interface{}, len(w.Schema.Columns))
	for i, col := range w.Schema.Columns {
		ctx := &CellContext[T]{File: f, Sheet: sheet, RowIndex: rowIdx, ColIndex: i + 1, RowData: row}
		if col.Render != nil {
			if err := col.Render(ctx); err != nil {
				return fmt.Errorf("render col %d row %d: %w", i+1, rowIdx, err)
			}
			values[i] = nil
			continue
		}
		if col.Value != nil {
			values[i] = col.Value(row)
		}

		styleID := 0
		hasStyle := false
		if w.defaultStyleID > 0 {
			styleID = w.defaultStyleID
			hasStyle = true
		}
		if col.Style != nil {
			style := col.Style(row)
			if style != nil {
				sid, err := w.resolveStyleID(style)
				if err != nil {
					return err
				}
				styleID = sid
				hasStyle = true
			}
		}
		if styleOverrides != nil {
			if sid, ok := styleOverrides[i+1]; ok {
				styleID = sid
				hasStyle = true
			}
		}

		if hasStyle {
			if w.UseStream {
				values[i] = excelize.Cell{Value: values[i], StyleID: styleID}
			} else {
				cell, err := excelize.CoordinatesToCellName(i+1, rowIdx)
				if err != nil {
					return err
				}
				if err := f.SetCellStyle(sheet, cell, cell, styleID); err != nil {
					return err
				}
			}
		}
	}
	if w.UseStream {
		cell, err := excelize.CoordinatesToCellName(1, rowIdx)
		if err != nil {
			return err
		}
		return w.sw.SetRow(cell, values)
	}
	for i, val := range values {
		cell, err := excelize.CoordinatesToCellName(i+1, rowIdx)
		if err != nil {
			return err
		}
		if err := f.SetCellValue(sheet, cell, val); err != nil {
			return err
		}
	}
	return nil
}
