package excelkit

import "github.com/xuri/excelize/v2"

// --------------------
// 样式封装
// --------------------
type Style struct {
	Font      *excelize.Font
	Fill      *excelize.Fill
	Border    []excelize.Border
	Alignment *excelize.Alignment
}

func (s *Style) Build(f *excelize.File) (int, error) {
	st := &excelize.Style{
		Font:      s.Font,
		Border:    s.Border,
		Alignment: s.Alignment,
	}
	if s.Fill != nil {
		st.Fill = *s.Fill
	}
	return f.NewStyle(st)
}

// 预设样式使用包级单例，便于 writer 按指针缓存 StyleID。
var (
	styleRed                   = &Style{Font: &excelize.Font{Color: "FF0000"}}
	styleGreen                 = &Style{Font: &excelize.Font{Color: "00AA00"}}
	styleBlueSummary           = &Style{Font: &excelize.Font{Bold: true, Color: "FFFFFF"}, Fill: &excelize.Fill{Type: "pattern", Color: []string{"0000FF"}, Pattern: 1}}
	styleBordered              = &Style{Border: borderThin("000000")}
	styleBorderedHeader        = &Style{Font: &excelize.Font{Bold: true}, Fill: &excelize.Fill{Type: "pattern", Color: []string{"DDDDDD"}, Pattern: 1}, Border: borderThin("000000"), Alignment: alignCenterWrap()}
	styleBlueSummaryBordered   = &Style{Font: &excelize.Font{Bold: true, Color: "FFFFFF"}, Fill: &excelize.Fill{Type: "pattern", Color: []string{"0000FF"}, Pattern: 1}, Border: borderThin("000000")}
	styleTableHeaderBlue       = &Style{Font: &excelize.Font{Bold: true, Color: "FFFFFF"}, Fill: &excelize.Fill{Type: "pattern", Color: []string{"1F4E79"}, Pattern: 1}, Border: borderThin("1F4E79"), Alignment: alignCenterWrap()}
	styleTableBodyBlue         = &Style{Font: &excelize.Font{Color: "1F1F1F"}, Fill: &excelize.Fill{Type: "pattern", Color: []string{"FFFFFF"}, Pattern: 1}, Border: borderThin("D9D9D9"), Alignment: alignLeftWrap()}
	styleTableHeaderDark       = &Style{Font: &excelize.Font{Bold: true, Color: "FFFFFF"}, Fill: &excelize.Fill{Type: "pattern", Color: []string{"333333"}, Pattern: 1}, Border: borderThin("1F1F1F"), Alignment: alignCenterWrap()}
	styleTableBodyDark         = &Style{Font: &excelize.Font{Color: "1F1F1F"}, Fill: &excelize.Fill{Type: "pattern", Color: []string{"FFFFFF"}, Pattern: 1}, Border: borderThin("BFBFBF"), Alignment: alignLeftWrap()}
	styleTableHeaderLight      = &Style{Font: &excelize.Font{Bold: true, Color: "1F1F1F"}, Fill: &excelize.Fill{Type: "pattern", Color: []string{"F2F2F2"}, Pattern: 1}, Border: borderThin("BFBFBF"), Alignment: alignCenterWrap()}
	styleTableBodyLight        = &Style{Font: &excelize.Font{Color: "1F1F1F"}, Fill: &excelize.Fill{Type: "pattern", Color: []string{"FFFFFF"}, Pattern: 1}, Border: borderThin("E0E0E0"), Alignment: alignLeftWrap()}
	styleTableHeaderGreen      = &Style{Font: &excelize.Font{Bold: true, Color: "FFFFFF"}, Fill: &excelize.Fill{Type: "pattern", Color: []string{"2E7D32"}, Pattern: 1}, Border: borderThin("2E7D32"), Alignment: alignCenterWrap()}
	styleTableBodyGreen        = &Style{Font: &excelize.Font{Color: "1F1F1F"}, Fill: &excelize.Fill{Type: "pattern", Color: []string{"FFFFFF"}, Pattern: 1}, Border: borderThin("C8E6C9"), Alignment: alignLeftWrap()}
)

func RedStyle() *Style                 { return styleRed }
func GreenStyle() *Style               { return styleGreen }
func BlueSummaryStyle() *Style         { return styleBlueSummary }
func BorderedStyle() *Style            { return styleBordered }
func BorderedHeaderStyle() *Style      { return styleBorderedHeader }
func BlueSummaryBorderedStyle() *Style { return styleBlueSummaryBordered }
func TableHeaderBlueStyle() *Style     { return styleTableHeaderBlue }
func TableBodyBlueStyle() *Style       { return styleTableBodyBlue }
func TableHeaderDarkStyle() *Style     { return styleTableHeaderDark }
func TableBodyDarkStyle() *Style       { return styleTableBodyDark }
func TableHeaderLightStyle() *Style    { return styleTableHeaderLight }
func TableBodyLightStyle() *Style      { return styleTableBodyLight }
func TableHeaderGreenStyle() *Style    { return styleTableHeaderGreen }
func TableBodyGreenStyle() *Style      { return styleTableBodyGreen }

func borderThin(color string) []excelize.Border {
	return []excelize.Border{
		{Type: "top", Color: color, Style: 1},
		{Type: "bottom", Color: color, Style: 1},
		{Type: "left", Color: color, Style: 1},
		{Type: "right", Color: color, Style: 1},
	}
}

func alignCenterWrap() *excelize.Alignment {
	return &excelize.Alignment{Horizontal: "center", Vertical: "center", WrapText: false}
}

func alignLeftWrap() *excelize.Alignment {
	return &excelize.Alignment{Horizontal: "left", Vertical: "center", WrapText: false}
}
