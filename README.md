# ExcelKit

ExcelKit 是一个基于 [excelize](https://github.com/xuri/excelize) 的 Go 语言 Excel 导出工具库。它提供了流畅的链式调用 API（DSL），支持结构体自动映射、流式写入以及强大的行拦截器功能（支持插入小结行、合并单元格等）。

## 特性

- **链式调用（DSL）**：简洁优雅的 API 设计，易于阅读和维护。
- **泛型支持**：基于 Go 1.18+ 泛型，类型安全。
- **流式写入**：支持 `UseStream()` 模式，能够高效处理大数据量导出。
- **自动映射**：支持通过 Struct Tag 自动生成表头和数据列。
- **多 Sheet 支持**：可以在一个文件中创建多个不同的数据表。
- **高度定制**：
    - 自定义列值转换。
    - 自定义样式（字体、背景、边框等）。
    - 强大的拦截器（Interceptor）：可在任意位置插入额外行（如小结、合计），并支持单元格合并。

## 安装

```bash
go get github.com/kordar/excelkit
```

## 快速开始

### 1. 定义模型

```go
type User struct {
    ID        int64     `json:"id" excel:"ID"`
    Name      string    `json:"name" excel:"姓名"`
    Email     string    `json:"email" excel:"邮箱"`
    Status    string    `json:"status" excel:"状态"`
    CreatedAt time.Time `json:"created_at" excel:"创建时间"`
}
```

### 2. 简单导出（自动映射）

```go
func main() {
    users := []User{...} // 数据源

    err := excelkit.New[User]().
        FromSlice(users).
        AutoSheet("excel", "用户表"). // 使用 `excel` tag 自动生成列
        EndSheet().
        Save("users.xlsx")

    if err != nil {
        panic(err)
    }
}
```

### 2.1 map[string]any 数据导出

当数据源是 `[]map[string]any` 时，可以将泛型参数设为 `map[string]any`，并通过手动定义列来保证列顺序：

```go
func main() {
    rows := []map[string]any{
        {"id": 1, "name": "Alice", "age": 18},
        {"id": 2, "name": "Bob", "age": 20},
    }

    err := excelkit.New[map[string]any]().
        FromSlice(rows).
        UseStream().
        Sheet("Sheet1").
            Column("ID").Value(func(m map[string]any) any { return m["id"] }).End().
            Column("姓名").Value(func(m map[string]any) any { return m["name"] }).End().
            Column("年龄").Value(func(m map[string]any) any { return m["age"] }).End().
        EndSheet().
        Save("map.xlsx")

    if err != nil {
        panic(err)
    }
}
```

注意：`AutoSheet(...)` 目前仅支持结构体（通过反射读取字段），不适用于 `map[string]any`。

### 2.2 动态控制列位置（Index）

通过 `.Index(idx)` 可以精准指定每列在 Excel 中的位置（1-based）：

```go
func main() {
    rows := []map[string]any{
        {"id": 1, "name": "Alice", "age": 18},
        {"id": 2, "name": "Bob", "age": 20},
    }

    // 输出顺序：姓名(col 1) → ID(col 2) → 年龄(col 3)
    // Index=0 的列自动追加到末尾
    err := excelkit.New[map[string]any]().
        FromSlice(rows).
        Sheet("Sheet1").
            Column("姓名").Value(func(m map[string]any) any { return m["name"] }).Index(1).End().
            Column("ID").Value(func(m map[string]any) any { return m["id"] }).Index(2).End().
            Column("年龄").Value(func(m map[string]any) any { return m["age"] }).End().
        EndSheet().
        Save("indexed.xlsx")

    if err != nil {
        panic(err)
    }
}
```

### 2.3 excelutil（map + struct tag 快速建表）

仓库内提供了 `excelutil` 包，用来用“结构体 tag 描述列 + []map 数据源”的方式快速导出：

```go
type UserVO struct {
    ID   int64  `json:"id" excel:"ID"`
    Name string `json:"name" excel:"姓名"`
}

func DownloadHandler(w http.ResponseWriter, r *http.Request) {
    rows := []map[string]any{
        {"id": 1, "name": "Alice"},
        {"id": 2, "name": "Bob"},
    }
    _ = excelutil.OutputMapDataForStruct[UserVO](rows, "用户表", "users.xlsx", w)
}
```

`OutputMapDataForStruct` 默认使用 `TableHeaderBlueStyle` + `TableBodyBlueStyle`，也可以用 `OutputMapDataForStructWithStyles` 自定义 header/body 风格。

### 3. 高级用法（自定义列与拦截器）

以下示例展示了如何：
- 手动定义列并自定义值逻辑。
- 使用流式写入 (`UseStream`)。
- 使用拦截器每 10 行插入一行“小结”，并合并单元格。

```go
func main() {
    // 1. 准备数据
    users := []User{...}

    // 2. 定义累计变量（用于小结）
    var processedCount int

    // 3. 构建导出器
    err := excelkit.New[User]().
        FromSlice(users).
        UseStream(). // 开启流式写入
        Sheet("用户表").
            Column("ID").Value(func(u User) any {
                if u.IsSummary { return "小结" } // 特殊处理小结行
                return u.ID
            }).End().
            Column("姓名").Value(func(u User) any {
                if u.IsSummary { return u.SummaryCount }
                return u.Name
            }).End().
            Column("邮箱").Value(func(u User) any { return u.Email }).End().
            Column("状态").Value(func(u User) any { return u.Status }).End().
            Column("创建时间").Value(func(u User) any { return u.CreatedAt }).End().
        EndSheet().
        // 添加拦截器
        AddInterceptor(func(row User, rowIndex int) (bool, []User, []MergeRange[User]) {
            processedCount++
            extraRows := []User{}
            mergeRanges := []MergeRange[User]{}

            // 每 10 行插入小结
            if processedCount > 1 && (processedCount-1)%10 == 0 {
                summary := User{
                    IsSummary:    true,
                    SummaryCount: processedCount - 1,
                }
                extraRows = append(extraRows, summary)

                // 合并单元格：从第 2 列到第 5 列
                mergeRanges = append(mergeRanges, MergeRange[User]{
                    StartRow: rowIndex,
                    EndRow:   rowIndex,
                    StartCol: 2,
                    EndCol:   5,
                    RowData:  summary,
                    Style:    excelkit.BlueSummaryStyle(), // 使用预定义样式
                })
            }
            return true, extraRows, mergeRanges
        }).
        Save("users_advanced.xlsx")

    if err != nil {
        panic(err)
    }
}
```

#### 初始样式（HeaderStyle / SheetDefaultStyle）

可以为表头行设置统一样式，并为整张表的数据单元格设置默认样式（会被列样式或合并区域样式覆盖）：

```go
err := excelkit.New[User]().
    FromSlice(users).
    UseStream().
    Sheet("用户表").
        HeaderStyle(excelkit.BorderedHeaderStyle()).
        SheetDefaultStyle(excelkit.BorderedStyle()).
        Column("ID").Value(func(u User) any { return u.ID }).End().
        Column("姓名").Value(func(u User) any { return u.Name }).
            Style(func(u User) *excelkit.Style { return excelkit.GreenStyle() }).End().
    EndSheet().
    Save("users_with_styles.xlsx")
```

#### 连续小结（两行，列合并）

下面展示每 10 条数据插入两行小结，并分别将两行小结在“姓名至创建时间”列（B..E）进行横向合并；第一行小结使用蓝底白字样式，第二行使用绿色样式：

```go
var processedCount int

err := excelkit.New[User]().
    FromSlice(users).
    UseStream().
    Sheet("用户表").
        Column("ID").Value(func(u User) any {
            if u.IsSummary { return "小结" }
            return u.ID
        }).End().
        Column("姓名").Value(func(u User) any {
            if u.IsSummary { return u.SummaryCount }
            return u.Name
        }).End().
        Column("邮箱").Value(func(u User) any { return u.Email }).End().
        Column("状态").Value(func(u User) any { return u.Status }).End().
        Column("创建时间").Value(func(u User) any { return u.CreatedAt }).End().
    EndSheet().
    AddInterceptor(func(row User, rowIndex int) (bool, []User, []excelkit.MergeRange[User]) {
        processedCount++
        extra := []User{}
        merges := []excelkit.MergeRange[User]{}

        if processedCount > 1 && (processedCount-1)%10 == 0 {
            s1 := User{IsSummary: true, SummaryCount: processedCount - 1}
            s2 := User{IsSummary: true}
            extra = append(extra, s1, s2)

            merges = append(merges,
                excelkit.MergeRange[User]{
                    StartRow: rowIndex, EndRow: rowIndex,
                    StartCol: 2, EndCol: 5,
                    RowData: s1, Style: excelkit.BlueSummaryStyle(),
                },
                excelkit.MergeRange[User]{
                    StartRow: rowIndex + 1, EndRow: rowIndex + 1,
                    StartCol: 2, EndCol: 5,
                    RowData: s2, Style: excelkit.GreenStyle(),
                },
            )
        }
        return true, extra, merges
    }).
    Save("users_advanced_double_summary.xlsx")

if err != nil {
    panic(err)
}
```

### 4. Web 导出（浏览器下载）

ExcelKit 提供了便捷的 `Download` 方法，可直接将 Excel 写入 `http.ResponseWriter` 并自动设置 `Content-Disposition` 等响应头。

```go
func DownloadHandler(w http.ResponseWriter, r *http.Request) {
    users := []User{...}

    // 可选：自定义响应头
    headers := http.Header{}
    headers.Set("X-Custom-Header", "ExcelKit")

    err := excelkit.New[User]().
        FromSlice(users).
        AutoSheet("excel", "用户表").EndSheet().
        Download(w, "users.xlsx", headers) // 自动设置 header 并写入

    if err != nil {
        http.Error(w, err.Error(), http.StatusInternalServerError)
    }
}
```

## 核心 API

- `New[T]()`: 创建一个新的导出构建器。
- `FromSlice([]T)`: 设置切片数据源。
- `UseStream()`: 启用流式写入模式（推荐用于大数据导出）。
- `Sheet(name)`: 开始定义一个 Sheet。
- `AutoSheet(tag, name)`: 根据 Struct Tag 自动生成 Sheet。
- `HeaderStyle(*Style)`: 设置表头样式（作用于第 1 行）。
- `SheetDefaultStyle(*Style)`: 设置整张表数据默认样式（会被列样式/合并区域样式覆盖）。
- `Column(header)`: 定义一列。
    - `.Value(fn)`: 定义该列取值逻辑。
    - `.Width(w)`: 定义列宽。
    - `.Index(idx)`: 指定 Excel 列位置（1-based，0 表示自动追加末尾）。
    - `.Style(fn)`: 定义动态样式。
- `AddInterceptor(fn)`: 添加行拦截器，用于复杂的行插入和合并逻辑。
- `Save(filename)`: 执行导出并保存文件。
- `Write(io.Writer)`: 将 Excel 内容写入任意 Writer。
- `Download(http.ResponseWriter, filename, ...headers)`: 辅助方法，设置下载响应头并写入 ResponseWriter；默认 `Content-Type` 为 xlsx MIME，自定义 Header 可覆盖；中文文件名走 `filename*`。
- `FromChan` / `FromSource` / `MaxRows`：边查边写与行数上限；**channel 源不可多 Sheet Reset**。
- 多 Sheet：同一 `FromSlice` 数据源会在每个 Sheet 写入前自动 `Reset`（需实现 `ResettableSource`，`SliceSource` 已支持）。
- `.Width(w)`: 设置列宽（流式模式下须在写行前生效，库内已保证顺序）。

### 能力边界

| 场景 | 建议 |
| --- | --- |
| 大表导出 | `UseStream()` + 必要时 `MaxRows` |
| 边查边写 | `FromChan`（单 Sheet）或自定义 `DataSource` |
| 多 Sheet 同数据 | 只用 `FromSlice`（可 Reset） |

## excelutil 使用

`excelutil` 适用于数据源是 `[]map[string]any`（例如 DB/JSON 查询结果）的场景：用结构体 tag 描述列（`json` 作为 key，`excel` 作为表头），再把 map 数据快速导出为 Excel。

列解析 / `MergeColumns` / 嵌套取值已抽到共享库 [`kitutil`](../kitutil)；`excelutil` 保持原 API 不变。

### 1) 基础用法（HTTP 下载）

```go
type UserRow struct {
	ID   int64  `json:"id" excel:"ID"`
	Name string `json:"name" excel:"姓名"`
}

func DownloadHandler(w http.ResponseWriter, r *http.Request) error {
	rows := []map[string]any{
		{"id": 1, "name": "Alice"},
		{"id": 2, "name": "Bob"},
	}

	return excelutil.OutputMapDataForStruct[UserRow](rows, "用户表", "users.xlsx", w)
}
```

### 2) 字段自定义 / 替换（覆盖表头、格式化、虚拟列、排序与位置控制）

**Order**：控制 `MergeColumns` 合并后的相对排列顺序，优先级小的靠前。  
**Index**：控制最终 Excel 列位置（1-based），0 表示自动追加末尾。两者可同时使用，一般只用 `Index` 即可精准定位。

```go
type UserRow struct {
	ID   int64  `json:"id" excel:"ID"`
	Name string `json:"name" excel:"姓名"`
}

func DownloadHandler(w http.ResponseWriter, r *http.Request) error {
	rows := []map[string]any{
		{"id": 1, "name": "Alice"},
		{"id": 2, "name": "Bob"},
	}

	idx := 0
	return excelutil.OutputMapDataForStructWithStyles[UserRow](
		rows,
		"用户表",
		"users.xlsx",
		w,
		excelkit.TableHeaderBlueStyle(),
		excelkit.TableBodyBlueStyle(),
		excelutil.Col("_index").Header("序号").Order(-1).Index(1).Format(func(m map[string]any) any {
			idx++
			return idx
		}).Build(),
		excelutil.Col("name").Header("姓名(脱敏)").Format(func(m map[string]any) any {
			v, _ := m["name"].(string)
			if v == "" {
				return ""
			}
			return v[:1] + "**"
		}).Build(),
	)
}
```

### 3) 嵌套字段 key（例如 user.profile.name）

`excelutil` 支持 `Key: "a.b.c"` 的点路径取值（map 内层也需要是 `map[string]any`）：

```go
type UserRow struct {
	ID int64 `json:"id" excel:"ID"`
}

func DownloadHandler(w http.ResponseWriter, r *http.Request) error {
	rows := []map[string]any{
		{"id": 1, "user": map[string]any{"profile": map[string]any{"name": "Alice"}}},
		{"id": 2, "user": map[string]any{"profile": map[string]any{"name": "Bob"}}},
	}

	return excelutil.OutputMapDataForStruct[UserRow](
		rows,
		"用户表",
		"users.xlsx",
		w,
		excelutil.Col("user.profile.name").Header("姓名").Build(),
	)
}
```

## License

MIT
