# csv2xlsx

一个基于 Rust 的控制台实用程序，用于将 CSV 文件转换为 Microsoft Excel 格式 (.xlsx)。

## 功能

- **自动检测**：自动检测字符编码、字段分隔符和引号字符。
- **支持表头**：默认使用第一行作为字段名，并以粗体显示。
- **动态工作表命名**：Excel 工作表根据输入的 CSV 文件名自动命名。
- **Excel 限制**：处理超过 Excel 最大限制（1,048,576 行和 16,384 列）的文件，并发出警告和截断。
- **可自定义格式**：支持自动调整列宽和可选的表格样式。
- **类型推断**：自动推断数字数据类型，以确保在 Excel 中正确格式化。

## 安装

要构建此实用程序，请确保您已安装 Rust 并运行：

```bash
cargo build --release
```

可执行文件将位于 `target/release/csv2xlsx`。

## 使用方法

基本用法（默认粗体标题和自动调整列宽）：

```bash
./csv2xlsx input.csv output.xlsx
```

要应用特定的表格样式：

```bash
./csv2xlsx input.csv --table-style medium
```

如果未指定输出文件，则默认为 `input.xlsx`。

### 选项

| 选项 | 缩写 | 描述 |
|--------|-----------|-------------|
| `--delimiter` | `-d` | 显式设置字段分隔符（例如 `,`, `;`, `	`）。 |
| `--quote-char`| `-q` | 显式设置引号字符（例如 `"`）。 |
| `--encoding` | `-e` | 显式设置字符编码（例如 `utf-8`, `latin1`）。 |
| `--no-header` | | 将第一行视为数据而不是列标题。 |
| `--escape-char`| `-x` | 设置转义字符。 |
| `--skip-lines` | `-s` | 在文件开头跳过的行数。 |
| `--table-style`| | 应用标准的 Excel 表格样式。可选：`light`, `medium`, `dark`。 |
| `--help` | `-h` | 显示帮助信息。 |

### 示例

转换一个分号分隔的文件：

```bash
./csv2xlsx data.csv data.xlsx --delimiter ";"
```

转换文件并应用深色表格主题：

```bash
./csv2xlsx data.csv --table-style dark
```

## 许可证

MIT
