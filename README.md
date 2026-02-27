# csv2xlsx

A Rust-based console utility to convert CSV files to Microsoft Excel format (.xlsx).

## Features

- **Auto-detection**: Automatically detects character encoding, field delimiter, and quote character.
- **Header Support**: Uses the first line as field names by default, formatting them in bold.
- **Dynamic Sheet Naming**: The Excel worksheet is automatically named after the input CSV file.
- **Excel Limits**: Handles files larger than Excel's maximum limits (1,048,576 rows and 16,384 columns) with a warning and truncation.
- **Customizable Formatting**: Supports auto-fitting column widths and optional table styles.
- **Type Inference**: Automatically infers numeric data types to ensure proper formatting in Excel.

## Installation

To build the utility, ensure you have Rust installed and run:

```bash
cargo build --release
```

The executable will be available at `target/release/csv2xlsx`.

## Usage

Basic usage (bold header and auto-sized columns by default):

```bash
./csv2xlsx input.csv output.xlsx
```

To apply a specific table style:

```bash
./csv2xlsx input.csv --table-style medium
```

If the output file is not specified, it will default to `input.xlsx`.

### Options

| Option | Shorthand | Description |
|--------|-----------|-------------|
| `--delimiter` | `-d` | Explicitly set the field separator (e.g., `,`, `;`, `\t`). |
| `--quote-char`| `-q` | Explicitly set the quote character (e.g., `"`). |
| `--encoding` | `-e` | Explicitly set the character encoding (e.g., `utf-8`, `latin1`). |
| `--no-header` | | Treat the first row as data instead of column headers. |
| `--escape-char`| `-x` | Set the escape character. |
| `--skip-lines` | `-s` | Number of lines to skip at the beginning of the file. |
| `--table-style`| | Apply a standard Excel table style. Choices: `light`, `medium`, `dark`. |
| `--help` | `-h` | Show help message. |

### Examples

Convert a semicolon-separated file:

```bash
./csv2xlsx data.csv data.xlsx --delimiter ";"
```

Convert a file and apply a dark table theme:

```bash
./csv2xlsx data.csv --table-style dark
```

## License

MIT
