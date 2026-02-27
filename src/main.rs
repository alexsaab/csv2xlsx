use anyhow::{anyhow, Context, Result};
use clap::{Parser, ValueEnum};
use csv_sniffer::metadata::Quote;
use encoding_rs::Encoding;
use rust_xlsxwriter::{Format, Table, TableStyle, Workbook};
use std::fs::File;
use std::io::{Cursor, Read};
use std::path::{Path, PathBuf};

const MAX_ROWS: usize = 1_048_576;
const MAX_COLS: usize = 16_384;

#[derive(Parser, Debug)]
#[command(author, version, about = "CSV to XLSX converter")]
struct Args {
    /// Input CSV file
    input: PathBuf,

    /// Output XLSX file
    output: Option<PathBuf>,

    /// Character delimiter (auto-detected if not provided)
    #[arg(short, long)]
    delimiter: Option<char>,

    /// Quote character (auto-detected if not provided)
    #[arg(short, long)]
    quote_char: Option<char>,

    /// Character encoding (auto-detected if not provided)
    #[arg(short, long)]
    encoding: Option<String>,

    /// Treat the first row as data instead of header
    #[arg(long)]
    no_header: bool,

    /// Escape character
    #[arg(short, long)]
    escape_char: Option<char>,

    /// Number of lines to skip at the beginning
    #[arg(short, long, default_value_t = 0)]
    skip_lines: usize,

    /// Apply a standard Excel table style
    #[arg(long)]
    table_style: Option<TableStyleCli>,
}

#[derive(ValueEnum, Clone, Debug)]
enum TableStyleCli {
    Light,
    Medium,
    Dark,
}

fn detect_encoding(path: &Path) -> Result<&'static Encoding> {
    let mut file = File::open(path)?;
    let mut buffer = vec![0; 4096];
    let n = file.read(&mut buffer)?;
    buffer.truncate(n);

    let mut detector = chardetng::EncodingDetector::new();
    detector.feed(&buffer, n == 0);
    Ok(detector.guess(None, true))
}

fn truncate_chars(s: &str, max_chars: usize) -> &str {
    match s.char_indices().nth(max_chars) {
        None => s, // The string is shorter than or equal to max_chars
        Some((idx, _)) => &s[..idx], // Slice up to the byte index of the Nth char
    }
}

fn main() -> Result<()> {
    let args = Args::parse();

    let output_path = match &args.output {
        Some(p) => p.clone(),
        None => {
            let mut p = args.input.clone();
            p.set_extension("xlsx");
            p
        }
    };

    println!("Processing {}...", args.input.display());

    // 1. Detect encoding
    let encoding = if let Some(ref enc_name) = args.encoding {
        Encoding::for_label(enc_name.as_bytes())
            .context("Invalid encoding provided")?
    } else {
        detect_encoding(&args.input)?
    };
    println!("Detected encoding: {}", encoding.name());

    // 2. Read and decode file
    let mut file = File::open(&args.input)?;
    let mut buffer = Vec::new();
    file.read_to_end(&mut buffer)?;
    let (decoded, _, _) = encoding.decode(&buffer);

    // 3. Skip lines if requested
    let csv_content = if args.skip_lines > 0 {
        decoded.lines().skip(args.skip_lines).collect::<Vec<_>>().join("\n")
    } else {
        decoded.to_string()
    };

    // 4. Sniff metadata if needed
    let metadata = if args.delimiter.is_none() || args.quote_char.is_none() {
        let mut sniffer = csv_sniffer::Sniffer::new();
        let cursor = Cursor::new(csv_content.as_bytes());
        sniffer.sniff_reader(cursor).ok()
    } else {
        None
    };

    let mut delimiter = args.delimiter.unwrap_or_else(|| {
        metadata.as_ref().map(|m| m.dialect.delimiter as char).unwrap_or(',')
    });

    if args.delimiter.is_none() && delimiter.is_alphanumeric() {
        println!("Warning: Auto-detected delimiter '{}' is alphanumeric. Falling back to ','.", delimiter);
        delimiter = ',';
    }

    let quote_char = match args.quote_char {
        Some(c) => c as u8,
        None => {
            match metadata.as_ref().map(|m| m.dialect.quote.clone()) {
                Some(Quote::Some(c)) => c,
                _ => b'\"',
            }
        }
    };

    let has_headers = if args.no_header {
        false
    } else {
        metadata.as_ref().map(|m| m.dialect.header.has_header_row).unwrap_or(true)
    };

    println!("Using delimiter: '{}', quote char: '{}', has_headers: {}", delimiter, quote_char as char, has_headers);

    // 5. Parse CSV
    let mut reader_builder = csv::ReaderBuilder::new();
    reader_builder
        .delimiter(delimiter as u8)
        .quote(quote_char)
        .double_quote(true)
        .has_headers(has_headers)
        .escape(args.escape_char.map(|c| c as u8))
        .flexible(true);

    let mut rdr = reader_builder.from_reader(csv_content.as_bytes());

    // 6. Create Excel Workbook
    let mut workbook = Workbook::new();
    let sheet_name = truncate_chars(args.input.file_stem().and_then(|s| s.to_str()).unwrap_or("Sheet1"), 31); // Important Excel worksheet name not more than 31 characters
    let worksheet = workbook.add_worksheet().set_name(sheet_name)?;


    let mut row_idx: u32 = 0;
    let mut row_limit_reached = false;
    let mut col_limit_reached = false;
    let mut max_cols_found = 0;

    let bold = Format::new().set_bold();

    if has_headers {
        worksheet.set_row_format(0, &bold)?;
        let headers = rdr.headers().map_err(|e| anyhow!("Failed to read CSV headers: {}", e))?;
        for (i, header) in headers.iter().enumerate() {
            if i >= MAX_COLS {
                col_limit_reached = true;
                break;
            }
            worksheet.write(0, i as u16, header).map_err(|e| anyhow!("Failed to write header: {}", e))?;
            if i + 1 > max_cols_found {
                max_cols_found = i + 1;
            }
        }
        row_idx = 1;
    }

    for result in rdr.records() {
        if row_idx as usize >= MAX_ROWS {
            row_limit_reached = true;
            break;
        }

        let record = result.map_err(|e| anyhow!("Failed to read CSV record: {}", e))?;
        for (i, field) in record.iter().enumerate() {
            if i >= MAX_COLS {
                col_limit_reached = true;
                continue;
            }
            if let Ok(num) = field.parse::<f64>() {
                 worksheet.write(row_idx, i as u16, num)?;
            } else {
                worksheet.write(row_idx, i as u16, field)?;
            }
            if i + 1 > max_cols_found {
                max_cols_found = i + 1;
            }
        }
        row_idx += 1;
    }

    // 7. Apply Post-processing
    if let Some(style) = args.table_style {
        if row_idx > 0 && max_cols_found > 0 {
            let table_style = match style {
                TableStyleCli::Light => TableStyle::Light10,
                TableStyleCli::Medium => TableStyle::Medium9,
                TableStyleCli::Dark => TableStyle::Dark5,
            };
            let table = Table::new().set_style(table_style);
            worksheet.add_table(0, 0, row_idx - 1, (max_cols_found - 1) as u16, &table)?;
        }
    }

    worksheet.autofit();

    if row_limit_reached {
        eprintln!("Warning: Input file exceeds maximum row limit of {}. Truncating.", MAX_ROWS);
    }
    if col_limit_reached {
        eprintln!("Warning: Input file exceeds maximum column limit of {}. Truncating.", MAX_COLS);
    }

    workbook.save(&output_path).map_err(|e| anyhow!("Failed to save workbook: {}", e))?;
    println!("Successfully saved to {}", output_path.display());

    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;
    use tempfile::NamedTempFile;

    #[test]
    fn test_simple_csv() -> Result<()> {
        let mut tmp_file = NamedTempFile::new()?;
        writeln!(tmp_file, "name,age\nAlice,30\nBob,25")?;
        
        let encoding = detect_encoding(tmp_file.path())?;
        assert_eq!(encoding.name(), "UTF-8");

        Ok(())
    }

    #[test]
    fn test_xlsx_generation() -> Result<()> {
        let mut workbook = Workbook::new();
        let worksheet = workbook.add_worksheet();
        worksheet.write(0, 0, "Header")?;
        worksheet.write(1, 0, 123.45)?;
        
        let result = workbook.save_to_buffer();
        assert!(result.is_ok());
        assert!(!result.unwrap().is_empty());
        Ok(())
    }
}
