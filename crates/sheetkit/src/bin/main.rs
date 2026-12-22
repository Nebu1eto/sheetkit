use std::ffi::OsString;
use std::fmt::Write as FmtWrite;
use std::io::{IsTerminal, Write as IoWrite};
use std::path::{Path, PathBuf};
use std::process;

use clap::error::{ContextKind, ContextValue, ErrorKind};
use clap::{Parser, Subcommand, ValueEnum};
use sheetkit::{OpenOptions, Trust, Workbook};
use sheetkit_core::save::{write_file_atomic, SaveSymlinkPolicy};

mod output;

use output::{
    append_terminal_safe_cell, cell_value_json, info_json, is_invisible_format,
    is_terminal_control, json_bytes, rows_json, terminal_safe, terminal_safe_cell_len,
    terminal_safe_csv, TerminalOutput, MAX_CLI_OUTPUT_BYTES,
};

#[derive(Parser)]
#[command(
    name = "sheetkit",
    version,
    about = "Excel (.xlsx) file toolkit",
    long_about = "A command-line tool for reading, writing, and converting Excel (.xlsx) files."
)]
struct Cli {
    /// Treat the input file as coming from a trusted source and lift
    /// SheetKit's default quantity limits.
    #[arg(long, global = true)]
    trusted: bool,
    #[command(subcommand)]
    command: Commands,
}

#[derive(Subcommand)]
enum Commands {
    /// Show workbook information (sheets, dimensions, properties).
    Info {
        /// Path to the .xlsx file.
        file: PathBuf,
        /// Output format.
        #[arg(short, long, default_value = "text")]
        format: HumanOutputFormat,
    },
    /// List all sheet names in the workbook.
    Sheets {
        /// Path to the .xlsx file.
        file: PathBuf,
        /// Output format.
        #[arg(short, long, default_value = "text")]
        format: HumanOutputFormat,
    },
    /// Read and display sheet data.
    Read {
        /// Path to the .xlsx file.
        file: PathBuf,
        /// Sheet name to read. Defaults to the active sheet.
        #[arg(short, long)]
        sheet: Option<String>,
        /// Output format.
        #[arg(short, long, default_value = "table")]
        format: OutputFormat,
        /// Formula handling for CSV fields.
        #[arg(long, default_value = "spreadsheet-safe")]
        csv_formula_policy: CliCsvFormulaPolicy,
    },
    /// Get a single cell value.
    Get {
        /// Path to the .xlsx file.
        file: PathBuf,
        /// Sheet name.
        sheet: String,
        /// Cell reference (e.g. A1, B2).
        cell: String,
        /// Output format.
        #[arg(short, long, default_value = "text")]
        format: HumanOutputFormat,
    },
    /// Set a cell value and write to a new file.
    Set {
        /// Path to the input .xlsx file.
        file: PathBuf,
        /// Sheet name.
        sheet: String,
        /// Cell reference (e.g. A1, B2).
        cell: String,
        /// Value to set.
        #[arg(allow_negative_numbers = true)]
        value: String,
        /// Output file path.
        #[arg(short, long)]
        output: PathBuf,
    },
    /// Convert a sheet to another format.
    Convert {
        /// Path to the .xlsx file.
        file: PathBuf,
        /// Target format.
        #[arg(short, long)]
        format: ConvertFormat,
        /// Output file path.
        #[arg(short, long)]
        output: PathBuf,
        /// Sheet name. Defaults to the active sheet.
        #[arg(short, long)]
        sheet: Option<String>,
        /// Formula handling for CSV fields.
        #[arg(long, default_value = "spreadsheet-safe")]
        csv_formula_policy: CliCsvFormulaPolicy,
    },
}

#[derive(Clone, ValueEnum)]
enum OutputFormat {
    /// Tab-separated table output.
    Table,
    /// Comma-separated values.
    Csv,
    /// Structured JSON.
    Json,
}

#[derive(Clone, ValueEnum)]
enum HumanOutputFormat {
    /// Terminal-safe human-readable text.
    Text,
    /// Structured JSON.
    Json,
}

#[derive(Clone, ValueEnum)]
enum ConvertFormat {
    /// Comma-separated values.
    Csv,
}

#[derive(Clone, Copy, ValueEnum)]
enum CliCsvFormulaPolicy {
    /// Neutralize formula-capable textual fields for spreadsheet use.
    SpreadsheetSafe,
    /// Preserve formula-capable text for non-spreadsheet exchange.
    RawExchange,
}

impl From<CliCsvFormulaPolicy> for sheetkit::CsvFormulaPolicy {
    fn from(value: CliCsvFormulaPolicy) -> Self {
        match value {
            CliCsvFormulaPolicy::SpreadsheetSafe => Self::SpreadsheetSafe,
            CliCsvFormulaPolicy::RawExchange => Self::RawExchange,
        }
    }
}

fn main() {
    let args: Vec<OsString> = std::env::args_os().collect();
    let cli = match Cli::try_parse_from(&args) {
        Ok(cli) => cli,
        Err(mut error) => {
            let is_display = matches!(
                error.kind(),
                ErrorKind::DisplayHelp | ErrorKind::DisplayVersion
            );
            if !is_display {
                sanitize_clap_error_context(&mut error);
            }
            let message = terminal_safe_clap_message(&error.to_string());
            if is_display {
                let _ = std::io::stdout().lock().write_all(message.as_bytes());
            } else {
                let _ = std::io::stderr().lock().write_all(message.as_bytes());
            }
            process::exit(error.exit_code());
        }
    };
    let trusted = cli.trusted;
    let output = match cli.command {
        Commands::Set { .. } | Commands::Convert { .. } => CliOutput::File,
        _ => CliOutput::Terminal,
    };
    if let Err(e) = run(cli) {
        let message = format!("Error: {}\n", terminal_safe(&e.to_string()));
        let _ = std::io::stderr().lock().write_all(message.as_bytes());
        if !trusted && trusted_lifts_limit(e.as_ref(), output) {
            let _ = std::io::stderr()
                .lock()
                .write_all(TRUSTED_RERUN_HINT.as_bytes());
        }
        process::exit(1);
    }
}

const TRUSTED_RERUN_HINT: &str =
    "hint: if the file comes from a trusted source, rerun with --trusted\n";

/// Returns true when rerunning an untrusted command with `--trusted` would
/// lift the limit that `error` reports. Terminal commands keep their CLI
/// output caps when trusted; file commands lose the CLI traversal cap as
/// well as every untrusted default limit.
fn trusted_lifts_limit(error: &(dyn std::error::Error + 'static), output: CliOutput) -> bool {
    use sheetkit::{ResourceCategory as C, ResourceDimension as D, ResourceOperation as O};

    let Some(metadata) = error
        .downcast_ref::<sheetkit::Error>()
        .and_then(sheetkit::Error::resource_metadata)
    else {
        return false;
    };
    let cli_traversal_cap = matches!(
        (
            metadata.operation(),
            metadata.category(),
            metadata.dimension()
        ),
        (
            O::DataTraverse,
            C::Traversal,
            D::OutputBytes | D::RetainedBytes
        )
    ) && metadata.limit() == MAX_CLI_OUTPUT_BYTES;
    match output {
        CliOutput::File => metadata.suggests_trust() || cli_traversal_cap,
        CliOutput::Terminal => {
            let cli_output_cap =
                metadata.operation() == O::Export && metadata.dimension() == D::OutputBytes;
            metadata.suggests_trust() && !cli_output_cap && !cli_traversal_cap
        }
    }
}

fn sanitize_clap_error_context(error: &mut clap::Error) {
    const UNTRUSTED_CONTEXTS: &[ContextKind] = &[
        ContextKind::InvalidSubcommand,
        ContextKind::InvalidArg,
        ContextKind::PriorArg,
        ContextKind::InvalidValue,
        ContextKind::SuggestedCommand,
        ContextKind::SuggestedSubcommand,
        ContextKind::SuggestedArg,
        ContextKind::SuggestedValue,
        ContextKind::TrailingArg,
        ContextKind::Suggested,
        ContextKind::Custom,
    ];

    for kind in UNTRUSTED_CONTEXTS {
        let replacement = match error.get(*kind) {
            Some(ContextValue::String(value)) => Some(ContextValue::String(terminal_safe(value))),
            Some(ContextValue::Strings(values)) => Some(ContextValue::Strings(
                values.iter().map(|value| terminal_safe(value)).collect(),
            )),
            Some(ContextValue::StyledStr(value)) => {
                Some(ContextValue::String(terminal_safe(&value.to_string())))
            }
            Some(ContextValue::StyledStrs(values)) => Some(ContextValue::Strings(
                values
                    .iter()
                    .map(|value| terminal_safe(&value.to_string()))
                    .collect(),
            )),
            _ => None,
        };
        if let Some(replacement) = replacement {
            error.insert(*kind, replacement);
        }
    }
}

fn terminal_safe_clap_message(message: &str) -> String {
    let mut output = String::with_capacity(message.len());
    for character in message.chars() {
        if character == '\n' {
            output.push(character);
        } else if is_terminal_control(character) {
            let code = u32::from(character);
            write!(output, "\\x{code:02X}").expect("writing to a String cannot fail");
        } else if is_invisible_format(character) {
            let code = u32::from(character);
            write!(output, "\\u{{{code:04X}}}").expect("writing to a String cannot fail");
        } else {
            output.push(character);
        }
    }
    output
}

fn run(cli: Cli) -> Result<(), Box<dyn std::error::Error>> {
    let trust = if cli.trusted {
        Trust::Trusted
    } else {
        Trust::Untrusted
    };
    match cli.command {
        Commands::Info { file, format } => cmd_info(&file, &format, trust),
        Commands::Sheets { file, format } => cmd_sheets(&file, &format, trust),
        Commands::Read {
            file,
            sheet,
            format,
            csv_formula_policy,
        } => cmd_read(
            &file,
            sheet.as_deref(),
            &format,
            csv_formula_policy.into(),
            trust,
        ),
        Commands::Get {
            file,
            sheet,
            cell,
            format,
        } => cmd_get(&file, &sheet, &cell, &format, trust),
        Commands::Set {
            file,
            sheet,
            cell,
            value,
            output,
        } => cmd_set(&file, &sheet, &cell, &value, &output, trust),
        Commands::Convert {
            file,
            format,
            output,
            sheet,
            csv_formula_policy,
        } => cmd_convert(
            &file,
            sheet.as_deref(),
            &format,
            &output,
            csv_formula_policy.into(),
            trust,
        ),
    }
}

/// Opens `file` with the trust level selected on the command line.
fn open_workbook(file: &Path, trust: Trust) -> sheetkit::Result<Workbook> {
    Workbook::open_with_options(file, &OpenOptions::new().trust(trust))
}

fn cmd_info(
    file: &Path,
    format: &HumanOutputFormat,
    trust: Trust,
) -> Result<(), Box<dyn std::error::Error>> {
    let wb = open_workbook(file, trust)?;
    let sheets = wb.sheet_names();
    let active = wb.get_active_sheet();
    let props = wb.get_doc_props();

    if matches!(format, HumanOutputFormat::Json) {
        write_json(&info_json(file, &sheets, active, &props))?;
        return Ok(());
    }

    let mut output = TerminalOutput::new(MAX_CLI_OUTPUT_BYTES);
    output.push_literal("File: ")?;
    output.push_safe(&file.to_string_lossy())?;
    output.push_literal("\nSheets: ")?;
    output.push_literal(&sheets.len().to_string())?;
    output.push_literal("\n")?;
    for (i, name) in sheets.iter().enumerate() {
        let marker = if *name == active { " (active)" } else { "" };
        output.push_literal("  ")?;
        output.push_literal(&(i + 1).to_string())?;
        output.push_literal(": ")?;
        output.push_safe(name)?;
        output.push_literal(marker)?;
        output.push_literal("\n")?;
    }

    if let Some(title) = &props.title {
        if !title.is_empty() {
            output.push_literal("Title: ")?;
            output.push_safe(title)?;
            output.push_literal("\n")?;
        }
    }
    if let Some(creator) = &props.creator {
        if !creator.is_empty() {
            output.push_literal("Creator: ")?;
            output.push_safe(creator)?;
            output.push_literal("\n")?;
        }
    }
    if let Some(modified) = &props.modified {
        if !modified.is_empty() {
            output.push_literal("Modified: ")?;
            output.push_safe(modified)?;
            output.push_literal("\n")?;
        }
    }
    write_stdout(&output.finish())
}

fn cmd_sheets(
    file: &Path,
    format: &HumanOutputFormat,
    trust: Trust,
) -> Result<(), Box<dyn std::error::Error>> {
    let wb = open_workbook(file, trust)?;
    let sheets = wb.sheet_names();
    if matches!(format, HumanOutputFormat::Json) {
        write_json(&sheets)?;
        return Ok(());
    }
    let mut output = TerminalOutput::new(MAX_CLI_OUTPUT_BYTES);
    for name in sheets {
        output.push_safe(name)?;
        output.push_literal("\n")?;
    }
    write_stdout(&output.finish())
}

fn cmd_read(
    file: &Path,
    sheet: Option<&str>,
    format: &OutputFormat,
    csv_formula_policy: sheetkit::CsvFormulaPolicy,
    trust: Trust,
) -> Result<(), Box<dyn std::error::Error>> {
    let wb = open_workbook(file, trust)?;
    let sheet_name = sheet.unwrap_or_else(|| wb.get_active_sheet());
    let rows = wb.get_rows_with_limits(sheet_name, cli_row_limits(&wb, CliOutput::Terminal)?)?;

    if matches!(format, OutputFormat::Csv) {
        let csv = sheetkit::serialize_csv_with_policy(&rows, csv_formula_policy)?;
        return write_stdout(&csv_for_stdout(csv, std::io::stdout().is_terminal())?);
    }
    if matches!(format, OutputFormat::Json) {
        write_json(&rows_json(&rows))?;
        return Ok(());
    }
    if rows.is_empty() {
        return Ok(());
    }

    // Determine the maximum column index to produce a dense grid.
    let max_col = rows
        .iter()
        .flat_map(|(_, cells)| cells.iter().map(|(c, _)| *c))
        .max()
        .unwrap_or(0);

    let output = render_table(&rows, max_col, MAX_CLI_OUTPUT_BYTES)?.0;
    write_stdout(output.as_bytes())
}

fn render_table(
    rows: &[(u32, Vec<(u32, sheetkit::CellValue)>)],
    max_column: u32,
    limit: u64,
) -> sheetkit::Result<(String, usize)> {
    let output_bytes = measure_table_output(rows, max_column, limit)?;
    let capacity = usize::try_from(output_bytes)
        .map_err(|_| sheetkit::Error::Internal("table output is not addressable".to_string()))?;
    let mut output = String::new();
    output
        .try_reserve_exact(capacity)
        .map_err(|_| sheetkit::Error::Internal("table output allocation failed".to_string()))?;
    let mut work = 0usize;
    for (_, cells) in rows {
        let mut previous_column = 0u32;
        for (column, _) in cells {
            if *column <= previous_column {
                return Err(sheetkit::Error::Internal(
                    "table cell coordinates must be strictly increasing and unique".to_string(),
                ));
            }
            previous_column = *column;
        }

        let mut cell_index = 0usize;
        for column in 1..=max_column {
            work = work.saturating_add(1);
            if column > 1 {
                output.push('\t');
            }
            if let Some((cell_column, value)) = cells.get(cell_index) {
                if *cell_column == column {
                    work = work.saturating_add(1);
                    append_terminal_safe_cell(&mut output, value);
                    cell_index += 1;
                }
            }
        }
        output.push('\n');
    }
    Ok((output, work))
}

fn measure_table_output(
    rows: &[(u32, Vec<(u32, sheetkit::CellValue)>)],
    max_column: u32,
    limit: u64,
) -> sheetkit::Result<u64> {
    let structural_per_row = u64::from(max_column.saturating_sub(1)).saturating_add(1);
    let mut observed =
        structural_per_row.saturating_mul(u64::try_from(rows.len()).unwrap_or(u64::MAX));
    for (_, cells) in rows {
        let mut previous_column = 0u32;
        for (column, value) in cells {
            if *column <= previous_column {
                return Err(sheetkit::Error::Internal(
                    "table cell coordinates must be strictly increasing and unique".to_string(),
                ));
            }
            previous_column = *column;
            observed = observed.saturating_add(terminal_safe_cell_len(value));
        }
    }
    if observed > limit {
        return Err(sheetkit::ResourceLimitError::exceeded(
            sheetkit::ResourceOperation::Export,
            sheetkit::ResourceCategory::Output,
            sheetkit::ResourceDimension::OutputBytes,
            limit,
            observed,
            Some(sheetkit::ResourceStage::Serialize),
        )
        .map(sheetkit::Error::from)
        .unwrap_or_else(|| sheetkit::Error::Internal("invalid table output limit".to_string())));
    }
    Ok(observed)
}

fn cmd_get(
    file: &Path,
    sheet: &str,
    cell: &str,
    format: &HumanOutputFormat,
    trust: Trust,
) -> Result<(), Box<dyn std::error::Error>> {
    let wb = open_workbook(file, trust)?;
    let value =
        wb.get_cell_value_with_limits(sheet, cell, cli_row_limits(&wb, CliOutput::Terminal)?)?;
    if matches!(format, HumanOutputFormat::Json) {
        write_json(&cell_value_json(&value))?;
        return Ok(());
    }
    if !matches!(value, sheetkit::CellValue::Empty) {
        let mut output = TerminalOutput::new(MAX_CLI_OUTPUT_BYTES);
        output.push_cell_value(&value)?;
        output.push_literal("\n")?;
        return write_stdout(&output.finish());
    }
    Ok(())
}

fn cmd_set(
    file: &Path,
    sheet: &str,
    cell: &str,
    value: &str,
    output: &PathBuf,
    trust: Trust,
) -> Result<(), Box<dyn std::error::Error>> {
    let mut wb = open_workbook(file, trust)?;
    // Try to parse as number or bool; fall back to string.
    let cell_value = parse_cell_input(value);
    wb.set_cell_value(sheet, cell, cell_value)?;
    wb.save(output)?;
    Ok(())
}

fn cmd_convert(
    file: &Path,
    sheet: Option<&str>,
    format: &ConvertFormat,
    output: &Path,
    csv_formula_policy: sheetkit::CsvFormulaPolicy,
    trust: Trust,
) -> Result<(), Box<dyn std::error::Error>> {
    if is_same_file(file, output) {
        return Err(format!(
            "output {} is the input file; choose a different output path",
            output.display()
        )
        .into());
    }
    let wb = open_workbook(file, trust)?;
    let sheet_name = sheet.unwrap_or_else(|| wb.get_active_sheet());
    let rows = wb.get_rows_with_limits(sheet_name, cli_row_limits(&wb, CliOutput::File)?)?;

    match format {
        ConvertFormat::Csv => {
            let csv = if wb.trust() == Trust::Trusted {
                sheetkit::serialize_csv_with_limit(&rows, csv_formula_policy, u64::MAX)?
            } else {
                sheetkit::serialize_csv_with_policy(&rows, csv_formula_policy)?
            };
            publish_csv(output, &csv)?;
        }
    }

    Ok(())
}

/// Reports whether both paths name one existing file: equal canonical paths,
/// or on Unix the same device and inode (hard links).
fn is_same_file(first: &Path, second: &Path) -> bool {
    if let (Ok(first), Ok(second)) = (first.canonicalize(), second.canonicalize()) {
        if first == second {
            return true;
        }
    }
    #[cfg(unix)]
    {
        use std::os::unix::fs::MetadataExt as _;
        if let (Ok(first), Ok(second)) = (std::fs::metadata(first), std::fs::metadata(second)) {
            return first.dev() == second.dev() && first.ino() == second.ino();
        }
    }
    false
}

fn publish_csv(output: &Path, csv: &[u8]) -> Result<(), Box<dyn std::error::Error>> {
    write_file_atomic(output, csv, SaveSymlinkPolicy::Follow)?;
    Ok(())
}

fn write_json(value: &(impl serde::Serialize + ?Sized)) -> Result<(), Box<dyn std::error::Error>> {
    let bytes = json_bytes(value, MAX_CLI_OUTPUT_BYTES)?;
    write_stdout(&bytes)
}

/// Returns CSV bytes unchanged for pipes and files, and with terminal
/// controls escaped when stdout is an interactive terminal.
fn csv_for_stdout(csv: Vec<u8>, stdout_is_terminal: bool) -> sheetkit::Result<Vec<u8>> {
    if stdout_is_terminal {
        terminal_safe_csv(&csv, MAX_CLI_OUTPUT_BYTES)
    } else {
        Ok(csv)
    }
}

/// Where a command writes the rows it reads.
#[derive(Clone, Copy)]
enum CliOutput {
    /// Standard output, possibly a terminal (read, get).
    Terminal,
    /// A file named on the command line (convert).
    File,
}

/// Returns the traversal limits for reading rows from `wb`. Terminal output
/// keeps the CLI output cap in both trust modes; file output under Trusted
/// uses the workbook's own limits.
fn cli_row_limits(wb: &Workbook, output: CliOutput) -> sheetkit::Result<sheetkit::TraversalLimits> {
    let base = wb.default_traversal_limits();
    let max_output_bytes = match (output, wb.trust()) {
        (CliOutput::File, Trust::Trusted) => base.max_output_bytes(),
        _ => MAX_CLI_OUTPUT_BYTES,
    };
    sheetkit::TraversalLimits::new_for(
        wb.trust(),
        base.max_rows(),
        base.max_columns(),
        base.max_cells(),
        max_output_bytes,
    )
}

/// Writes `bytes` to standard output. A reader that closed the pipe early (as
/// `head` does) is not an error.
fn write_stdout(bytes: &[u8]) -> Result<(), Box<dyn std::error::Error>> {
    let mut stdout = std::io::stdout().lock();
    match stdout.write_all(bytes).and_then(|()| stdout.flush()) {
        Err(error) if error.kind() != std::io::ErrorKind::BrokenPipe => Err(error.into()),
        _ => Ok(()),
    }
}

/// Parse a user-provided string into an appropriate CellValue.
/// Recognizes booleans and finite numbers; otherwise treats as string.
fn parse_cell_input(input: &str) -> sheetkit::CellValue {
    match input.to_uppercase().as_str() {
        "TRUE" => return sheetkit::CellValue::Bool(true),
        "FALSE" => return sheetkit::CellValue::Bool(false),
        _ => {}
    }
    match input.parse::<f64>() {
        Ok(n) if n.is_finite() => sheetkit::CellValue::Number(n),
        _ => sheetkit::CellValue::String(input.to_string()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn csv_stdout_is_byte_exact_for_pipes_and_escaped_for_terminals() {
        let csv = "\u{1b}]0;pwned\u{7},\u{9b}31m\u{202e}x\n\"a\nb\""
            .as_bytes()
            .to_vec();

        assert_eq!(csv_for_stdout(csv.clone(), false).unwrap(), csv);
        assert_eq!(
            csv_for_stdout(csv, true).unwrap(),
            "\\x1B]0;pwned\\x07,\\x9B31m\\u{202E}x\n\"a\nb\"".as_bytes()
        );
    }

    #[test]
    fn clap_messages_escape_bidi_controls() {
        assert_eq!(
            terminal_safe_clap_message("bad \u{202e}value\u{1b}\n"),
            "bad \\u{202E}value\\x1B\n"
        );
    }

    #[test]
    fn wide_table_rendering_visits_each_column_and_occupied_cell_once() {
        let rows = vec![(
            1,
            vec![
                (1, sheetkit::CellValue::String("first".to_string())),
                (16_384, sheetkit::CellValue::String("last".to_string())),
            ],
        )];

        let (output, work) = render_table(&rows, 16_384, MAX_CLI_OUTPUT_BYTES).unwrap();

        assert_eq!(work, 16_384 + 2);
        assert!(output.starts_with("first\t"));
        assert!(output.ends_with("\tlast\n"));
    }

    #[test]
    fn table_rendering_rejects_noncanonical_cells() {
        let rows = vec![(
            1,
            vec![
                (2, sheetkit::CellValue::Empty),
                (2, sheetkit::CellValue::Empty),
            ],
        )];

        assert!(render_table(&rows, 2, MAX_CLI_OUTPUT_BYTES).is_err());
    }

    #[test]
    fn table_output_limit_accepts_exact_and_rejects_far_column_amplification() {
        let rows = vec![(
            1,
            vec![
                (1, sheetkit::CellValue::String("한글".to_string())),
                (16_384, sheetkit::CellValue::String("last".to_string())),
            ],
        )];
        let exact = measure_table_output(&rows, 16_384, MAX_CLI_OUTPUT_BYTES).unwrap();
        assert!(render_table(&rows, 16_384, exact).is_ok());

        let error = render_table(&rows, 16_384, exact - 1).unwrap_err();
        let sheetkit::Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(metadata.limit(), exact - 1);
        assert_eq!(metadata.observed(), exact);

        let far_rows = (1..=4_097)
            .map(|row| {
                (
                    row,
                    vec![
                        (1, sheetkit::CellValue::Empty),
                        (16_384, sheetkit::CellValue::Empty),
                    ],
                )
            })
            .collect::<Vec<_>>();
        let error = render_table(&far_rows, 16_384, MAX_CLI_OUTPUT_BYTES).unwrap_err();
        assert!(matches!(error, sheetkit::Error::ResourceLimitExceeded(_)));
    }
}
