#![cfg(feature = "cli")]

use std::io::{Read, Write};
use std::path::PathBuf;
use std::process::Command;

use zip::write::SimpleFileOptions;

fn cli_bin() -> PathBuf {
    PathBuf::from(env!("CARGO_BIN_EXE_sheetkit"))
}

/// Temporary directory for the shared fixtures, inside the target directory.
fn fixture_path() -> PathBuf {
    let path = PathBuf::from(env!("CARGO_TARGET_TMPDIR")).join("cli-fixtures");
    std::fs::create_dir_all(&path).unwrap();
    path
}

fn create_fixture() -> PathBuf {
    static INIT: std::sync::OnceLock<PathBuf> = std::sync::OnceLock::new();
    INIT.get_or_init(|| {
        let path = fixture_path().join("cli_test.xlsx");
        let mut wb = sheetkit::Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Name").unwrap();
        wb.set_cell_value("Sheet1", "B1", "Value").unwrap();
        wb.set_cell_value("Sheet1", "A2", "Alpha").unwrap();
        wb.set_cell_value("Sheet1", "B2", 100.0).unwrap();
        wb.set_cell_value("Sheet1", "A3", "Beta").unwrap();
        wb.set_cell_value("Sheet1", "B3", 200.5).unwrap();
        wb.set_cell_value("Sheet1", "C1", "Active").unwrap();
        wb.set_cell_value("Sheet1", "C2", true).unwrap();
        wb.set_cell_value("Sheet1", "C3", false).unwrap();
        wb.new_sheet("Summary").unwrap();
        wb.set_cell_value("Summary", "A1", "Total").unwrap();
        wb.set_cell_value("Summary", "B1", 300.5).unwrap();
        wb.save(&path).unwrap();
        path
    })
    .clone()
}

fn create_csv_limit_fixture() -> PathBuf {
    static INIT: std::sync::OnceLock<PathBuf> = std::sync::OnceLock::new();
    INIT.get_or_init(|| {
        let path = fixture_path().join("csv-output-limit.xlsx");
        let mut wb = sheetkit::Workbook::new();
        let dangerous = format!("={}", "x".repeat(32_766));
        for column in 1..=2_049 {
            let cell = sheetkit::utils::coordinates_to_cell_name(column, 1).unwrap();
            wb.set_cell_value("Sheet1", &cell, dangerous.as_str())
                .unwrap();
        }
        wb.save(&path).unwrap();
        path
    })
    .clone()
}

fn create_table_limit_fixture() -> PathBuf {
    static INIT: std::sync::OnceLock<PathBuf> = std::sync::OnceLock::new();
    INIT.get_or_init(|| {
        let path = fixture_path().join("table-output-limit.xlsx");
        let mut wb = sheetkit::Workbook::new();
        for row in 1..=4_097 {
            wb.set_cell_value("Sheet1", &format!("A{row}"), "first")
                .unwrap();
            wb.set_cell_value("Sheet1", &format!("XFD{row}"), "last")
                .unwrap();
        }
        wb.save(&path).unwrap();
        path
    })
    .clone()
}

fn create_terminal_output_fixture() -> (tempfile::TempDir, PathBuf, String, String) {
    let dir = tempfile::TempDir::new().unwrap();
    let path = dir.path().join("terminal-output.xlsx");
    let sheet_name = "보고서\u{009b}31m".to_string();
    let cell_value = "한글 값\u{009b}31m\u{007f}".to_string();
    let mut wb = sheetkit::Workbook::new();
    wb.new_sheet("SheetPlaceholder").unwrap();
    wb.set_cell_value("SheetPlaceholder", "A1", "CellPlaceholder")
        .unwrap();
    wb.set_doc_props(sheetkit::DocProperties {
        title: Some("TitlePlaceholder".to_string()),
        ..Default::default()
    });
    wb.save(&path).unwrap();
    rewrite_xml_controls(&path);
    (dir, path, sheet_name, cell_value)
}

fn rewrite_xml_controls(path: &std::path::Path) {
    let input = std::fs::File::open(path).unwrap();
    let mut archive = zip::ZipArchive::new(input).unwrap();
    let mut entries = Vec::with_capacity(archive.len());
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        let name = entry.name().to_string();
        if matches!(
            name.as_str(),
            "xl/workbook.xml" | "xl/sharedStrings.xml" | "docProps/core.xml"
        ) {
            let xml = String::from_utf8(bytes).unwrap();
            bytes = xml
                .replace("SheetPlaceholder", "보고서&#x9B;31m")
                .replace("CellPlaceholder", "한글 값&#x9B;31m&#x7F;")
                .replace("TitlePlaceholder", "한글 문서&#x85;title")
                .into_bytes();
        }
        entries.push((name, entry.is_dir(), entry.compression(), bytes));
    }
    drop(archive);

    let staged = tempfile::NamedTempFile::new_in(path.parent().unwrap()).unwrap();
    let mut writer = zip::ZipWriter::new(staged);
    for (name, is_dir, compression, bytes) in entries {
        let options = SimpleFileOptions::default().compression_method(compression);
        if is_dir {
            writer.add_directory(name, options).unwrap();
        } else {
            writer.start_file(name, options).unwrap();
            writer.write_all(&bytes).unwrap();
        }
    }
    let staged = writer.finish().unwrap();
    staged.persist(path).unwrap();
}

fn run_cli(args: &[&str]) -> std::process::Output {
    Command::new(cli_bin())
        .args(args)
        .output()
        .expect("failed to execute CLI binary")
}

fn stdout(output: &std::process::Output) -> String {
    String::from_utf8_lossy(&output.stdout).to_string()
}

fn stderr(output: &std::process::Output) -> String {
    String::from_utf8_lossy(&output.stderr).to_string()
}

#[test]
fn test_cli_no_args_is_a_usage_error() {
    let output = run_cli(&[]);
    assert_eq!(output.status.code(), Some(2));
    assert!(output.stdout.is_empty());
    assert!(stderr(&output).contains("Usage:"), "{}", stderr(&output));
}

#[test]
fn test_cli_help_flag() {
    let output = run_cli(&["--help"]);
    let out = stdout(&output);
    assert!(out.contains("sheetkit") || out.contains("Excel"));
}

#[test]
fn test_cli_parser_errors_escape_control_payloads_and_help_stays_on_stdout() {
    let fixture = create_fixture();
    let payload = "bad\u{0007}\u{001b}[31m\u{009b}\u{007f}\nnext";
    let output = run_cli(&["read", fixture.to_str().unwrap(), "--format", payload]);

    assert!(!output.status.success());
    assert!(output.stdout.is_empty());
    let error = stderr(&output);
    for control in ['\u{0007}', '\u{001b}', '\u{009b}', '\u{007f}'] {
        assert!(!error.contains(control), "raw terminal control: {error:?}");
    }
    assert!(!error.contains("\nnext"));
    assert!(error.contains("\\x07"));
    assert!(error.contains("\\x1B"));
    assert!(error.contains("\\x9B"));
    assert!(error.contains("\\x7F"));
    assert!(error.contains("\\x0A"));

    let help = run_cli(&["--help"]);
    assert!(help.status.success());
    assert!(help.stderr.is_empty());
    assert!(stdout(&help).contains("Usage:"));
}

#[test]
fn test_cli_sheets_command() {
    let fixture = create_fixture();
    let output = run_cli(&["sheets", fixture.to_str().unwrap()]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let out = stdout(&output);
    assert!(out.contains("Sheet1"), "output: {out}");
    assert!(out.contains("Summary"), "output: {out}");
}

#[test]
fn test_cli_info_command() {
    let fixture = create_fixture();
    let output = run_cli(&["info", fixture.to_str().unwrap()]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let out = stdout(&output);
    assert!(out.contains("Sheet1"), "output: {out}");
    assert!(out.contains("Summary"), "output: {out}");
    assert!(out.contains("2"), "should show sheet count, output: {out}");
}

#[test]
fn test_cli_read_command_default_sheet() {
    let fixture = create_fixture();
    let output = run_cli(&["read", fixture.to_str().unwrap()]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let out = stdout(&output);
    assert!(out.contains("Name"), "output: {out}");
    assert!(out.contains("Alpha"), "output: {out}");
    assert!(out.contains("100"), "output: {out}");
}

#[test]
fn test_cli_read_command_specific_sheet() {
    let fixture = create_fixture();
    let output = run_cli(&["read", fixture.to_str().unwrap(), "--sheet", "Summary"]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let out = stdout(&output);
    assert!(out.contains("Total"), "output: {out}");
    assert!(out.contains("300.5"), "output: {out}");
}

#[test]
fn test_cli_get_command() {
    let fixture = create_fixture();
    let output = run_cli(&["get", fixture.to_str().unwrap(), "Sheet1", "A2"]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let out = stdout(&output).trim().to_string();
    assert_eq!(out, "Alpha");
}

#[test]
fn test_cli_get_command_number() {
    let fixture = create_fixture();
    let output = run_cli(&["get", fixture.to_str().unwrap(), "Sheet1", "B2"]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let out = stdout(&output).trim().to_string();
    assert_eq!(out, "100");
}

#[test]
fn test_cli_get_command_bool() {
    let fixture = create_fixture();
    let output = run_cli(&["get", fixture.to_str().unwrap(), "Sheet1", "C2"]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let out = stdout(&output).trim().to_string();
    assert_eq!(out, "TRUE");
}

#[test]
fn test_cli_get_command_empty_cell() {
    let fixture = create_fixture();
    let output = run_cli(&["get", fixture.to_str().unwrap(), "Sheet1", "Z99"]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let out = stdout(&output).trim().to_string();
    assert!(out.is_empty(), "expected empty, got: {out}");
}

#[test]
fn test_cli_set_command() {
    let fixture = create_fixture();
    let dir = tempfile::TempDir::new().unwrap();
    let output_path = dir.path().join("set_test.xlsx");
    let output = run_cli(&[
        "set",
        fixture.to_str().unwrap(),
        "Sheet1",
        "D1",
        "NewValue",
        "-o",
        output_path.to_str().unwrap(),
    ]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    assert!(output_path.exists());

    // Verify the value was set
    let verify = run_cli(&["get", output_path.to_str().unwrap(), "Sheet1", "D1"]);
    assert!(verify.status.success());
    assert_eq!(stdout(&verify).trim(), "NewValue");
}

#[test]
fn test_cli_convert_csv() {
    let fixture = create_fixture();
    let dir = tempfile::TempDir::new().unwrap();
    let output_path = dir.path().join("output.csv");
    let output = run_cli(&[
        "convert",
        fixture.to_str().unwrap(),
        "-f",
        "csv",
        "-o",
        output_path.to_str().unwrap(),
    ]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    assert!(output_path.exists());
    let content = std::fs::read_to_string(&output_path).unwrap();
    assert!(content.contains("Name"), "csv: {content}");
    assert!(content.contains("Alpha"), "csv: {content}");
    assert!(content.contains(","), "csv should have commas: {content}");
}

#[test]
fn test_cli_convert_csv_specific_sheet() {
    let fixture = create_fixture();
    let dir = tempfile::TempDir::new().unwrap();
    let output_path = dir.path().join("summary.csv");
    let output = run_cli(&[
        "convert",
        fixture.to_str().unwrap(),
        "-f",
        "csv",
        "-o",
        output_path.to_str().unwrap(),
        "--sheet",
        "Summary",
    ]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let content = std::fs::read_to_string(&output_path).unwrap();
    assert!(content.contains("Total"), "csv: {content}");
    assert!(content.contains("300.5"), "csv: {content}");
}

#[test]
fn test_cli_missing_file_error() {
    let output = run_cli(&["info", "/nonexistent/path/file.xlsx"]);
    assert!(!output.status.success());
    let err = stderr(&output);
    assert!(!err.is_empty(), "should have error output");
}

#[test]
fn test_cli_invalid_sheet_error() {
    let fixture = create_fixture();
    let output = run_cli(&["read", fixture.to_str().unwrap(), "--sheet", "NoSuchSheet"]);
    assert!(!output.status.success());
}

#[test]
fn test_cli_invalid_cell_ref_error() {
    let fixture = create_fixture();
    let output = run_cli(&["get", fixture.to_str().unwrap(), "Sheet1", "INVALID!!!"]);
    assert!(!output.status.success());
}

#[test]
fn test_cli_read_csv_format() {
    let fixture = create_fixture();
    let output = run_cli(&["read", fixture.to_str().unwrap(), "--format", "csv"]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let out = stdout(&output);
    // CSV format uses commas
    assert!(out.contains(","), "output: {out}");
    assert!(out.contains("Name"), "output: {out}");
}

#[test]
fn test_cli_read_csv_is_spreadsheet_safe_by_default() {
    let dir = tempfile::TempDir::new().unwrap();
    let path = dir.path().join("csv-security.xlsx");
    let mut wb = sheetkit::Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "=command").unwrap();
    wb.set_cell_value("Sheet1", "B1", -42.0).unwrap();
    wb.set_cell_value(
        "Sheet1",
        "C1",
        sheetkit::CellValue::Formula {
            expr: "1+1".to_string(),
            result: None,
        },
    )
    .unwrap();
    wb.set_cell_value(
        "Sheet1",
        "D1",
        sheetkit::CellValue::Formula {
            expr: "2+2".to_string(),
            result: Some(Box::new(sheetkit::CellValue::Number(4.0))),
        },
    )
    .unwrap();
    wb.save(&path).unwrap();

    let output = run_cli(&["read", path.to_str().unwrap(), "--format", "csv"]);

    assert!(output.status.success(), "stderr: {}", stderr(&output));
    assert_eq!(stdout(&output), "'=command,-42,'=1+1,'=2+2");
}

#[test]
fn test_cli_read_csv_raw_exchange_requires_explicit_policy() {
    let dir = tempfile::TempDir::new().unwrap();
    let path = dir.path().join("csv-raw-exchange.xlsx");
    let mut wb = sheetkit::Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "=command").unwrap();
    wb.save(&path).unwrap();

    let output = run_cli(&[
        "read",
        path.to_str().unwrap(),
        "--format",
        "csv",
        "--csv-formula-policy",
        "raw-exchange",
    ]);

    assert!(output.status.success(), "stderr: {}", stderr(&output));
    assert_eq!(stdout(&output), "=command");
}

#[test]
fn test_cli_read_csv_quotes_other_list_separators_and_pipes_raw_bytes() {
    let dir = tempfile::TempDir::new().unwrap();
    let path = dir.path().join("csv-separators.xlsx");
    let mut wb = sheetkit::Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "x;=cmd|' /C calc'!A0")
        .unwrap();
    wb.set_cell_value("Sheet1", "B1", "a\t=1+1").unwrap();
    wb.set_cell_value("Sheet1", "C1", "plain").unwrap();
    wb.set_cell_value("Sheet1", "D1", "\u{1b}[31mred\u{202e}")
        .unwrap();
    wb.save(&path).unwrap();

    let output = run_cli(&["read", path.to_str().unwrap(), "--format", "csv"]);

    // Piped stdout is not a terminal, so CSV stays byte-exact.
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    assert_eq!(
        stdout(&output),
        "\"x;=cmd|' /C calc'!A0\",\"a\t=1+1\",plain,\u{1b}[31mred\u{202e}"
    );
}

#[test]
fn test_cli_read_csv_limit_rejection_has_empty_stdout() {
    let path = create_csv_limit_fixture();

    let output = run_cli(&["read", path.to_str().unwrap(), "--format", "csv"]);

    assert!(!output.status.success());
    assert!(output.stdout.is_empty());
    let error = stderr(&output);
    assert!(error.contains("resource limit exceeded"), "stderr: {error}");
    assert!(!error.contains("xxxxxxxx"), "stderr echoed cell content");
}

#[test]
fn test_cli_read_repeated_sst_materialization_is_bounded_and_atomic() {
    let path = create_csv_limit_fixture();

    for format in ["json", "table"] {
        let output = run_cli(&["read", path.to_str().unwrap(), "--format", format]);
        assert!(
            !output.status.success(),
            "format unexpectedly passed: {format}"
        );
        assert!(output.stdout.is_empty());
        let error = stderr(&output);
        assert!(error.contains("resource limit exceeded"), "stderr: {error}");
        assert!(error.contains("retained_bytes"), "stderr: {error}");
        assert!(!error.contains("xxxxxxxx"), "stderr echoed cell content");
    }
}

#[test]
fn test_cli_read_table_limit_rejection_is_atomic() {
    let path = create_table_limit_fixture();

    let output = run_cli(&["read", path.to_str().unwrap(), "--format", "table"]);

    assert!(!output.status.success());
    assert!(output.stdout.is_empty());
    let error = stderr(&output);
    assert!(error.contains("resource limit exceeded"), "stderr: {error}");
    assert!(error.contains("output_bytes"), "stderr: {error}");
    assert!(!error.contains("first"), "stderr echoed cell content");
}

#[test]
fn test_cli_convert_csv_is_safe_by_default_and_raw_is_explicit() {
    let dir = tempfile::TempDir::new().unwrap();
    let workbook_path = dir.path().join("convert-policy.xlsx");
    let safe_path = dir.path().join("safe.csv");
    let raw_path = dir.path().join("raw.csv");
    let mut wb = sheetkit::Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "=command").unwrap();
    wb.save(&workbook_path).unwrap();
    std::fs::write(&safe_path, b"old destination").unwrap();

    let safe = run_cli(&[
        "convert",
        workbook_path.to_str().unwrap(),
        "--format",
        "csv",
        "--output",
        safe_path.to_str().unwrap(),
    ]);
    let raw = run_cli(&[
        "convert",
        workbook_path.to_str().unwrap(),
        "--format",
        "csv",
        "--output",
        raw_path.to_str().unwrap(),
        "--csv-formula-policy",
        "raw-exchange",
    ]);

    assert!(safe.status.success(), "stderr: {}", stderr(&safe));
    assert!(raw.status.success(), "stderr: {}", stderr(&raw));
    assert_eq!(std::fs::read(&safe_path).unwrap(), b"'=command");
    assert_eq!(std::fs::read(&raw_path).unwrap(), b"=command");
}

#[test]
fn test_cli_convert_csv_failure_preserves_destination_bytes() {
    let workbook_path = create_csv_limit_fixture();
    let dir = tempfile::TempDir::new().unwrap();
    let output_path = dir.path().join("existing.csv");
    let original = b"existing destination bytes\n";
    std::fs::write(&output_path, original).unwrap();

    let output = run_cli(&[
        "convert",
        workbook_path.to_str().unwrap(),
        "--format",
        "csv",
        "--output",
        output_path.to_str().unwrap(),
    ]);

    assert!(!output.status.success());
    assert!(output.stdout.is_empty());
    assert_eq!(std::fs::read(output_path).unwrap(), original);
    assert_eq!(std::fs::read_dir(dir.path()).unwrap().count(), 1);
}

#[test]
fn test_cli_human_outputs_escape_terminal_controls_and_preserve_unicode() {
    let (_dir, path, sheet_name, _) = create_terminal_output_fixture();
    let path = path.to_str().unwrap();

    let info = run_cli(&["info", path]);
    let sheets = run_cli(&["sheets", path]);
    let read = run_cli(&["read", path, "--sheet", &sheet_name]);
    let get = run_cli(&["get", path, &sheet_name, "A1"]);

    for output in [&info, &sheets, &read, &get] {
        assert!(output.status.success(), "stderr: {}", stderr(output));
        let output = stdout(output);
        assert!(!output.contains('\u{009b}'), "raw C1 control: {output:?}");
        assert!(!output.contains('\u{0085}'), "raw C1 control: {output:?}");
        assert!(!output.contains('\u{007f}'), "raw DEL control: {output:?}");
    }

    assert!(stdout(&info).contains("한글 문서\\x85title"));
    assert!(stdout(&sheets).contains("보고서\\x9B31m"));
    assert!(stdout(&read).contains("한글 값\\x9B31m\\x7F"));
    assert!(stdout(&get).contains("한글 값\\x9B31m\\x7F"));
}

#[test]
fn test_cli_human_outputs_escape_bidi_and_invisible_format_characters() {
    let dir = tempfile::TempDir::new().unwrap();
    let path = dir.path().join("bidi.xlsx");
    let sheet_name = "Paid\u{202e}diap\u{202c}";
    let mut wb = sheetkit::Workbook::new();
    wb.set_sheet_name("Sheet1", sheet_name).unwrap();
    wb.set_cell_value(sheet_name, "A1", "total \u{2067}\u{202e}00.001\u{2069} USD")
        .unwrap();
    wb.set_doc_props(sheetkit::DocProperties {
        title: Some("Report \u{202e}3202 \u{200b}\u{2060}".to_string()),
        ..Default::default()
    });
    wb.save(&path).unwrap();
    let path = path.to_str().unwrap();

    let info = run_cli(&["info", path]);
    let sheets = run_cli(&["sheets", path]);
    let read = run_cli(&["read", path]);
    let get = run_cli(&["get", path, sheet_name, "A1"]);
    let missing = run_cli(&["read", path, "--sheet", "x\u{202e}y"]);

    for output in [&info, &sheets, &read, &get] {
        assert!(output.status.success(), "stderr: {}", stderr(output));
    }
    for text in [
        stdout(&info),
        stdout(&sheets),
        stdout(&read),
        stdout(&get),
        stderr(&missing),
    ] {
        for character in [
            '\u{202e}', '\u{202c}', '\u{2067}', '\u{2069}', '\u{200b}', '\u{2060}',
        ] {
            assert!(!text.contains(character), "raw format character: {text:?}");
        }
    }
    assert!(stdout(&sheets).contains("Paid\\u{202E}diap\\u{202C}"));
    assert!(stdout(&info).contains("Report \\u{202E}3202 \\u{200B}\\u{2060}"));
    assert!(stdout(&read).contains("total \\u{2067}\\u{202E}00.001\\u{2069} USD"));
    assert!(stdout(&get).contains("total \\u{2067}\\u{202E}00.001\\u{2069} USD"));
    assert!(
        stderr(&missing).contains("x\\u{202E}y"),
        "{}",
        stderr(&missing)
    );
}

#[test]
fn test_cli_json_outputs_parse_and_preserve_original_controls() {
    let (_dir, path, sheet_name, cell_value) = create_terminal_output_fixture();
    let path = path.to_str().unwrap();

    let info = run_cli(&["info", path, "--format", "json"]);
    let sheets = run_cli(&["sheets", path, "--format", "json"]);
    let read = run_cli(&["read", "--format", "json", "--sheet", &sheet_name, path]);
    let get = run_cli(&["get", path, &sheet_name, "A1", "--format", "json"]);

    for output in [&info, &sheets, &read, &get] {
        assert!(output.status.success(), "stderr: {}", stderr(output));
        assert!(!output.stdout.windows(2).any(|bytes| bytes == [0xc2, 0x9b]));
        assert!(!output.stdout.windows(2).any(|bytes| bytes == [0xc2, 0x85]));
        assert!(!output.stdout.contains(&0x7f));
    }

    let info: serde_json::Value = serde_json::from_slice(&info.stdout).unwrap();
    let sheets: serde_json::Value = serde_json::from_slice(&sheets.stdout).unwrap();
    let read: serde_json::Value = serde_json::from_slice(&read.stdout).unwrap();
    let get: serde_json::Value = serde_json::from_slice(&get.stdout).unwrap();

    assert_eq!(info["properties"]["title"], "한글 문서\u{0085}title");
    assert!(info["sheets"]
        .as_array()
        .unwrap()
        .contains(&sheet_name.clone().into()));
    assert!(sheets
        .as_array()
        .unwrap()
        .contains(&sheet_name.clone().into()));
    assert_eq!(read[0]["cells"][0]["value"], cell_value);
    assert_eq!(get, cell_value);
}

const TRUST_HINT: &str = "; this is the default limit for untrusted workbooks: \
if the file comes from a trusted source, open it as trusted";

const RERUN_HINT: &str = "hint: if the file comes from a trusted source, rerun with --trusted\n";

/// Writes a small workbook whose archive holds 6,000 extra one-byte entries,
/// more than the untrusted default of 4,096 archive entries.
fn create_many_entries_fixture(dir: &std::path::Path) -> PathBuf {
    let path = dir.join("many-entries.xlsx");
    let mut wb = sheetkit::Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "Name").unwrap();
    wb.set_cell_value("Sheet1", "B1", 42.0).unwrap();
    let base = wb.save_to_buffer().unwrap();

    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(base)).unwrap();
    let mut writer = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
    let options = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        writer.start_file(entry.name(), options).unwrap();
        writer.write_all(&bytes).unwrap();
    }
    for index in 0..6_000 {
        writer
            .start_file(format!("extra/entry{index}.bin"), options)
            .unwrap();
        writer.write_all(b"x").unwrap();
    }
    writer.finish().unwrap();
    path
}

#[test]
fn cli_trusted_flag_is_documented_in_help() {
    let expected = "Treat the input file as coming from a trusted source and lift \
SheetKit's default quantity limits";
    for args in [
        &["--help"][..],
        &["read", "--help"][..],
        &["convert", "--help"][..],
    ] {
        let output = run_cli(args);
        assert!(output.status.success(), "stderr: {}", stderr(&output));
        let help = stdout(&output);
        assert!(help.contains("--trusted"), "help for {args:?}: {help}");
        assert!(
            help.split_whitespace()
                .collect::<Vec<_>>()
                .join(" ")
                .contains(expected),
            "help for {args:?}: {help}"
        );
    }
}

#[test]
fn cli_trusted_flag_opens_file_beyond_entry_limit() {
    let dir = tempfile::TempDir::new().unwrap();
    let path = create_many_entries_fixture(dir.path());
    let file = path.to_str().unwrap();
    let saved = dir.path().join("saved.xlsx");
    let converted = dir.path().join("converted.csv");
    let Err(library_error) = sheetkit::Workbook::open(&path) else {
        panic!("untrusted open unexpectedly succeeded");
    };
    let library_error = library_error.to_string();
    assert!(library_error.ends_with(TRUST_HINT), "{library_error}");

    let commands: [Vec<&str>; 6] = [
        vec!["info", file],
        vec!["sheets", file],
        vec!["read", file],
        vec!["get", file, "Sheet1", "B1"],
        vec![
            "set",
            file,
            "Sheet1",
            "C1",
            "7",
            "--output",
            saved.to_str().unwrap(),
        ],
        vec![
            "convert",
            file,
            "--format",
            "csv",
            "--output",
            converted.to_str().unwrap(),
        ],
    ];
    for args in &commands {
        let untrusted = run_cli(args);
        assert!(!untrusted.status.success(), "untrusted {args:?} passed");
        assert!(untrusted.stdout.is_empty());
        assert_eq!(
            stderr(&untrusted),
            format!("Error: {library_error}\n{RERUN_HINT}")
        );
    }
    assert!(!saved.exists());
    assert!(!converted.exists());

    for args in &commands {
        let mut trusted_args = vec!["--trusted"];
        trusted_args.extend_from_slice(args);
        let trusted = run_cli(&trusted_args);
        assert!(trusted.status.success(), "{args:?}: {}", stderr(&trusted));
        assert!(trusted.stderr.is_empty());
    }
    assert_eq!(std::fs::read(&converted).unwrap(), b"Name,42");
    let reopened = sheetkit::Workbook::open_with_options(
        &saved,
        &sheetkit::OpenOptions::new().trust(sheetkit::Trust::Trusted),
    )
    .unwrap();
    assert_eq!(
        reopened.get_cell_value("Sheet1", "C1").unwrap(),
        sheetkit::CellValue::Number(7.0)
    );
}

#[test]
fn cli_trusted_flag_position_is_free() {
    let dir = tempfile::TempDir::new().unwrap();
    let path = create_many_entries_fixture(dir.path());
    let file = path.to_str().unwrap();

    for args in [
        &["--trusted", "get", file, "Sheet1", "A1"][..],
        &["get", "--trusted", file, "Sheet1", "A1"][..],
        &["get", file, "Sheet1", "A1", "--trusted"][..],
    ] {
        let output = run_cli(args);
        assert!(output.status.success(), "{args:?}: {}", stderr(&output));
        assert_eq!(stdout(&output), "Name\n", "{args:?}");
    }
}

#[test]
fn cli_terminal_output_cap_kept_when_trusted() {
    let table = create_table_limit_fixture();
    for args in [
        &["--trusted", "read", table.to_str().unwrap()][..],
        &["read", table.to_str().unwrap()][..],
    ] {
        let output = run_cli(args);
        assert!(!output.status.success());
        assert!(output.stdout.is_empty());
        let error = stderr(&output);
        assert!(error.contains("resource limit exceeded"), "stderr: {error}");
        assert!(error.contains("output_bytes"), "stderr: {error}");
        assert!(
            !error.contains("hint:"),
            "{args:?} suggested --trusted: {error}"
        );
        assert_eq!(error.lines().count(), 1, "stderr: {error}");
    }

    let csv = create_csv_limit_fixture();
    for (trusted, format) in [true, false]
        .into_iter()
        .flat_map(|trusted| ["csv", "json", "table"].map(|format| (trusted, format)))
    {
        let mut args = vec!["read", csv.to_str().unwrap(), "--format", format];
        if trusted {
            args.push("--trusted");
        }
        let output = run_cli(&args);
        assert!(
            !output.status.success(),
            "format unexpectedly passed: {format}"
        );
        assert!(output.stdout.is_empty());
        let error = stderr(&output);
        assert!(error.contains("resource limit exceeded"), "stderr: {error}");
        assert!(!error.contains("xxxxxxxx"), "stderr echoed cell content");
        assert!(!error.contains("hint:"), "stderr: {error}");
    }
}

#[test]
fn cli_trusted_rerun_hint_is_absent_for_other_errors() {
    let missing = run_cli(&["info", "/nonexistent/path/file.xlsx"]);
    assert!(!missing.status.success());
    let error = stderr(&missing);
    assert!(error.starts_with("Error: "), "stderr: {error}");
    assert_eq!(error.lines().count(), 1, "stderr: {error}");
    assert!(!error.contains("hint:"), "stderr: {error}");
}

#[test]
fn cli_untrusted_convert_over_traversal_limit_hints_trusted() {
    let workbook_path = create_csv_limit_fixture();
    let dir = tempfile::TempDir::new().unwrap();
    let output_path = dir.path().join("large.csv");
    let args = [
        "convert",
        workbook_path.to_str().unwrap(),
        "--format",
        "csv",
        "--output",
        output_path.to_str().unwrap(),
    ];

    let untrusted = run_cli(&args);
    assert!(!untrusted.status.success());
    assert!(untrusted.stdout.is_empty());
    let error = stderr(&untrusted);
    let lines: Vec<&str> = error.split_inclusive('\n').collect();
    assert_eq!(lines.len(), 2, "stderr: {error}");
    assert!(
        lines[0].starts_with("Error: resource limit exceeded: operation=data_traverse"),
        "stderr: {error}"
    );
    assert_eq!(lines[1], RERUN_HINT);
    assert!(!output_path.exists());

    let mut trusted_args = args.to_vec();
    trusted_args.push("--trusted");
    let trusted = run_cli(&trusted_args);
    assert!(trusted.status.success(), "stderr: {}", stderr(&trusted));
    assert!(trusted.stderr.is_empty());
    assert!(output_path.exists());
}

#[test]
fn cli_trusted_convert_lifts_csv_output_cap() {
    let workbook_path = create_csv_limit_fixture();
    let dir = tempfile::TempDir::new().unwrap();
    let output_path = dir.path().join("large.csv");

    let output = run_cli(&[
        "convert",
        workbook_path.to_str().unwrap(),
        "--format",
        "csv",
        "--output",
        output_path.to_str().unwrap(),
        "--trusted",
    ]);

    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let written = std::fs::metadata(&output_path).unwrap().len();
    assert!(written > sheetkit::MAX_CSV_OUTPUT_BYTES, "{written}");
}

#[test]
fn cli_trusted_flag_keeps_output_of_small_files_identical() {
    let fixture = create_fixture();
    let file = fixture.to_str().unwrap();
    let commands: [&[&str]; 9] = [
        &["info", file],
        &["info", file, "--format", "json"],
        &["sheets", file],
        &["read", file],
        &["read", file, "--format", "csv"],
        &["read", file, "--format", "json"],
        &["get", file, "Sheet1", "B2"],
        &["get", file, "Sheet1", "Z99"],
        &["get", file, "Missing", "A1"],
    ];
    for args in commands {
        let untrusted = run_cli(args);
        let mut trusted_args = args.to_vec();
        trusted_args.push("--trusted");
        let trusted = run_cli(&trusted_args);
        assert_eq!(untrusted.status.code(), trusted.status.code(), "{args:?}");
        assert_eq!(untrusted.stdout, trusted.stdout, "{args:?}");
        assert_eq!(untrusted.stderr, trusted.stderr, "{args:?}");
    }
}

/// Runs `set` on the shared fixture and returns the value stored in A1.
fn set_a1(value: &str) -> sheetkit::CellValue {
    let fixture = create_fixture();
    let dir = tempfile::TempDir::new().unwrap();
    let output_path = dir.path().join("set.xlsx");
    let output = run_cli(&[
        "set",
        fixture.to_str().unwrap(),
        "Sheet1",
        "A1",
        value,
        "-o",
        output_path.to_str().unwrap(),
    ]);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    let wb = sheetkit::Workbook::open(&output_path).unwrap();
    wb.get_cell_value("Sheet1", "A1").unwrap()
}

#[test]
fn test_cli_set_accepts_negative_numbers() {
    assert_eq!(set_a1("-5"), sheetkit::CellValue::Number(-5.0));
    assert_eq!(set_a1("-2.5"), sheetkit::CellValue::Number(-2.5));
}

#[test]
fn test_cli_set_stores_non_finite_spellings_as_text() {
    for text in ["NaN", "inf", "Infinity", "1e999"] {
        assert_eq!(set_a1(text), sheetkit::CellValue::String(text.to_string()));
    }
}

#[test]
fn test_cli_convert_refuses_to_overwrite_its_input() {
    let dir = tempfile::TempDir::new().unwrap();
    let workbook_path = dir.path().join("self.xlsx");
    let mut wb = sheetkit::Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "keep").unwrap();
    wb.save(&workbook_path).unwrap();
    let original = std::fs::read(&workbook_path).unwrap();

    let indirect = dir.path().join(".").join("self.xlsx");
    let mut outputs = vec![workbook_path.clone(), indirect];
    if cfg!(unix) {
        let hard_link = dir.path().join("hard-link.csv");
        std::fs::hard_link(&workbook_path, &hard_link).unwrap();
        outputs.push(hard_link);
    }
    for target in outputs {
        let output = run_cli(&[
            "convert",
            workbook_path.to_str().unwrap(),
            "-f",
            "csv",
            "-o",
            target.to_str().unwrap(),
        ]);
        assert_eq!(output.status.code(), Some(1), "{target:?}");
        assert!(
            stderr(&output).contains("is the input file"),
            "{}",
            stderr(&output)
        );
        assert_eq!(std::fs::read(&workbook_path).unwrap(), original);
        assert_eq!(std::fs::read(&target).unwrap(), original);
    }
}

/// Converts the shared fixture to `output_path` in a shell with umask 022.
#[cfg(unix)]
fn convert_with_umask_022(output_path: &std::path::Path) -> std::process::Output {
    let fixture = create_fixture();
    Command::new("sh")
        .args(["-c", "umask 022 && exec \"$0\" \"$@\""])
        .arg(cli_bin())
        .arg("convert")
        .arg(fixture)
        .args(["-f", "csv", "-o"])
        .arg(output_path)
        .output()
        .expect("failed to execute CLI binary")
}

#[cfg(unix)]
fn mode_of(path: &std::path::Path) -> u32 {
    use std::os::unix::fs::PermissionsExt as _;
    std::fs::metadata(path).unwrap().permissions().mode() & 0o777
}

#[cfg(unix)]
#[test]
fn test_cli_convert_honors_umask_and_keeps_existing_mode() {
    use std::os::unix::fs::PermissionsExt as _;

    let dir = tempfile::TempDir::new().unwrap();
    let created = dir.path().join("created.csv");
    let output = convert_with_umask_022(&created);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    assert_eq!(mode_of(&created), 0o644);

    let existing = dir.path().join("existing.csv");
    std::fs::write(&existing, b"old").unwrap();
    std::fs::set_permissions(&existing, std::fs::Permissions::from_mode(0o664)).unwrap();
    let output = convert_with_umask_022(&existing);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    assert_eq!(mode_of(&existing), 0o664);
    assert_ne!(std::fs::read(&existing).unwrap(), b"old");
}

#[cfg(unix)]
#[test]
fn test_cli_convert_follows_a_symlinked_output_of_the_same_extension() {
    let dir = tempfile::TempDir::new().unwrap();
    let target = dir.path().join("target.csv");
    let link = dir.path().join("link.csv");
    std::fs::write(&target, b"old").unwrap();
    std::os::unix::fs::symlink("target.csv", &link).unwrap();

    let output = convert_with_umask_022(&link);
    assert!(output.status.success(), "stderr: {}", stderr(&output));
    assert!(std::fs::symlink_metadata(&link).unwrap().is_symlink());
    assert!(std::fs::read_to_string(&target).unwrap().contains("Alpha"));

    let other = dir.path().join("other.xlsx");
    let to_other = dir.path().join("to-other.csv");
    std::fs::write(&other, b"not a csv").unwrap();
    std::os::unix::fs::symlink("other.xlsx", &to_other).unwrap();
    let output = convert_with_umask_022(&to_other);
    assert_eq!(output.status.code(), Some(1));
    assert_eq!(std::fs::read(&other).unwrap(), b"not a csv");
    assert!(std::fs::symlink_metadata(&to_other).unwrap().is_symlink());
}

#[test]
fn test_cli_read_into_a_closed_pipe_exits_quietly() {
    let dir = tempfile::TempDir::new().unwrap();
    let workbook_path = dir.path().join("many-rows.xlsx");
    let mut wb = sheetkit::Workbook::new();
    for row in 1..=200_000 {
        wb.set_cell_value("Sheet1", &format!("A{row}"), f64::from(row))
            .unwrap();
    }
    wb.save(&workbook_path).unwrap();

    for format in ["table", "csv", "json"] {
        let mut child = Command::new(cli_bin())
            .args(["read", workbook_path.to_str().unwrap(), "--format", format])
            .stdout(std::process::Stdio::piped())
            .stderr(std::process::Stdio::piped())
            .spawn()
            .expect("failed to execute CLI binary");
        drop(child.stdout.take());
        let output = child.wait_with_output().unwrap();
        assert!(output.status.success(), "{format}: {}", stderr(&output));
        assert!(output.stderr.is_empty(), "{format}: {}", stderr(&output));
    }
}
