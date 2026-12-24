//! Shared stable-replay and cargo-fuzz entry points for security-sensitive parsers.

#![allow(dead_code)] // Each cargo-fuzz binary intentionally selects one shared entry point.

use std::io::{Cursor, Read, Write};

use quick_xml::events::Event;
use sheetkit_core::cell::CellValue;
use sheetkit_core::formula::{
    parse_formula, CellSnapshot, Evaluator, FormulaBudget, FormulaLimits,
};
use sheetkit_core::raw_transfer_write::{cells_to_raw_buffer, raw_buffer_to_cells};
use sheetkit_core::workbook::{OpenOptions, ReadMode, Workbook};
use sheetkit_xml::cell_ref::{parse_a1_reference, CompactCellRef};
use sheetkit_xml::sheet_reader::{read_worksheet, ReaderMode, WorksheetReadOptions};
use sheetkit_xml::worksheet::WorksheetXml;
use sheetkit_xml::worksheet_capture::capture_into;
use zip::read::Config;
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

const MAX_ZIP_INPUT_BYTES: usize = 8 * 1024 * 1024;
const MAX_XML_INPUT_BYTES: usize = 1024 * 1024;
const MAX_FORMULA_INPUT_BYTES: usize = 65_537;
const MAX_TRANSFER_INPUT_BYTES: usize = 1024 * 1024;

/// Normalized result used to prove that replay is deterministic.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Outcome {
    Accepted,
    Rejected,
    HarnessLimit,
}

/// Exercises the workbook ZIP metadata and package-open boundary in both read modes.
pub fn exercise_zip_input(data: &[u8]) -> (Outcome, Outcome, Outcome) {
    if data.len() > MAX_ZIP_INPUT_BYTES {
        return (
            Outcome::HarnessLimit,
            Outcome::HarnessLimit,
            Outcome::HarnessLimit,
        );
    }

    let metadata = zip::ZipArchive::with_config(
        Config {
            max_entries: Some(4_096),
            ..Config::default()
        },
        Cursor::new(data),
    );
    let eager = OpenOptions::new().read_mode(ReadMode::Eager);
    let lazy = OpenOptions::new().read_mode(ReadMode::Lazy);
    let _ = exercise_calculation(data);
    (
        outcome(metadata),
        outcome(Workbook::open_from_buffer_with_options(data, &eager)),
        outcome(Workbook::open_from_buffer_with_options(data, &lazy)),
    )
}

/// The most work of one calculation of a mutated workbook.
const CALCULATION_LIMITS: FormulaLimits = FormulaLimits {
    operation_range_cells: 1 << 20,
    operation_evaluation_steps: 1 << 20,
    operation_output_bytes: 1 << 24,
    ..FormulaLimits::secure_default()
};

/// Calculates every formula of a workbook that opens, saves it, and opens the result.
pub fn exercise_calculation(data: &[u8]) -> Outcome {
    let Ok(mut workbook) = Workbook::open_from_buffer(data) else {
        return Outcome::Rejected;
    };
    if workbook
        .calculate_all_with_limits(CALCULATION_LIMITS)
        .is_err()
    {
        return Outcome::Rejected;
    }
    let Ok(saved) = workbook.save_to_buffer() else {
        return Outcome::Rejected;
    };
    outcome(Workbook::open_from_buffer(&saved))
}

/// Exercises direct A1 parsing and worksheet XML deserialization.
pub fn exercise_xml_input(data: &[u8]) -> (Outcome, Outcome, Outcome) {
    if data.len() > MAX_XML_INPUT_BYTES {
        return (
            Outcome::HarnessLimit,
            Outcome::HarnessLimit,
            Outcome::HarnessLimit,
        );
    }
    let Ok(text) = std::str::from_utf8(data) else {
        return (Outcome::Rejected, Outcome::Rejected, Outcome::Rejected);
    };

    let worksheet = quick_xml::de::from_str::<WorksheetXml>(text).and_then(|mut worksheet| {
        capture_into(&mut worksheet, data)?;
        Ok(worksheet)
    });
    assert_readers_match(data, &worksheet);

    (
        outcome(parse_a1_reference(text)),
        outcome(CompactCellRef::new(text)),
        outcome(worksheet),
    )
}

/// Asserts that the direct worksheet reader, and its serde path, accept exactly
/// what serde with the capture pass accepts and produce the same worksheet.
///
/// An input with an element named like a serde key has no usable expectation,
/// so the readers only run on it, to find panics.
fn assert_readers_match(data: &[u8], expected: &Result<WorksheetXml, quick_xml::DeError>) {
    let comparable = !has_serde_key_element(data);
    for mode in [ReaderMode::Auto, ReaderMode::Serde] {
        let options = WorksheetReadOptions {
            row_limit: None,
            event_buffer_limit: None,
            mode,
        };
        let direct = read_worksheet(data, &options, || Ok(Cursor::new(Vec::new())));
        if !comparable {
            continue;
        }
        assert_eq!(
            direct.is_ok(),
            expected.is_ok(),
            "{mode:?} reader disagrees with serde: {direct:?} vs {expected:?}"
        );
        if let (Ok(direct), Ok(expected)) = (&direct, expected) {
            assert_eq!(
                format!("{direct:?}"),
                format!("{expected:?}"),
                "{mode:?} reader value"
            );
        }
    }
}

/// Reports whether an element in `data` has a local name that starts with `@`
/// or `$`.
///
/// Such input is not well-formed XML. quick-xml reads it anyway, and its serde
/// layer names attributes `@name` and content `$text` or `$value`, so it
/// cannot tell such an element from the attribute or content.
fn has_serde_key_element(data: &[u8]) -> bool {
    let mut reader = quick_xml::Reader::from_reader(data);
    reader.config_mut().check_end_names = false;
    reader.config_mut().allow_unmatched_ends = true;
    loop {
        match reader.read_event() {
            Ok(Event::Start(tag) | Event::Empty(tag)) => {
                if tag.local_name().as_ref().starts_with(['@', '$']) {
                    return true;
                }
            }
            Ok(Event::Eof) | Err(_) => return false,
            Ok(_) => {}
        }
    }
}

/// Exercises formula parsing and the budgeted evaluator entry point.
pub fn exercise_formula_input(data: &[u8]) -> (Outcome, Outcome) {
    if data.len() > MAX_FORMULA_INPUT_BYTES {
        return (Outcome::HarnessLimit, Outcome::HarnessLimit);
    }
    let Ok(text) = std::str::from_utf8(data) else {
        return (Outcome::Rejected, Outcome::Rejected);
    };
    let _ = exercise_workbook_formula(text);
    let parsed = parse_formula(text);
    let parse_outcome = if parsed.is_ok() {
        Outcome::Accepted
    } else {
        Outcome::Rejected
    };
    let Ok(expression) = parsed else {
        return (parse_outcome, Outcome::Rejected);
    };
    let Ok(budget) = FormulaBudget::for_calculation(FormulaLimits::secure_default()) else {
        return (parse_outcome, Outcome::Rejected);
    };
    let provider = CellSnapshot::new("Sheet1".to_string());
    let mut evaluator = Evaluator::with_budget(&provider, budget);
    (parse_outcome, outcome(evaluator.eval_expr(&expression)))
}

/// Calculates a formula as a workbook does: as one value, as an array, and in a cell.
/// Returns the value of evaluate_formula, or `None` for a failure.
pub fn exercise_workbook_formula(text: &str) -> Option<CellValue> {
    let mut workbook = Workbook::new();
    for (cell, value) in [("A1", 1.5), ("A2", -2.0), ("B1", 45_000.0), ("C3", 1e300)] {
        workbook
            .set_cell_value("Sheet1", cell, value)
            .expect("a number must be writable");
    }
    let value = workbook.evaluate_formula_with_limits("Sheet1", text, CALCULATION_LIMITS);
    let _ = workbook.evaluate_formula_array_with_limits("Sheet1", text, CALCULATION_LIMITS);
    if workbook.set_cell_formula("Sheet1", "E5", text).is_ok() {
        let _ = workbook.calculate_all_with_limits(CALCULATION_LIMITS);
    }
    value.ok()
}

/// Exercises both transfer versions through the shared Rust decoder.
pub fn exercise_transfer_input(data: &[u8]) -> Outcome {
    if data.len() > MAX_TRANSFER_INPUT_BYTES {
        return Outcome::HarnessLimit;
    }
    let Ok(rows) = raw_buffer_to_cells(data) else {
        return Outcome::Rejected;
    };
    let Ok(canonical) = cells_to_raw_buffer(&rows) else {
        return Outcome::Rejected;
    };
    outcome(raw_buffer_to_cells(&canonical))
}

/// Expands a small text recipe or hexadecimal corpus seed into target bytes.
pub fn materialize_seed(seed: &[u8]) -> Vec<u8> {
    let Ok(text) = std::str::from_utf8(seed) else {
        return seed.to_vec();
    };
    let text = text.trim();
    if let Some(hex) = text.strip_prefix("hex:") {
        return decode_hex(hex).unwrap_or_else(|| seed.to_vec());
    }
    if text == "recipe:zip:minimal-workbook" {
        return Workbook::new()
            .save_to_buffer()
            .expect("the canonical workbook corpus recipe must serialize");
    }
    if let Some(value) = text.strip_prefix("recipe:zip:entries:") {
        if let Ok(count) = value.parse::<usize>() {
            return zip_with_entries(count.min(4_097));
        }
    }
    if let Some(value) = text.strip_prefix("recipe:zip:zip64-sector:") {
        if let Ok(size) = value.parse::<usize>() {
            return zip_with_zip64_sector(size.min(1024 * 1024 + 1));
        }
    }
    if text == "recipe:zip:misleading-declared-size" {
        return zip_with_misleading_declared_size();
    }
    if let Some(kind) = text.strip_prefix("recipe:zip:formulas:") {
        if let Some(package) = workbook_with_formulas(kind) {
            return package;
        }
    }
    if let Some(value) = text.strip_prefix("recipe:xml:cell-ref:") {
        return worksheet_with_cell_ref(value).into_bytes();
    }
    if let Some(value) = text.strip_prefix("recipe:xml:cell-ref-digits:") {
        if let Ok(count) = value.parse::<usize>() {
            return worksheet_with_cell_ref(&format!("A{}", "9".repeat(count.min(65_536))))
                .into_bytes();
        }
    }
    if let Some(value) = text.strip_prefix("recipe:formula:parentheses:") {
        if let Ok(count) = value.parse::<usize>() {
            let count = count.min(129);
            return format!("{}1{}", "(".repeat(count), ")".repeat(count)).into_bytes();
        }
    }
    if let Some(value) = text.strip_prefix("recipe:formula:binary-chain:") {
        if let Ok(count) = value.parse::<usize>() {
            return std::iter::repeat_n("1", count.min(514).saturating_add(1))
                .collect::<Vec<_>>()
                .join("+")
                .into_bytes();
        }
    }
    if let Some(value) = text.strip_prefix("recipe:formula:arguments:") {
        if let Ok(count) = value.parse::<usize>() {
            let arguments = vec!["1"; count.min(257)];
            return format!("SUM({})", arguments.join(",")).into_bytes();
        }
    }
    if let Some(value) = text.strip_prefix("recipe:formula:lambdas:") {
        // Functions inside each other, each one called.
        if let Ok(count) = value.parse::<usize>() {
            let count = count.min(129);
            return format!("{}1{}", "LAMBDA(x,x+".repeat(count), ")(1)".repeat(count))
                .into_bytes();
        }
    }
    if let Some(value) = text.strip_prefix("recipe:formula:doubling-let:") {
        // The text doubles with every name.
        if let Ok(count) = value.parse::<usize>() {
            let count = count.min(100);
            let names: String = (1..=count)
                .map(|index| format!("t{index}_,t{0}_&t{0}_,", index - 1))
                .collect();
            return format!("LET(t0_,\"x\",{names}LEN(t{count}_))").into_bytes();
        }
    }
    if text == "recipe:transfer:v1-max-cell-count" {
        return transfer_max_cell_count(false);
    }
    if text == "recipe:transfer:v2-max-cell-count" {
        return transfer_max_cell_count(true);
    }
    if text == "recipe:transfer:v2-duplicate-rows" {
        return transfer_v2_rows(&[1, 1]);
    }
    if text == "recipe:transfer:v2-descending-rows" {
        return transfer_v2_rows(&[2, 1]);
    }
    if text == "recipe:transfer:v2-duplicate-columns" {
        return transfer_duplicate_columns(true);
    }
    if text == "recipe:transfer:v1-sparse-duplicate-columns" {
        return transfer_duplicate_columns(false);
    }
    seed.to_vec()
}

fn outcome<T, E>(result: Result<T, E>) -> Outcome {
    if result.is_ok() {
        Outcome::Accepted
    } else {
        Outcome::Rejected
    }
}

fn decode_hex(input: &str) -> Option<Vec<u8>> {
    let digits: Vec<_> = input
        .bytes()
        .filter(|byte| !byte.is_ascii_whitespace())
        .collect();
    if digits.len() % 2 != 0 {
        return None;
    }
    digits
        .as_chunks::<2>()
        .0
        .iter()
        .map(|pair| {
            let high = (pair[0] as char).to_digit(16)?;
            let low = (pair[1] as char).to_digit(16)?;
            Some(((high << 4) | low) as u8)
        })
        .collect()
}

fn zip_with_entries(count: usize) -> Vec<u8> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..count {
        writer
            .start_file(format!("entry-{index}"), SimpleFileOptions::default())
            .expect("bounded corpus ZIP entry must serialize");
    }
    writer
        .finish()
        .expect("bounded corpus ZIP must finish")
        .into_inner()
}

fn zip_with_zip64_sector(size: usize) -> Vec<u8> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    writer.set_raw_zip64_comment(Some(vec![0; size].into_boxed_slice()));
    writer
        .start_file("entry", SimpleFileOptions::default())
        .expect("bounded corpus ZIP entry must serialize");
    writer
        .finish()
        .expect("bounded ZIP64 corpus must finish")
        .into_inner()
}

fn zip_with_misleading_declared_size() -> Vec<u8> {
    let mut bytes = Workbook::new()
        .save_to_buffer()
        .expect("the canonical workbook corpus recipe must serialize");
    let signature = [0x50, 0x4b, 0x01, 0x02];
    let offset = bytes
        .windows(signature.len())
        .position(|window| window == signature)
        .expect("workbook ZIP must contain a central-directory entry");
    bytes[offset + 24..offset + 28].copy_from_slice(&u32::MAX.to_le_bytes());
    bytes
}

/// The cells of the workbook that a seed "recipe:zip:formulas:" names, or `None` for an
/// unknown one.
fn hostile_formula_cells(kind: &str) -> Option<&'static str> {
    Some(match kind {
        "array-ranges-overlap" => {
            r#"<row r="1"><c r="C1"><f t="array" ref="C1:C3">A1:A3*2</f></c><c r="D1"><f t="array" ref="C1:D9">1+1</f></c></row><row r="2"><c r="C2"><f t="array" ref="C2:C4">C1:C3+1</f></c></row>"#
        }
        "array-range-reversed" => {
            r#"<row r="1"><c r="C1"><f t="array" ref="D3:C1">ROW()</f></c></row><row r="5"><c r="E5"><f t="array" ref="E5:A1">1+1</f></c></row>"#
        }
        "array-range-outside-grid" => {
            r#"<row r="1"><c r="C1"><f t="array" ref="C1:XFE1048577">1+1</f></c><c r="D1"><f t="array" ref="A0:B-1">1+1</f></c><c r="E1"><f t="array" ref="">1+1</f></c></row>"#
        }
        "dynamic-array-without-metadata" => {
            r#"<row r="1"><c r="C1" cm="1"><f t="array" ref="C1:C3">_xlfn.SEQUENCE(3)</f></c><c r="D1" cm="4294967295" vm="4294967295"><f t="array" ref="D1">_xlfn.SEQUENCE(3)</f></c></row>"#
        }
        "names-in-a-cycle" => {
            r#"<row r="1"><c r="C1"><f>LoopA</f></c><c r="D1"><f>Itself</f></c><c r="E1"><f>Grow8</f></c><c r="F1"><f>Endless(1)</f></c></row>"#
        }
        "table-with-broken-range" => {
            r#"<row r="5"><c r="C5"><f>SUM(Broken[Qty])</f></c><c r="D5"><f>ROWS(Broken[#All])</f></c><c r="E5"><f>Broken[[#Totals],[Item]]</f></c></row>"#
        }
        _ => return None,
    })
}

/// Names that lead back to themselves, or whose text doubles with every name.
const HOSTILE_NAMES: [(&str, &str); 12] = [
    ("Endless", "_xlfn.LAMBDA(_xlpm.n,Endless(_xlpm.n+1))"),
    ("Grow1", "1+1"),
    ("Grow2", "Grow1+Grow1"),
    ("Grow3", "Grow2+Grow2"),
    ("Grow4", "Grow3+Grow3"),
    ("Grow5", "Grow4+Grow4"),
    ("Grow6", "Grow5+Grow5"),
    ("Grow7", "Grow6+Grow6"),
    ("Grow8", "Grow7+Grow7"),
    ("Itself", "Itself"),
    ("LoopA", "LoopB+1"),
    ("LoopB", "LoopA+1"),
];

/// A workbook with the cells of [`hostile_formula_cells`], and with the names or the
/// table that they use.
fn workbook_with_formulas(kind: &str) -> Option<Vec<u8>> {
    use sheetkit_core::table::{TableColumn, TableConfig};

    let cells = hostile_formula_cells(kind)?;
    let mut workbook = Workbook::new();
    if kind == "table-with-broken-range" {
        let column = |name: &str| TableColumn {
            name: name.to_string(),
            totals_row_function: None,
            totals_row_label: None,
        };
        let table = TableConfig {
            name: "Broken".to_string(),
            display_name: "Broken".to_string(),
            range: "A1:B3".to_string(),
            columns: vec![column("Item"), column("Qty")],
            ..TableConfig::default()
        };
        workbook
            .add_table("Sheet1", &table)
            .expect("the corpus table must be valid");
    }
    let package = workbook
        .save_to_buffer()
        .expect("the corpus workbook must serialize");
    let mut archive =
        zip::ZipArchive::new(Cursor::new(package)).expect("the corpus workbook must be a ZIP");
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut entry = archive
            .by_index(index)
            .expect("corpus ZIP entry must be readable");
        let mut text = String::new();
        entry
            .read_to_string(&mut text)
            .expect("corpus parts must be UTF-8");
        match entry.name() {
            "xl/worksheets/sheet1.xml" => {
                let start = text.find("<sheetData").expect("a worksheet has cells");
                let end = ["</sheetData>", "<sheetData/>"]
                    .into_iter()
                    .find_map(|end| Some(text.find(end)? + end.len()))
                    .expect("sheetData must end");
                text.replace_range(start..end, &format!("<sheetData>{cells}</sheetData>"));
            }
            "xl/workbook.xml" if kind == "names-in-a-cycle" => {
                let names: String = HOSTILE_NAMES
                    .iter()
                    .map(|(name, text)| {
                        format!("<definedName name=\"{name}\">{text}</definedName>")
                    })
                    .collect();
                let names = format!("</sheets><definedNames>{names}</definedNames>");
                text = text.replace("</sheets>", &names);
            }
            name if name.starts_with("xl/tables/") => {
                text = text.replace("ref=\"A1:B3\"", "ref=\"B9:A0\"");
            }
            _ => {}
        }
        writer
            .start_file(entry.name(), SimpleFileOptions::default())
            .expect("bounded corpus ZIP entry must serialize");
        writer
            .write_all(text.as_bytes())
            .expect("bounded corpus ZIP entry must serialize");
    }
    let package = writer.finish().expect("bounded corpus ZIP must finish");
    Some(package.into_inner())
}

fn worksheet_with_cell_ref(cell_ref: &str) -> String {
    let row = parse_a1_reference(cell_ref)
        .map(|reference| reference.row())
        .unwrap_or(1);
    format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="{row}"><c r="{cell_ref}"><v>1</v></c></row></sheetData></worksheet>"#
    )
}

fn transfer_max_cell_count(v2: bool) -> Vec<u8> {
    let mut bytes = Vec::with_capacity(26);
    bytes.extend_from_slice(if v2 { b"2RKS" } else { b"DRKS" });
    bytes.extend_from_slice(&(if v2 { 2_u16 } else { 1_u16 }).to_le_bytes());
    bytes.extend_from_slice(&1_u32.to_le_bytes());
    bytes.extend_from_slice(&1_u16.to_le_bytes());
    bytes.extend_from_slice(&(if v2 { 0_u32 } else { 1_u32 }).to_le_bytes());
    bytes.extend_from_slice(&1_u32.to_le_bytes());
    bytes.extend_from_slice(&0_u32.to_le_bytes());
    if !v2 {
        bytes.extend_from_slice(&0_u32.to_le_bytes());
        bytes.extend_from_slice(&0_u32.to_le_bytes());
    }
    bytes.extend_from_slice(&u16::MAX.to_le_bytes());
    bytes
}

fn transfer_v2_rows(rows: &[u32]) -> Vec<u8> {
    let mut bytes = Vec::new();
    bytes.extend_from_slice(b"2RKS");
    bytes.extend_from_slice(&2_u16.to_le_bytes());
    bytes.extend_from_slice(&(rows.len() as u32).to_le_bytes());
    bytes.extend_from_slice(&1_u16.to_le_bytes());
    bytes.extend_from_slice(&0_u32.to_le_bytes());
    for (index, row) in rows.iter().enumerate() {
        bytes.extend_from_slice(&row.to_le_bytes());
        bytes.extend_from_slice(&((index * 2) as u32).to_le_bytes());
    }
    for _ in rows {
        bytes.extend_from_slice(&0_u16.to_le_bytes());
    }
    bytes
}

fn transfer_duplicate_columns(v2: bool) -> Vec<u8> {
    let mut bytes = Vec::new();
    bytes.extend_from_slice(if v2 { b"2RKS" } else { b"DRKS" });
    bytes.extend_from_slice(&(if v2 { 2_u16 } else { 1_u16 }).to_le_bytes());
    bytes.extend_from_slice(&1_u32.to_le_bytes());
    bytes.extend_from_slice(&2_u16.to_le_bytes());
    bytes.extend_from_slice(&(if v2 { 0_u32 } else { 1_u32 }).to_le_bytes());
    bytes.extend_from_slice(&1_u32.to_le_bytes());
    bytes.extend_from_slice(&0_u32.to_le_bytes());
    if !v2 {
        bytes.extend_from_slice(&0_u32.to_le_bytes());
        bytes.extend_from_slice(&0_u32.to_le_bytes());
    }
    bytes.extend_from_slice(&2_u16.to_le_bytes());
    for _ in 0..2 {
        bytes.extend_from_slice(&0_u16.to_le_bytes());
        bytes.push(0);
        if !v2 {
            bytes.extend_from_slice(&[0; 8]);
        }
    }
    bytes
}

/// Exercises the direct worksheet writer against quick-xml's serializer.
///
/// For a worksheet that deserializes, the writer under
/// `CharPolicy::Keep` must equal quick-xml's output, and under
/// `CharPolicy::Drop` it must equal that output without the characters
/// XML 1.0 cannot carry, parse to the end and hold only such characters.
pub fn exercise_worksheet_write_input(data: &[u8]) -> Outcome {
    /// Removes characters outside XML 1.0 `Char` from serialized pieces only.
    struct FilterSink(String);

    impl sheetkit_xml::sheet_writer::WorksheetSink for FilterSink {
        fn serialized(&mut self, xml: &str) -> std::fmt::Result {
            self.0.extend(
                xml.chars()
                    .filter(|&ch| sheetkit_xml::xstring::is_xml_char(ch)),
            );
            Ok(())
        }

        fn direct(&mut self, xml: &str) -> std::fmt::Result {
            self.0.push_str(xml);
            Ok(())
        }
    }

    if data.len() > MAX_XML_INPUT_BYTES {
        return Outcome::HarnessLimit;
    }
    let Ok(text) = std::str::from_utf8(data) else {
        return Outcome::Rejected;
    };
    let Ok(worksheet) = quick_xml::de::from_str::<WorksheetXml>(text) else {
        return Outcome::Rejected;
    };

    let keep = sheetkit_xml::sheet_writer::worksheet_to_string(&worksheet);
    let expected = quick_xml::se::to_string(&worksheet);
    let expected = match (keep, expected) {
        (Ok(keep), Ok(expected)) => {
            assert_eq!(
                keep, expected,
                "the writer must equal quick-xml's serializer"
            );
            expected
        }
        (Err(_), Err(_)) => return Outcome::Accepted,
        (keep, expected) => panic!(
            "only one serializer failed: writer {:?}, quick-xml {:?}",
            keep.err(),
            expected.err()
        ),
    };

    let mut sink = FilterSink(String::new());
    sheetkit_xml::sheet_writer::write_worksheet(
        &worksheet,
        sheetkit_xml::sheet_writer::CharPolicy::Drop,
        &mut sink,
    )
    .expect("a string sink cannot fail");
    let drop = sink.0;
    let filtered: String = expected
        .chars()
        .filter(|&ch| sheetkit_xml::xstring::is_xml_char(ch))
        .collect();
    assert_eq!(
        drop, filtered,
        "Drop must remove exactly the non-XML characters"
    );
    assert!(drop.chars().all(sheetkit_xml::xstring::is_xml_char));
    let mut reader = quick_xml::Reader::from_str(&drop);
    reader.config_mut().check_end_names = true;
    loop {
        match reader.read_event() {
            Ok(Event::Eof) => break,
            Ok(_) => {}
            Err(error) => panic!("the written worksheet is not well-formed: {error}"),
        }
    }
    Outcome::Accepted
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Compares `xml` with the worksheet that serde reads from `expected`.
    fn compare(xml: &str, expected: &str) {
        let expected = quick_xml::de::from_str::<WorksheetXml>(expected);
        assert!(expected.is_ok());
        assert_readers_match(xml.as_bytes(), &expected);
    }

    const ROW_1: &str = r#"<worksheet><sheetData><row r="1"/></sheetData></worksheet>"#;
    const ROW_2: &str = r#"<worksheet><sheetData><row r="2"/></sheetData></worksheet>"#;

    #[test]
    #[should_panic(expected = "reader value")]
    fn a_value_mismatch_in_ordinary_input_is_reported() {
        compare(ROW_1, ROW_2);
    }

    #[test]
    #[should_panic(expected = "reader disagrees with serde")]
    fn an_acceptance_mismatch_in_ordinary_input_is_reported() {
        compare("<worksheet><sheetData>", ROW_1);
    }

    #[test]
    fn only_elements_named_like_serde_keys_are_not_compared() {
        compare("<worksheet><@xmlns/><sheetData/></worksheet>", ROW_1);
        for skipped in [
            "<a><@b/></a>",
            "<a><x:@b></a>",
            "<a></b><$text>1</$text></a>",
        ] {
            assert!(has_serde_key_element(skipped.as_bytes()), "{skipped}");
        }
        for compared in [
            ROW_1,
            r#"<a b="<@c>">@d $e</a>"#,
            "<a><!-- <@b/> --></a>",
            "<a><![CDATA[<$text>]]></a>",
        ] {
            assert!(!has_serde_key_element(compared.as_bytes()), "{compared}");
        }
    }
}
