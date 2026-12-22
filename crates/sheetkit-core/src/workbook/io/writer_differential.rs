//! Differential tests: the direct worksheet and shared string writers
//! against quick-xml's serializer, which `FORCE_SERDE_WRITER` selects as the
//! oracle.

use std::fmt;
use std::io::{Read as _, Write as _};
use std::path::Path;

use sheetkit_xml::raw::{XmlFragment, XmlFragmentChild};
use sheetkit_xml::shared_strings::{
    BoolVal, Color, FontCharset, FontFamily, FontName, FontScheme, FontSize, PhoneticText, RPr, Si,
    Sst, Underline, VertAlign, R, T,
};
use sheetkit_xml::sheet_writer::{
    worksheet_to_string, write_worksheet, CharPolicy, WorksheetOverlay, WorksheetSink,
};
use sheetkit_xml::sst_writer::{shared_strings_len_bound, write_shared_strings};
use sheetkit_xml::worksheet::{
    Cell, CellFormula, CellTypeTag, CompactCellRef, InlineString, LegacyDrawingRef, PhoneticRun,
    Row, SheetData, WorksheetXml,
};
use sheetkit_xml::worksheet_capture::{OpaqueChild, WorksheetSlot};
use zip::write::SimpleFileOptions;
use zip::CompressionMethod;

use super::{
    shared_strings_fit, write_shared_strings_part, write_worksheet_part, write_xml_part,
    FORCE_SERDE_WRITER,
};
use crate::cell::CellValue;
use crate::error::Error;
use crate::save::SaveLimits;
use crate::sst::SharedStringTable;
use crate::utils::xml_output::{sanitize_xml_document, XmlOutputSanitizer};
use crate::workbook::Workbook;

/// Seeded xorshift64 generator for reproducible test inputs.
struct XorShift(u64);

impl XorShift {
    fn new(seed: u64) -> Self {
        Self(seed.max(1))
    }

    fn next(&mut self) -> u64 {
        let mut x = self.0;
        x ^= x << 13;
        x ^= x >> 7;
        x ^= x << 17;
        self.0 = x;
        x
    }

    fn below(&mut self, bound: u64) -> u64 {
        self.next() % bound
    }

    fn index(&mut self, len: usize) -> usize {
        usize::try_from(self.below(u64::try_from(len).unwrap_or(1))).unwrap_or(0)
    }

    fn chance(&mut self, percent: u64) -> bool {
        self.below(100) < percent
    }
}

/// Restores the direct writer when dropped, also after a panic.
struct OracleGuard;

impl Drop for OracleGuard {
    fn drop(&mut self) {
        FORCE_SERDE_WRITER.with(|force| force.set(false));
    }
}

/// Runs `run` with worksheet saves on quick-xml's serializer.
fn with_oracle<T>(run: impl FnOnce() -> T) -> T {
    FORCE_SERDE_WRITER.with(|force| force.set(true));
    let _guard = OracleGuard;
    run()
}

fn package_parts(bytes: &[u8]) -> Vec<(String, Vec<u8>)> {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    (0..archive.len())
        .map(|index| {
            let mut entry = archive.by_index(index).unwrap();
            let mut data = Vec::new();
            entry.read_to_end(&mut data).unwrap();
            (entry.name().to_string(), data)
        })
        .collect()
}

fn first_difference(left: &[u8], right: &[u8]) -> String {
    let at = left
        .iter()
        .zip(right)
        .position(|(a, b)| a != b)
        .unwrap_or(left.len().min(right.len()));
    let start = at.saturating_sub(80);
    format!(
        "first difference at byte {at} (lengths {} and {}):\n  writer: {:?}\n  oracle: {:?}",
        left.len(),
        right.len(),
        String::from_utf8_lossy(&left[start..(at + 80).min(left.len())]),
        String::from_utf8_lossy(&right[start..(at + 80).min(right.len())]),
    )
}

fn u16_at(bytes: &[u8], at: usize) -> usize {
    usize::from(u16::from_le_bytes([bytes[at], bytes[at + 1]]))
}

fn u32_at(bytes: &[u8], at: usize) -> usize {
    usize::try_from(u32::from_le_bytes([
        bytes[at],
        bytes[at + 1],
        bytes[at + 2],
        bytes[at + 3],
    ]))
    .unwrap()
}

const LOCAL_HEADER: [u8; 4] = [0x50, 0x4B, 0x03, 0x04];
const CENTRAL_HEADER: [u8; 4] = [0x50, 0x4B, 0x01, 0x02];
const END_RECORD: [u8; 4] = [0x50, 0x4B, 0x05, 0x06];

/// The header bytes of an archive with the fields that depend on the
/// compressed bytes (compressed sizes and offsets) zeroed.
struct ArchiveHeaders {
    /// Per entry: name, local header, central directory header.
    entries: Vec<(String, Vec<u8>, Vec<u8>)>,
    end_record: Vec<u8>,
}

/// Reads the headers of a ZIP32 archive and checks its layout: the entries
/// follow each other without gaps in central-directory order, each local
/// header agrees with its central-directory header, and the central
/// directory ends at the end record.
fn archive_headers(label: &str, bytes: &[u8]) -> ArchiveHeaders {
    let end = bytes
        .windows(4)
        .rposition(|window| window == END_RECORD)
        .unwrap_or_else(|| panic!("{label}: no end of central directory record"));
    assert!(end + 22 <= bytes.len(), "{label}: truncated end record");
    let count = u16_at(bytes, end + 10);
    let directory_size = u32_at(bytes, end + 12);
    let directory_offset = u32_at(bytes, end + 16);
    assert_eq!(
        directory_offset + directory_size,
        end,
        "{label}: the central directory does not end at the end record"
    );
    let mut end_record = bytes[end..].to_vec();
    end_record[16..20].fill(0);

    let mut entries = Vec::with_capacity(count);
    let mut at = directory_offset;
    let mut next_local = 0;
    for _ in 0..count {
        assert_eq!(
            bytes[at..at + 4],
            CENTRAL_HEADER,
            "{label}: bad central header"
        );
        let compressed = u32_at(bytes, at + 20);
        let name_len = u16_at(bytes, at + 28);
        let header_end = at + 46 + name_len + u16_at(bytes, at + 30) + u16_at(bytes, at + 32);
        let name_bytes = &bytes[at + 46..at + 46 + name_len];
        let name = String::from_utf8(name_bytes.to_vec()).unwrap();
        let local = u32_at(bytes, at + 42);
        assert_eq!(
            local, next_local,
            "{label}: {name} does not follow the previous entry"
        );
        assert_eq!(
            bytes[local..local + 4],
            LOCAL_HEADER,
            "{label}: {name}: bad local header"
        );
        // Version needed, flags, method, time, date, CRC-32 and both sizes.
        assert_eq!(
            bytes[local + 4..local + 26],
            bytes[at + 6..at + 28],
            "{label}: {name}: local and central headers differ"
        );
        let local_name_len = u16_at(bytes, local + 26);
        assert_eq!(
            &bytes[local + 30..local + 30 + local_name_len],
            name_bytes,
            "{label}: {name}: local and central names differ"
        );
        let local_end = local + 30 + local_name_len + u16_at(bytes, local + 28);
        let mut local_header = bytes[local..local_end].to_vec();
        local_header[18..22].fill(0);
        let mut central_header = bytes[at..header_end].to_vec();
        central_header[20..24].fill(0);
        central_header[42..46].fill(0);
        entries.push((name, local_header, central_header));
        next_local = local_end + compressed;
        at = header_end;
    }
    assert_eq!(at, end, "{label}: central directory size mismatch");
    assert_eq!(
        next_local, directory_offset,
        "{label}: bytes between the last entry and the central directory"
    );
    ArchiveHeaders {
        entries,
        end_record,
    }
}

/// Entry names and order, every header field SheetKit sets (method,
/// modification time, flags, extra fields, sizes and CRC-32 of the
/// decompressed data), and every decompressed part must be equal. The
/// compressed bytes may differ: the deflate backend comes from the
/// application's dependency graph, and some backends compress the same
/// input differently when it arrives in different write calls.
fn assert_same_archive(label: &str, writer: &[u8], oracle: &[u8]) {
    let writer_headers = archive_headers(label, writer);
    let oracle_headers = archive_headers(label, oracle);
    let writer_parts = package_parts(writer);
    let oracle_parts = package_parts(oracle);
    let writer_names: Vec<&str> = writer_parts.iter().map(|(name, _)| name.as_str()).collect();
    let oracle_names: Vec<&str> = oracle_parts.iter().map(|(name, _)| name.as_str()).collect();
    assert_eq!(writer_names, oracle_names, "{label}: part lists differ");
    let header_names: Vec<&str> = writer_headers
        .entries
        .iter()
        .map(|(name, _, _)| name.as_str())
        .collect();
    assert_eq!(header_names, writer_names, "{label}: header names differ");
    for ((name, writer_local, writer_central), (_, oracle_local, oracle_central)) in
        writer_headers.entries.iter().zip(&oracle_headers.entries)
    {
        assert_eq!(
            writer_local, oracle_local,
            "{label}: local header of {name} differs"
        );
        assert_eq!(
            writer_central, oracle_central,
            "{label}: central header of {name} differs"
        );
    }
    assert_eq!(
        writer_headers.end_record, oracle_headers.end_record,
        "{label}: end records differ"
    );
    for ((name, left), (_, right)) in writer_parts.iter().zip(&oracle_parts) {
        assert!(
            left == right,
            "{label}: part {name} differs; {}",
            first_difference(left, right)
        );
    }
}

/// The archive opens, as trusted SheetKit output, as a workbook with the
/// sheets of the saved workbook.
fn assert_opens(label: &str, archive: &[u8], workbook: &Workbook) {
    let options = crate::workbook::OpenOptions::new().trust(crate::trust::Trust::Trusted);
    let reopened = Workbook::open_from_buffer_with_options(archive, &options)
        .unwrap_or_else(|error| panic!("{label}: the saved archive does not open: {error}"));
    assert_eq!(
        reopened.sheet_names(),
        workbook.sheet_names(),
        "{label}: sheet lists differ after reopening"
    );
}

/// Every worksheet part parses to the end with end-name checks and holds
/// only characters XML 1.0 can carry.
fn assert_worksheets_well_formed(label: &str, archive: &[u8]) {
    for (name, data) in package_parts(archive) {
        if !(name.starts_with("xl/worksheets/") && name.ends_with(".xml")) {
            continue;
        }
        let text = std::str::from_utf8(&data)
            .unwrap_or_else(|error| panic!("{label}: {name} is not UTF-8: {error}"));
        assert!(
            text.chars().all(sheetkit_xml::xstring::is_xml_char),
            "{label}: {name} holds a character outside XML 1.0 Char"
        );
        assert_well_formed(label, &name, text);
    }
}

fn assert_well_formed(label: &str, name: &str, text: &str) {
    let mut reader = quick_xml::Reader::from_str(text);
    reader.config_mut().check_end_names = true;
    loop {
        match reader.read_event() {
            Ok(quick_xml::events::Event::Eof) => break,
            Ok(_) => {}
            Err(error) => panic!("{label}: {name} is not well-formed: {error}"),
        }
    }
}

/// Saves `workbook` with the writer and with the oracle and compares the
/// results, then checks that a second writer save gives the same bytes and
/// that the archive opens. Returns the writer's archive when both saves
/// succeed.
fn assert_same_save(label: &str, workbook: &Workbook) -> Option<Vec<u8>> {
    let writer = workbook.save_to_buffer();
    let oracle = with_oracle(|| workbook.save_to_buffer());
    match (writer, oracle) {
        (Ok(writer), Ok(oracle)) => {
            assert_same_archive(label, &writer, &oracle);
            let again = workbook.save_to_buffer().unwrap();
            assert!(writer == again, "{label}: two saves differ");
            assert_opens(label, &writer, workbook);
            assert_worksheets_well_formed(label, &writer);
            Some(writer)
        }
        (Err(writer), Err(oracle)) => {
            assert_eq!(
                writer.to_string(),
                oracle.to_string(),
                "{label}: errors differ"
            );
            None
        }
        (writer, oracle) => panic!(
            "{label}: one save failed: writer {:?}, oracle {:?}",
            writer.map(|bytes| bytes.len()),
            oracle.map(|bytes| bytes.len())
        ),
    }
}

/// Hydrates every worksheet and marks it dirty, so saves serialize it.
fn dirty_every_sheet(workbook: &mut Workbook) {
    let names: Vec<String> = workbook
        .sheet_names()
        .into_iter()
        .map(str::to_string)
        .collect();
    for name in names {
        workbook.worksheet_mut(&name).unwrap();
    }
}

/// A default workbook package whose first worksheet is `sheet_xml`.
fn package_with_sheet(sheet_xml: &str) -> Vec<u8> {
    let base = Workbook::new().save_to_buffer().unwrap();
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for (name, data) in package_parts(&base) {
        zip.start_file(name.as_str(), options).unwrap();
        if name == "xl/worksheets/sheet1.xml" {
            zip.write_all(sheet_xml.as_bytes()).unwrap();
        } else {
            zip.write_all(&data).unwrap();
        }
    }
    zip.finish().unwrap().into_inner()
}

const MAIN_NS: &str = sheetkit_xml::namespaces::SPREADSHEET_ML;
const REL_NS: &str = sheetkit_xml::namespaces::RELATIONSHIPS;

fn sheet_document(sheet_data: &str) -> String {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <worksheet xmlns=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\">{sheet_data}</worksheet>"
    )
}

fn values_workbook() -> Workbook {
    let mut workbook = Workbook::new();
    let numbers = [
        0.0,
        1.0,
        -1.0,
        3.25,
        -0.5,
        1e300,
        1e-300,
        123_456_789_012_345_680_000.0,
        f64::MIN_POSITIVE,
        0.1 + 0.2,
    ];
    for (index, number) in numbers.iter().enumerate() {
        workbook
            .set_cell_value(
                "Sheet1",
                &format!("A{}", index + 1),
                CellValue::Number(*number),
            )
            .unwrap();
    }
    workbook
        .set_cell_value("Sheet1", "B1", CellValue::Bool(true))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "B2", CellValue::Bool(false))
        .unwrap();
    for (index, error) in [
        "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
    ]
    .iter()
    .enumerate()
    {
        workbook
            .set_cell_value(
                "Sheet1",
                &format!("C{}", index + 1),
                CellValue::Error((*error).to_string()),
            )
            .unwrap();
    }
    let strings = [
        "plain",
        "",
        "  leading and trailing  ",
        "tab\there",
        "line\nfeed",
        "carriage\rreturn",
        "crlf\r\nend",
        "_x0041_",
        "\u{FEFF}bom",
        "astral \u{1F600} \u{10FFFF}",
        "<a href=\"x\">&amp; it's</a>",
    ];
    for (index, text) in strings.iter().enumerate() {
        workbook
            .set_cell_value(
                "Sheet1",
                &format!("D{}", index + 1),
                CellValue::String((*text).to_string()),
            )
            .unwrap();
    }
    workbook
        .set_cell_value("Sheet1", "E1", CellValue::Date(45_000.5))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "E2", CellValue::Date(1.0))
        .unwrap();
    workbook
}

fn inline_and_formula_workbook() -> Workbook {
    let rows = "<sheetData>\
        <row r=\"1\" spans=\"1:4\">\
          <c r=\"A1\" t=\"inlineStr\"><is><t>plain</t></is></c>\
          <c r=\"B1\" t=\"inlineStr\"><is><t></t></is></c>\
          <c r=\"C1\" t=\"inlineStr\"><is/></c>\
          <c r=\"D1\" t=\"inlineStr\"><is><t xml:space=\"preserve\">  spaced  </t></is></c>\
        </row>\
        <row r=\"2\">\
          <c r=\"A2\" t=\"inlineStr\"><is><t>tab&#9;lf&#10;cr&#13;crlf&#13;&#10;</t></is></c>\
          <c r=\"B2\" t=\"inlineStr\"><is><t>_x005F_x0041_ and _x0041_</t></is></c>\
          <c r=\"C2\" t=\"inlineStr\"><is><t>ctl _x0001_ nc _xFFFE_ bom \u{FEFF} astral \u{1F600}</t></is></c>\
          <c r=\"D2\" t=\"inlineStr\"><is><t>&lt;b&gt;&amp;&quot;'</t></is></c>\
        </row>\
        <row r=\"3\">\
          <c r=\"A3\" t=\"inlineStr\"><is><r><rPr><b/><sz val=\"11\"/></rPr><t xml:space=\"preserve\"> bold </t></r><r><t>tail &amp; _x0001_</t></r></is></c>\
          <c r=\"B3\" t=\"inlineStr\"><is><t>base</t><rPh sb=\"0\" eb=\"2\">ruby</rPh></is></c>\
        </row>\
        <row r=\"4\">\
          <c r=\"A4\"><v>2</v></c>\
          <c r=\"B4\"><f t=\"shared\" ref=\"B4:B6\" si=\"0\">A4*2</f><v>4</v></c>\
          <c r=\"C4\"><f t=\"array\" ref=\"C4:C5\">SUM(A4:A5)</f><v>2</v></c>\
          <c r=\"D4\"><f></f><v>0</v></c>\
        </row>\
        <row r=\"5\">\
          <c r=\"B5\"><f t=\"shared\" si=\"0\"/><v>0</v></c>\
          <c r=\"D5\" t=\"str\"><f>\"a\"&amp;\"&lt;b&gt;\"</f><v>a&lt;b&gt;</v></c>\
          <c r=\"E5\" t=\"b\"><f>TRUE()</f><v>1</v></c>\
          <c r=\"F5\" t=\"e\"><f>1/0</f><v>#DIV/0!</v></c>\
          <c r=\"G5\" t=\"str\"><f>\"\u{FFFF}\u{1}\"</f><v>x\u{1}\u{B}\u{FFFE}y</v></c>\
        </row>\
        <row r=\"6\" ht=\"15.75\" customHeight=\"1\" hidden=\"1\" outlineLevel=\"2\">\
          <c r=\"B6\"><f t=\"shared\" si=\"0\"/><v>0</v></c>\
          <c r=\"C6\"><v></v></c>\
        </row>\
        <row r=\"10\"/>\
      </sheetData>";
    let package = package_with_sheet(&sheet_document(rows));
    let mut workbook = Workbook::open_from_buffer(&package).unwrap();
    dirty_every_sheet(&mut workbook);
    workbook
}

fn api_formula_and_style_workbook() -> Workbook {
    let mut workbook = Workbook::new();
    for row in 1..=5u32 {
        workbook
            .set_cell_value(
                "Sheet1",
                &format!("A{row}"),
                CellValue::Number(f64::from(row)),
            )
            .unwrap();
    }
    workbook.set_cell_formula("Sheet1", "B1", "A1*2").unwrap();
    workbook.fill_formula("Sheet1", "C1:C5", "A1+B1").unwrap();
    workbook.set_cell_formula("Sheet1", "D1", "").unwrap_or(());
    for (cell, result) in [
        ("E1", CellValue::String("text <&>".to_string())),
        ("E2", CellValue::Number(4.5)),
        ("E3", CellValue::Bool(true)),
        ("E4", CellValue::Error("#N/A".to_string())),
    ] {
        workbook
            .set_cell_value(
                "Sheet1",
                cell,
                CellValue::Formula {
                    expr: "A1".to_string(),
                    result: Some(Box::new(result)),
                },
            )
            .unwrap();
    }
    workbook
        .set_cell_rich_text(
            "Sheet1",
            "F1",
            vec![
                crate::rich_text::RichTextRun {
                    text: "bold ".to_string(),
                    font: Some("Arial".to_string()),
                    size: Some(12.0),
                    bold: true,
                    italic: false,
                    color: Some("#FF0000".to_string()),
                },
                crate::rich_text::RichTextRun {
                    text: " plain".to_string(),
                    font: None,
                    size: None,
                    bold: false,
                    italic: true,
                    color: None,
                },
            ],
        )
        .unwrap();
    let bold = workbook
        .add_style(&crate::style::Style {
            font: Some(crate::style::FontStyle {
                bold: true,
                ..Default::default()
            }),
            ..Default::default()
        })
        .unwrap();
    workbook.set_cell_style("Sheet1", "A1", bold).unwrap();
    workbook.set_cell_style("Sheet1", "G7", bold).unwrap();
    workbook.set_row_height("Sheet1", 2, 15.75).unwrap();
    workbook.set_row_height("Sheet1", 20, 0.25).unwrap();
    workbook.set_row_visible("Sheet1", 3, false).unwrap();
    workbook.set_row_outline_level("Sheet1", 4, 3).unwrap();
    workbook.set_row_style("Sheet1", 5, bold).unwrap();
    workbook.new_sheet("Empty").unwrap();
    workbook
}

fn feature_workbook() -> Workbook {
    let mut workbook = Workbook::new();
    for row in 1..=6u32 {
        for (column, value) in [("A", f64::from(row)), ("B", f64::from(row) * 1.5)] {
            workbook
                .set_cell_value(
                    "Sheet1",
                    &format!("{column}{row}"),
                    CellValue::Number(value),
                )
                .unwrap();
        }
    }
    workbook.merge_cells("Sheet1", "D1", "E2").unwrap();
    workbook
        .set_cell_hyperlink(
            "Sheet1",
            "A1",
            crate::hyperlink::HyperlinkType::External("https://example.com/?a=1&b=<2>".to_string()),
            Some("Example & \"quotes\""),
            Some("Tip\twith tab"),
        )
        .unwrap();
    workbook
        .set_cell_hyperlink(
            "Sheet1",
            "A2",
            crate::hyperlink::HyperlinkType::Internal("Sheet1!B2".to_string()),
            None,
            None,
        )
        .unwrap();
    let rules = [
        crate::conditional::ConditionalFormatRule {
            rule_type: crate::conditional::ConditionalFormatType::CellIs {
                operator: crate::conditional::CfOperator::GreaterThan,
                formula: "3".to_string(),
                formula2: None,
            },
            format: None,
            priority: Some(1),
            stop_if_true: false,
        },
        crate::conditional::ConditionalFormatRule {
            rule_type: crate::conditional::ConditionalFormatType::Expression {
                formula: "A1>B1".to_string(),
            },
            format: None,
            priority: Some(2),
            stop_if_true: true,
        },
    ];
    workbook
        .set_conditional_format("Sheet1", "A1:A6", &rules)
        .unwrap();
    workbook
        .add_data_validation(
            "Sheet1",
            &crate::validation::DataValidationConfig::dropdown("C1:C6", &["Yes", "No & maybe"]),
        )
        .unwrap();
    workbook
        .add_data_validation(
            "Sheet1",
            &crate::validation::DataValidationConfig::whole_number("F1", 1, 9),
        )
        .unwrap();
    workbook.set_panes("Sheet1", "B2").unwrap();
    workbook.set_col_width("Sheet1", "B", 20.5).unwrap();
    workbook.set_col_visible("Sheet1", "C", false).unwrap();
    workbook.set_col_outline_level("Sheet1", "D", 1).unwrap();
    workbook
        .set_page_setup(
            "Sheet1",
            Some(crate::page_layout::Orientation::Landscape),
            Some(crate::page_layout::PaperSize::A4),
            Some(90),
            None,
            None,
        )
        .unwrap();
    workbook
        .set_page_margins(
            "Sheet1",
            &crate::page_layout::PageMarginsConfig {
                left: 0.5,
                right: 0.5,
                top: 0.75,
                bottom: 0.75,
                header: 0.3,
                footer: 0.3,
            },
        )
        .unwrap();
    workbook
        .set_header_footer("Sheet1", Some("&CHeader & <title>"), Some("&RPage &P"))
        .unwrap();
    workbook
        .set_print_options("Sheet1", Some(true), Some(false), None, Some(true))
        .unwrap();
    workbook.insert_page_break("Sheet1", 4).unwrap();
    workbook.set_auto_filter("Sheet1", "A1:B6").unwrap();
    workbook
        .protect_sheet(
            "Sheet1",
            &crate::sheet::SheetProtectionConfig {
                password: Some("secret".to_string()),
                ..Default::default()
            },
        )
        .unwrap();
    workbook
}

fn extras_workbook() -> Workbook {
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", CellValue::String("Status".to_string()))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "B1", CellValue::String("Value".to_string()))
        .unwrap();
    for row in 2..=6u32 {
        workbook
            .set_cell_value(
                "Sheet1",
                &format!("A{row}"),
                CellValue::String(format!("s{}", row % 2)),
            )
            .unwrap();
        workbook
            .set_cell_value(
                "Sheet1",
                &format!("B{row}"),
                CellValue::Number(f64::from(row)),
            )
            .unwrap();
    }
    workbook
        .add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "C2".to_string(),
                author: "Author".to_string(),
                text: "A note with <markup> & \"quotes\"".to_string(),
            },
        )
        .unwrap();
    workbook
        .add_table(
            "Sheet1",
            &crate::table::TableConfig {
                name: "Data".to_string(),
                display_name: "Data".to_string(),
                range: "A1:B6".to_string(),
                columns: vec![
                    crate::table::TableColumn {
                        name: "Status".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    crate::table::TableColumn {
                        name: "Value".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..Default::default()
            },
        )
        .unwrap();
    workbook
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!B2:B6", "D2"),
        )
        .unwrap();
    workbook
        .add_slicer(
            "Sheet1",
            &crate::slicer::SlicerConfig {
                name: "StatusFilter".to_string(),
                cell: "F1".to_string(),
                table_name: "Data".to_string(),
                column_name: "Status".to_string(),
                caption: Some("Status & state".to_string()),
                style: None,
                width: None,
                height: None,
                show_caption: None,
                column_count: None,
            },
        )
        .unwrap();
    workbook
        .add_form_control(
            "Sheet1",
            crate::control::FormControlConfig {
                control_type: crate::control::FormControlType::CheckBox,
                cell: "H2".to_string(),
                width: None,
                height: None,
                text: Some("Check <me>".to_string()),
                macro_name: None,
                cell_link: Some("I2".to_string()),
                checked: Some(true),
                min_value: None,
                max_value: None,
                increment: None,
                page_increment: None,
                current_value: None,
                three_d: None,
            },
        )
        .unwrap();
    workbook
}

fn api_workbooks() -> Vec<(&'static str, Workbook)> {
    vec![
        ("values", values_workbook()),
        ("inline strings and formulas", inline_and_formula_workbook()),
        (
            "formulas, styles and rows",
            api_formula_and_style_workbook(),
        ),
        ("worksheet features", feature_workbook()),
        ("extras path", extras_workbook()),
    ]
}

/// Deflating the same input in the same sequence of write calls gives the
/// same archive bytes, for fixed raw chunk sequences and for the pieces the
/// worksheet writer emits, so saving stays deterministic. Independence from
/// the chunk sequence is not asserted: the deflate backend comes from the
/// application's dependency graph, and some backends (zlib-rs among them)
/// compress the same input differently when it arrives in different pieces.
/// Every sequence still decompresses to the same bytes.
#[test]
fn chunked_deflate_output_is_deterministic() {
    let mut rng = XorShift::new(0x5EED_DEF1_A7E5_0001);
    let mut xml = String::with_capacity(8 * 1024 * 1024 + 4096);
    xml.push_str("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>");
    let mut row = 1u32;
    while xml.len() < 8 * 1024 * 1024 {
        xml.push_str(&format!("<row r=\"{row}\">"));
        for letter in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J'] {
            match rng.below(3) {
                0 => xml.push_str(&format!(
                    "<c r=\"{letter}{row}\"><v>{}</v></c>",
                    rng.below(1_000_000)
                )),
                1 => xml.push_str(&format!(
                    "<c r=\"{letter}{row}\" t=\"s\"><v>{}</v></c>",
                    rng.below(5000)
                )),
                _ => xml.push_str(&format!(
                    "<c r=\"{letter}{row}\" t=\"inlineStr\"><is><t>text {} &amp; more</t></is></c>",
                    rng.below(100)
                )),
            }
        }
        xml.push_str("</row>");
        row += 1;
    }
    xml.push_str("</sheetData></worksheet>");
    let bytes = xml.as_bytes();
    let worksheet: WorksheetXml = quick_xml::de::from_str(&xml).unwrap();

    let archive = |options: SimpleFileOptions, pieces: &[usize]| {
        let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        zip.start_file("xl/worksheets/sheet1.xml", options).unwrap();
        let mut offset = 0;
        for &piece in pieces {
            let end = (offset + piece).min(bytes.len());
            zip.write_all(&bytes[offset..end]).unwrap();
            offset = end;
        }
        assert_eq!(offset, bytes.len());
        zip.finish().unwrap().into_inner()
    };
    let whole = [bytes.len()];
    let fixed = vec![64 * 1024; bytes.len().div_ceil(64 * 1024)];
    let mut random = Vec::new();
    let mut covered = 0;
    while covered < bytes.len() {
        let piece = 1 + rng.index(70_000);
        random.push(piece);
        covered += piece;
    }
    let file_save = SimpleFileOptions::default()
        .compression_method(CompressionMethod::Deflated)
        .compression_level(Some(1));
    let buffer_save = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for options in [file_save, buffer_save] {
        for (label, pieces) in [
            ("one piece", &whole[..]),
            ("64 KiB pieces", &fixed[..]),
            ("random pieces", &random[..]),
        ] {
            let first = archive(options, pieces);
            assert!(
                first == archive(options, pieces),
                "{label}: the same pieces gave different archive bytes"
            );
            let parts = package_parts(&first);
            assert_eq!(parts.len(), 1, "{label}: one part expected");
            assert!(
                parts[0].1 == bytes,
                "{label}: the part does not decompress to its input"
            );
        }
        let writer = part_archive(&worksheet, true, options).unwrap();
        assert!(
            writer == part_archive(&worksheet, true, options).unwrap(),
            "the worksheet writer gave different archive bytes"
        );
        let oracle = part_archive(&worksheet, false, options).unwrap();
        assert_same_archive("large worksheet", &writer, &oracle);
    }
}

#[test]
fn worksheet_writer_matches_serde_for_api_workbooks() {
    for (label, workbook) in api_workbooks() {
        assert!(
            assert_same_save(label, &workbook).is_some(),
            "{label}: save failed"
        );
    }
    // A file save uses a different deflate level.
    let workbook = feature_workbook();
    let directory = tempfile::TempDir::new().unwrap();
    let writer_path = directory.path().join("writer.xlsx");
    let again_path = directory.path().join("again.xlsx");
    let oracle_path = directory.path().join("oracle.xlsx");
    workbook.save(&writer_path).unwrap();
    workbook.save(&again_path).unwrap();
    with_oracle(|| workbook.save(&oracle_path)).unwrap();
    let writer = std::fs::read(&writer_path).unwrap();
    assert_same_archive("file save", &writer, &std::fs::read(&oracle_path).unwrap());
    assert!(
        writer == std::fs::read(&again_path).unwrap(),
        "file save: two saves differ"
    );
    assert_opens("file save", &writer, &workbook);
}

#[test]
fn saved_worksheets_are_well_formed() {
    for (label, workbook) in api_workbooks() {
        let archive = workbook.save_to_buffer().unwrap();
        assert_worksheets_well_formed(label, &archive);
    }
}

#[test]
fn saved_bytes_are_deterministic() {
    let directory = tempfile::TempDir::new().unwrap();
    let first_path = directory.path().join("first.xlsx");
    let second_path = directory.path().join("second.xlsx");
    for (label, workbook) in api_workbooks() {
        let first = workbook.save_to_buffer().unwrap();
        let second = workbook.save_to_buffer().unwrap();
        assert!(first == second, "{label}: two saves differ");
        workbook.save(&first_path).unwrap();
        workbook.save(&second_path).unwrap();
        assert!(
            std::fs::read(&first_path).unwrap() == std::fs::read(&second_path).unwrap(),
            "{label}: two file saves differ"
        );
    }
}

/// Expands a corpus seed the way the fuzz harness does for worksheet input:
/// hexadecimal seeds, the cell-reference recipes, or the raw bytes.
fn materialize_worksheet_seed(seed: &[u8]) -> Option<String> {
    let text = std::str::from_utf8(seed).ok()?;
    let trimmed = text.trim();
    if let Some(hex) = trimmed.strip_prefix("hex:") {
        let digits: Vec<u8> = hex
            .bytes()
            .filter(|byte| !byte.is_ascii_whitespace())
            .collect();
        let bytes: Option<Vec<u8>> = digits
            .chunks(2)
            .map(|pair| {
                let pair = std::str::from_utf8(pair).ok()?;
                u8::from_str_radix(pair, 16).ok()
            })
            .collect();
        return String::from_utf8(bytes?).ok();
    }
    let cell_ref = if let Some(value) = trimmed.strip_prefix("recipe:xml:cell-ref:") {
        value.to_string()
    } else if let Some(value) = trimmed.strip_prefix("recipe:xml:cell-ref-digits:") {
        format!("A{}", "9".repeat(value.parse::<usize>().ok()?.min(65_536)))
    } else if trimmed.starts_with("recipe:") {
        return None;
    } else {
        return Some(text.to_string());
    };
    let row = sheetkit_xml::cell_ref::parse_a1_reference(&cell_ref)
        .map(|reference| reference.row())
        .unwrap_or(1);
    Some(format!(
        "<worksheet xmlns=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\"><sheetData><row r=\"{row}\"><c r=\"{cell_ref}\"><v>1</v></c></row></sheetData></worksheet>"
    ))
}

#[test]
fn worksheet_writer_matches_serde_for_fixtures() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    let mut compared = 0usize;

    let fixtures = root.join("benchmarks/node/fixtures");
    if let Ok(entries) = std::fs::read_dir(&fixtures) {
        let mut paths: Vec<_> = entries
            .map(|entry| entry.unwrap().path())
            .filter(|path| {
                path.extension()
                    .is_some_and(|extension| extension == "xlsx")
            })
            .collect();
        paths.sort();
        for path in paths {
            let mut workbook = Workbook::open(&path).unwrap();
            dirty_every_sheet(&mut workbook);
            let label = path.display().to_string();
            assert!(
                assert_same_save(&label, &workbook).is_some(),
                "{label}: save failed"
            );
            compared += 1;
        }
    }

    let encryption =
        root.join("crates/sheetkit-core/tests/fixtures/encryption/msoffcrypto-tool-v6.0.0");
    let plain = std::fs::read(encryption.join("agile-plain.xlsx")).unwrap();
    let packages = std::iter::once((
        "agile-plain.xlsx",
        Workbook::open_from_buffer(&plain).unwrap(),
    ));
    #[cfg(feature = "encryption")]
    let packages = {
        let encrypted = std::fs::read(encryption.join("agile-password.xlsx")).unwrap();
        packages.chain(std::iter::once((
            "agile-password.xlsx",
            Workbook::open_from_buffer_with_password(&encrypted, "Password1234_").unwrap(),
        )))
    };
    for (label, mut workbook) in packages {
        dirty_every_sheet(&mut workbook);
        assert!(
            assert_same_save(label, &workbook).is_some(),
            "{label}: save failed"
        );
        compared += 1;
    }

    let mut seeds = 0usize;
    for directory in ["worksheet_xml", "worksheet_write"] {
        let Ok(entries) = std::fs::read_dir(root.join("security/fuzz-corpus").join(directory))
        else {
            continue;
        };
        let mut paths: Vec<_> = entries.map(|entry| entry.unwrap().path()).collect();
        paths.sort();
        for path in paths {
            let Some(xml) = materialize_worksheet_seed(&std::fs::read(&path).unwrap()) else {
                continue;
            };
            let Ok(worksheet) = quick_xml::de::from_str::<WorksheetXml>(&xml) else {
                continue;
            };
            let mut workbook = Workbook::new();
            *workbook.worksheet_mut("Sheet1").unwrap() = worksheet;
            let label = path.display().to_string();
            assert_same_save(&label, &workbook);
            seeds += 1;
        }
    }
    println!("compared {compared} workbooks and {seeds} corpus seeds");
    assert!(seeds >= 2, "the worksheet corpus seeds must be compared");
}

/// Collects the sink calls: serialized pieces through the save filter.
struct FilteredSink {
    output: String,
    /// Whether serialized pieces go through the save filter.
    filtered: bool,
    sanitizer: XmlOutputSanitizer,
    largest_direct: usize,
    direct_calls: usize,
}

impl FilteredSink {
    fn new() -> Self {
        Self {
            output: String::new(),
            filtered: true,
            sanitizer: XmlOutputSanitizer::new(),
            largest_direct: 0,
            direct_calls: 0,
        }
    }
}

impl WorksheetSink for FilteredSink {
    fn serialized(&mut self, xml: &str) -> fmt::Result {
        if self.filtered {
            let filtered = self.sanitizer.sanitize(xml);
            self.output.push_str(&filtered);
        } else {
            self.output.push_str(xml);
        }
        Ok(())
    }

    fn direct(&mut self, xml: &str) -> fmt::Result {
        self.largest_direct = self.largest_direct.max(xml.len());
        self.direct_calls += 1;
        self.output.push_str(xml);
        Ok(())
    }
}

/// The writer under `Drop` through the filter, against the filter over
/// quick-xml's output.
fn assert_drop_equals_filter(worksheet: &WorksheetXml, context: &dyn fmt::Display) {
    let mut sink = FilteredSink::new();
    write_worksheet(worksheet, CharPolicy::Drop, &mut sink).unwrap();
    let serde = quick_xml::se::to_string(worksheet).unwrap();
    let expected = sanitize_xml_document(&serde);
    assert!(
        sink.output == expected,
        "{context}: {}",
        first_difference(sink.output.as_bytes(), expected.as_bytes())
    );
}

fn assert_keep_equals_serde(worksheet: &WorksheetXml, context: &dyn fmt::Display) {
    let keep = worksheet_to_string(worksheet).unwrap();
    let serde = quick_xml::se::to_string(worksheet).unwrap();
    assert!(
        keep == serde,
        "{context}: {}",
        first_difference(keep.as_bytes(), serde.as_bytes())
    );
}

const VALUE_ALPHABET: [char; 25] = [
    '&', '<', '>', '"', '\'', '\t', '\n', '\r', '\u{0}', '\u{1}', '\u{B}', '\u{1F}', '\u{7F}',
    '\u{FFFE}', '\u{FFFF}', '\u{FEFF}', '\u{E9}', 'a', ' ', '_', 'x', '0', ']', '-', '?',
];

/// The value positions of the exhaustive and random tests.
#[derive(Debug, Clone, Copy)]
enum Position {
    Value,
    FormulaText,
    FormulaType,
    FormulaRef,
    InlineText,
    Namespace,
}

const POSITIONS: [Position; 6] = [
    Position::Value,
    Position::FormulaText,
    Position::FormulaType,
    Position::FormulaRef,
    Position::InlineText,
    Position::Namespace,
];

fn plain_row(r: u32, cells: Vec<Cell>) -> Row {
    Row {
        r,
        cells,
        ..Default::default()
    }
}

fn plain_cell(column: u32, row: u32) -> Cell {
    Cell {
        r: CompactCellRef::from_coordinates(column, row).unwrap(),
        col: column,
        ..Default::default()
    }
}

/// A worksheet holding `value` at every position in `positions`.
fn worksheet_with_value(value: &str, positions: &[Position]) -> WorksheetXml {
    let mut worksheet = WorksheetXml::default();
    let mut cell = plain_cell(1, 1);
    for position in positions {
        match position {
            Position::Value => cell.v = Some(value.to_string()),
            Position::FormulaText | Position::FormulaType | Position::FormulaRef => {
                let formula = cell.f.get_or_insert_with(|| {
                    Box::new(CellFormula {
                        ..Default::default()
                    })
                });
                match position {
                    Position::FormulaText => formula.value = Some(value.to_string()),
                    Position::FormulaType => formula.t = Some(value.to_string()),
                    _ => formula.reference = Some(value.to_string()),
                }
            }
            Position::InlineText => {
                cell.t = CellTypeTag::InlineString;
                cell.is = Some(Box::new(InlineString {
                    t: Some(value.to_string()),
                    ..Default::default()
                }));
            }
            Position::Namespace => worksheet.xmlns = value.to_string(),
        }
    }
    worksheet.sheet_data = SheetData {
        rows: vec![plain_row(1, vec![cell])],
    };
    worksheet
}

/// Every string of length at most three over `VALUE_ALPHABET`.
fn exhaustive_values() -> Vec<String> {
    let mut values = vec![String::new()];
    let mut previous = vec![String::new()];
    for _ in 0..3 {
        let mut next = Vec::with_capacity(previous.len() * VALUE_ALPHABET.len());
        for prefix in &previous {
            for ch in VALUE_ALPHABET {
                let mut value = prefix.clone();
                value.push(ch);
                next.push(value);
            }
        }
        values.extend(next.iter().cloned());
        previous = next;
    }
    values
}

fn random_value(rng: &mut XorShift, max_len: usize) -> String {
    let len = rng.index(max_len + 1);
    (0..len)
        .map(|_| VALUE_ALPHABET[rng.index(VALUE_ALPHABET.len())])
        .collect()
}

const RANDOM_VALUE_SEED: u64 = 0x0DD5_EED5_0000_0003;

#[test]
fn drop_policy_equals_save_filter_exhaustively() {
    let values = exhaustive_values();
    for value in &values {
        for position in POSITIONS {
            let worksheet = worksheet_with_value(value, &[position]);
            assert_drop_equals_filter(&worksheet, &format_args!("{value:?} at {position:?}"));
        }
    }
    println!(
        "compared {} values at {} positions",
        values.len(),
        POSITIONS.len()
    );
}

#[test]
fn drop_policy_equals_save_filter_on_random_values() {
    let mut rng = XorShift::new(RANDOM_VALUE_SEED);
    for case in 0..200_000u32 {
        let value = random_value(&mut rng, 64);
        let worksheet = worksheet_with_value(&value, &POSITIONS);
        assert_drop_equals_filter(
            &worksheet,
            &format_args!("seed {RANDOM_VALUE_SEED:#x} case {case}: {value:?}"),
        );
    }
}

#[test]
fn keep_policy_equals_serde_to_string() {
    for value in exhaustive_values() {
        for position in POSITIONS {
            let worksheet = worksheet_with_value(&value, &[position]);
            assert_keep_equals_serde(&worksheet, &format_args!("{value:?} at {position:?}"));
        }
    }
    let mut rng = XorShift::new(RANDOM_VALUE_SEED);
    for case in 0..200_000u32 {
        let value = random_value(&mut rng, 64);
        let worksheet = worksheet_with_value(&value, &POSITIONS);
        assert_keep_equals_serde(
            &worksheet,
            &format_args!("seed {RANDOM_VALUE_SEED:#x} case {case}: {value:?}"),
        );
    }
    for (label, mut workbook) in api_workbooks() {
        dirty_every_sheet(&mut workbook);
        for name in workbook
            .sheet_names()
            .into_iter()
            .map(str::to_string)
            .collect::<Vec<_>>()
        {
            let worksheet = workbook.worksheet_ref(&name).unwrap();
            assert_keep_equals_serde(worksheet, &format_args!("{label} {name}"));
            let reference = LegacyDrawingRef {
                r_id: "rId9".to_string(),
            };
            let overlay = WorksheetOverlay {
                legacy_drawing: Some(Some(&reference)),
                ..Default::default()
            };
            let options =
                SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
            let write = || overlaid_archive(worksheet, &overlay, options).unwrap();
            assert_same_archive(
                &format!("{label} {name}: overlay"),
                &write(),
                &with_oracle(write),
            );
        }
    }
}

/// Head and tail elements the generated worksheets draw from.
fn field_pool() -> WorksheetXml {
    let xml = format!(
        "<worksheet xmlns=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\">\
         <sheetPr codeName=\"Sheet&amp;1\" syncRef=\"A1\" published=\"0\"><tabColor rgb=\"FFFF0000\" tint=\"0.5\"/><outlinePr summaryBelow=\"false\" applyStyles=\"1\"/><pageSetUpPr fitToPage=\"1\"/></sheetPr>\
         <dimension ref=\"A1:C3\"/>\
         <sheetViews><sheetView tabSelected=\"true\" workbookViewId=\"0\" rightToLeft=\"1\" zoomScaleNormal=\"90\"><pane xSplit=\"1.5\" ySplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\" activeCell=\"B2\" sqref=\"B2\"/></sheetView></sheetViews>\
         <sheetFormatPr defaultRowHeight=\"15\" outlineLevelRow=\"1\" zeroHeight=\"1\" baseColWidth=\"8\"/>\
         <cols><col min=\"1\" max=\"2\" width=\"12.5\" customWidth=\"true\" bestFit=\"1\" collapsed=\"1\"/></cols>\
         <sheetData/>\
         <sheetProtection sheet=\"true\" algorithmName=\"SHA-512\" hashValue=\"h\" saltValue=\"s\" spinCount=\"9\"/>\
         <autoFilter ref=\"A1:C3\"/>\
         <mergeCells count=\"1\"><mergeCell ref=\"A1:B1\"/></mergeCells>\
         <conditionalFormatting sqref=\"A1:A3\"><cfRule type=\"expression\" priority=\"1\"><formula>A1&gt;&quot;x&quot;</formula></cfRule></conditionalFormatting>\
         <conditionalFormatting sqref=\"B1\" pivot=\"1\"><cfRule type=\"cellIs\" priority=\"2\" operator=\"equal\" stdDev=\"-1\"><formula>1</formula></cfRule></conditionalFormatting>\
         <dataValidations count=\"1\"><dataValidation type=\"list\" sqref=\"C1\"><formula1>\"a,b\"</formula1></dataValidation></dataValidations>\
         <hyperlinks><hyperlink ref=\"A1\" r:id=\"rId1\" tooltip=\"t&#9;ab\"/></hyperlinks>\
         <printOptions gridLines=\"true\"/>\
         <pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>\
         <pageSetup orientation=\"landscape\" pageOrder=\"overThenDown\" copies=\"2\"/>\
         <headerFooter differentFirst=\"1\"><oddHeader>&amp;C&lt;x&gt;</oddHeader><firstFooter> f </firstFooter></headerFooter>\
         <rowBreaks count=\"1\"><brk id=\"5\" man=\"true\"/></rowBreaks>\
         <colBreaks count=\"1\"><brk id=\"3\"/></colBreaks>\
         <drawing r:id=\"rId2\"/>\
         <legacyDrawing r:id=\"rId3\"/>\
         <controls><control shapeId=\"1025\" r:id=\"rId5\" name=\"Button 1\"/></controls>\
         <tableParts count=\"1\"><tablePart r:id=\"rId4\"/></tableParts>\
         </worksheet>"
    );
    quick_xml::de::from_str(&xml).unwrap()
}

const GENERATED_ALPHABET: [&str; 32] = [
    "&",
    "<",
    ">",
    "\"",
    "'",
    "\t",
    "\n",
    "\r",
    "\u{0}",
    "\u{1}",
    "\u{B}",
    "\u{1F}",
    "\u{7F}",
    "\u{FFFE}",
    "\u{FFFF}",
    "\u{FEFF}",
    "\u{E9}",
    "a",
    " ",
    "_",
    "x",
    "0",
    "]",
    "-",
    "?",
    "A",
    "5",
    "#",
    ":",
    "\u{1F600}",
    "_x0041_",
    "_x005F_",
];

fn generated_text(rng: &mut XorShift) -> String {
    let len = rng.index(10);
    (0..len)
        .map(|_| GENERATED_ALPHABET[rng.index(GENERATED_ALPHABET.len())])
        .collect()
}

fn maybe<T>(rng: &mut XorShift, percent: u64, value: impl FnOnce(&mut XorShift) -> T) -> Option<T> {
    if rng.chance(percent) {
        Some(value(rng))
    } else {
        None
    }
}

/// An optional flag that is absent most of the time.
fn generated_bool(rng: &mut XorShift) -> Option<bool> {
    maybe(rng, 10, |rng| rng.chance(50))
}

const CELL_TYPES: [CellTypeTag; 8] = [
    CellTypeTag::None,
    CellTypeTag::SharedString,
    CellTypeTag::Number,
    CellTypeTag::Boolean,
    CellTypeTag::Error,
    CellTypeTag::InlineString,
    CellTypeTag::FormulaString,
    CellTypeTag::Date,
];

fn generated_inline(rng: &mut XorShift) -> InlineString {
    let rich = rng.chance(15);
    InlineString {
        t: maybe(rng, 80, generated_text),
        r: if rich {
            (0..1 + rng.index(3))
                .map(|_| R {
                    t: T {
                        xml_space: maybe(rng, 50, |_| "preserve".to_string()),
                        value: generated_text(rng),
                    },
                    ..Default::default()
                })
                .collect()
        } else {
            vec![]
        },
        r_ph: if rng.chance(5) {
            vec![PhoneticRun {
                sb: maybe(rng, 50, |rng| u32::try_from(rng.below(10)).unwrap_or(0)),
                eb: maybe(rng, 50, |rng| u32::try_from(rng.below(10)).unwrap_or(0)),
                value: generated_text(rng),
            }]
        } else {
            vec![]
        },
        phonetic_pr: maybe(rng, 5, generated_phonetic_properties),
    }
}

fn generated_cell(rng: &mut XorShift, column: u32, row: u32) -> Cell {
    let mut cell = plain_cell(column, row);
    cell.s = maybe(rng, 30, |rng| u32::try_from(rng.below(70_000)).unwrap_or(0));
    cell.t = CELL_TYPES[rng.index(CELL_TYPES.len())];
    cell.f = maybe(rng, 30, |rng| {
        Box::new(CellFormula {
            t: maybe(rng, 50, |rng| match rng.below(3) {
                0 => "shared".to_string(),
                1 => "array".to_string(),
                _ => generated_text(rng),
            }),
            reference: maybe(rng, 30, generated_text),
            si: maybe(rng, 30, |rng| u32::try_from(rng.next() >> 32).unwrap_or(0)),
            value: maybe(rng, 70, generated_text),
            aca: generated_bool(rng),
            dt2d: generated_bool(rng),
            dtr: generated_bool(rng),
            del1: generated_bool(rng),
            del2: generated_bool(rng),
            r1: maybe(rng, 10, generated_text).map(Box::new),
            r2: maybe(rng, 10, generated_text).map(Box::new),
            ca: generated_bool(rng),
            bx: generated_bool(rng),
        })
    });
    cell.update_meta(|meta| {
        meta.cm = maybe(rng, 10, |rng| u32::try_from(rng.below(3)).unwrap_or(0)).unwrap_or(0);
        meta.vm = maybe(rng, 10, |rng| u32::try_from(rng.next() >> 32).unwrap_or(0)).unwrap_or(0);
        meta.ph = rng.chance(10);
        meta.ext_lst = maybe(rng, 5, generated_extension_list);
    });
    cell.v = maybe(rng, 60, generated_text);
    cell.is = maybe(rng, 25, |rng| Box::new(generated_inline(rng)));
    cell
}

fn generated_worksheet(rng: &mut XorShift, pool: &WorksheetXml) -> WorksheetXml {
    let mut worksheet = WorksheetXml::default();
    if rng.chance(10) {
        worksheet.xmlns = generated_text(rng);
    }
    if rng.chance(10) {
        worksheet.xmlns_r = generated_text(rng);
    }
    let pick = |rng: &mut XorShift| rng.chance(30);
    if pick(rng) {
        worksheet.sheet_pr = pool.sheet_pr.clone();
    }
    if pick(rng) {
        worksheet.dimension = pool.dimension.clone();
    }
    if pick(rng) {
        worksheet.sheet_views = pool.sheet_views.clone();
    }
    if pick(rng) {
        worksheet.sheet_format_pr = pool.sheet_format_pr.clone();
    }
    if pick(rng) {
        worksheet.cols = pool.cols.clone();
    }
    if pick(rng) {
        worksheet.sheet_protection = pool.sheet_protection.clone();
    }
    if pick(rng) {
        worksheet.auto_filter = pool.auto_filter.clone();
    }
    if pick(rng) {
        worksheet.merge_cells = pool.merge_cells.clone();
    }
    if pick(rng) {
        worksheet.conditional_formatting = pool.conditional_formatting.clone();
    }
    if pick(rng) {
        worksheet.data_validations = pool.data_validations.clone();
    }
    if pick(rng) {
        worksheet.hyperlinks = pool.hyperlinks.clone();
    }
    if pick(rng) {
        worksheet.print_options = pool.print_options.clone();
    }
    if pick(rng) {
        worksheet.page_margins = pool.page_margins.clone();
    }
    if pick(rng) {
        worksheet.page_setup = pool.page_setup.clone();
    }
    if pick(rng) {
        worksheet.header_footer = pool.header_footer.clone();
    }
    if pick(rng) {
        worksheet.row_breaks = pool.row_breaks.clone();
    }
    if pick(rng) {
        worksheet.col_breaks = pool.col_breaks.clone();
    }
    if pick(rng) {
        worksheet.drawing = pool.drawing.clone();
    }
    if pick(rng) {
        worksheet.legacy_drawing = pool.legacy_drawing.clone();
    }
    if pick(rng) {
        worksheet.controls = pool.controls.clone();
    }
    if pick(rng) {
        worksheet.table_parts = pool.table_parts.clone();
    }
    let mut rows = Vec::new();
    let mut r = 0u32;
    for _ in 0..rng.index(7) {
        r += 1 + u32::try_from(rng.below(3)).unwrap_or(0);
        let mut row = plain_row(r, vec![]);
        row.s = maybe(rng, 20, |rng| u32::try_from(rng.below(100)).unwrap_or(0));
        row.custom_format = maybe(rng, 20, |rng| rng.chance(50));
        row.ht = maybe(rng, 20, |rng| match rng.below(4) {
            0 => 15.0,
            1 => 15.75,
            2 => f64::from(u32::try_from(rng.below(4090)).unwrap_or(0)) / 10.0,
            _ => 1e-7,
        });
        row.hidden = maybe(rng, 20, |rng| rng.chance(50));
        row.custom_height = maybe(rng, 20, |rng| rng.chance(50));
        row.outline_level = maybe(rng, 20, |rng| u8::try_from(rng.below(8)).unwrap_or(0));
        row.collapsed = generated_bool(rng);
        row.thick_top = generated_bool(rng);
        row.thick_bot = generated_bool(rng);
        row.ph = generated_bool(rng);
        let mut column = 0u32;
        for _ in 0..rng.index(6) {
            column += 1 + u32::try_from(rng.below(3)).unwrap_or(0);
            row.cells.push(generated_cell(rng, column, r));
        }
        rows.push(row);
    }
    worksheet.sheet_data = SheetData { rows };
    worksheet
}

/// Writes a worksheet with `overlay` through quick-xml's serializer: the typed
/// replacements in the model, the others inserted into its text. Without
/// replacements this is [`write_xml_part`].
pub(super) fn write_serde_worksheet<W: std::io::Write + std::io::Seek>(
    zip: &mut zip::ZipWriter<W>,
    name: &str,
    worksheet: &WorksheetXml,
    overlay: &WorksheetOverlay<'_>,
    options: SimpleFileOptions,
    limit: u64,
) -> Result<(), Error> {
    let mut worksheet = worksheet.clone();
    if let Some(legacy_drawing) = overlay.legacy_drawing {
        worksheet.legacy_drawing = legacy_drawing.cloned();
    }
    if let Some(table_parts) = overlay.table_parts {
        worksheet.table_parts = table_parts.cloned();
    }
    if overlay.controls.is_some() {
        worksheet.controls = None;
    }
    let mut inserted = overlay.controls.flatten().unwrap_or_default().to_string();
    let extensions = overlay.ext_lst.unwrap_or(&worksheet.ext_lst);
    if inserted.is_empty() && extensions.is_empty() {
        return write_xml_part(zip, name, &worksheet, options, limit);
    }
    if let Some(table_parts) = worksheet.table_parts.take() {
        inserted.push_str(&quick_xml::se::to_string_with_root("tableParts", &table_parts).unwrap());
    }
    if !extensions.is_empty() {
        let list: String = extensions.iter().map(XmlFragment::to_xml_string).collect();
        inserted.push_str(&format!("<extLst>{list}</extLst>"));
    }
    let xml = super::serialize_xml(&worksheet)?;
    let body = xml.strip_suffix("</worksheet>").unwrap();
    let xml = format!("{body}{inserted}</worksheet>");
    super::write_generated_xml_part(zip, name, &xml, options, limit)
}

fn overlaid_archive(
    worksheet: &WorksheetXml,
    overlay: &WorksheetOverlay<'_>,
    options: SimpleFileOptions,
) -> Result<Vec<u8>, Error> {
    let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    let limit = SaveLimits::default().xml_part_bytes;
    let name = "xl/worksheets/sheet1.xml";
    write_worksheet_part(&mut zip, name, worksheet, overlay, options, limit)?;
    Ok(zip.finish().unwrap().into_inner())
}

fn part_archive(
    worksheet: &WorksheetXml,
    direct: bool,
    options: SimpleFileOptions,
) -> Result<Vec<u8>, Error> {
    let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    let limit = SaveLimits::default().xml_part_bytes;
    if direct {
        write_worksheet_part(
            &mut zip,
            "xl/worksheets/sheet1.xml",
            worksheet,
            &WorksheetOverlay::default(),
            options,
            limit,
        )?;
    } else {
        write_xml_part(
            &mut zip,
            "xl/worksheets/sheet1.xml",
            worksheet,
            options,
            limit,
        )?;
    }
    Ok(zip.finish().unwrap().into_inner())
}

/// Number of generated documents: `SHEETKIT_DIFF_CASES`, else 1,000. The weekly
/// Fuzz workflow runs more.
fn generated_cases() -> u64 {
    std::env::var("SHEETKIT_DIFF_CASES")
        .ok()
        .and_then(|value| value.parse().ok())
        .unwrap_or(1_000)
}

#[test]
fn worksheet_writer_matches_serde_on_generated_worksheets() {
    let seed = 0x6E4E_5EED_0000_0004_u64;
    let cases = generated_cases();
    let pool = field_pool();
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let mut rng = XorShift::new(seed);
    for case in 0..cases {
        let worksheet = generated_worksheet(&mut rng, &pool);
        let context = format_args!("seed {seed:#x} case {case}");
        assert_keep_equals_serde(&worksheet, &context);
        let writer = part_archive(&worksheet, true, options).unwrap();
        let oracle = part_archive(&worksheet, false, options).unwrap();
        let label = context.to_string();
        assert_same_archive(&label, &writer, &oracle);
        assert!(
            writer == part_archive(&worksheet, true, options).unwrap(),
            "{label}: two writes differ"
        );
    }
    println!("compared {cases} generated worksheets (seed {seed:#x})");
}

/// Slots of children that are never typed, and two typed ones that foreign
/// children can follow.
const EXTRA_SLOTS: [WorksheetSlot; 9] = [
    WorksheetSlot::SheetPr,
    WorksheetSlot::SheetData,
    WorksheetSlot::SheetCalcPr,
    WorksheetSlot::ProtectedRanges,
    WorksheetSlot::SortState,
    WorksheetSlot::PhoneticPr,
    WorksheetSlot::IgnoredErrors,
    WorksheetSlot::Picture,
    WorksheetSlot::WebPublishItems,
];

/// An `extLst` element, which serde and the writer both write under that name.
fn generated_extension_list(rng: &mut XorShift) -> XmlFragment {
    let mut list = XmlFragment {
        name: "extLst".to_string(),
        ..generated_fragment(rng, 2)
    };
    // Only the serde serializer writes an element with empty text as empty.
    list.for_each_mut(&mut |element| {
        element
            .children
            .retain(|child| !matches!(child, XmlFragmentChild::Text(text) if text.is_empty()));
    });
    list
}

fn generated_fragment(rng: &mut XorShift, depth: u32) -> XmlFragment {
    let mut children = Vec::new();
    for _ in 0..rng.index(3) {
        children.push(if depth > 0 && rng.chance(50) {
            XmlFragmentChild::Element(generated_fragment(rng, depth - 1))
        } else {
            XmlFragmentChild::Text(generated_text(rng))
        });
    }
    XmlFragment {
        name: "x:extra".to_string(),
        attributes: vec![("a".to_string(), generated_text(rng))],
        children,
    }
}

/// The root start tag of quick-xml's output and each child with its slot.
fn root_children(xml: &str) -> (&str, Vec<(WorksheetSlot, &str)>) {
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut root_end = 0;
    let mut start = 0;
    let mut slot = None;
    let mut depth = 0u32;
    let mut children = Vec::new();
    loop {
        let before = usize::try_from(reader.buffer_position()).unwrap();
        let event = reader.read_event().unwrap();
        let after = usize::try_from(reader.buffer_position()).unwrap();
        let (opens, closes) = match &event {
            quick_xml::events::Event::Start(_) => (true, false),
            quick_xml::events::Event::Empty(_) => (true, true),
            quick_xml::events::Event::End(_) => (false, true),
            quick_xml::events::Event::Eof => break,
            _ => (false, false),
        };
        if opens {
            depth += 1;
            if depth == 1 {
                root_end = after;
            } else if depth == 2 {
                start = before;
                if let quick_xml::events::Event::Start(tag) | quick_xml::events::Event::Empty(tag) =
                    &event
                {
                    slot = WorksheetSlot::of_local_name(tag.name().as_ref());
                }
            }
        }
        if closes {
            if depth == 2 {
                children.push((slot.unwrap(), &xml[start..after]));
            }
            depth -= 1;
        }
    }
    (&xml[..root_end], children)
}

/// The captured content goes behind the typed elements of its slot; the
/// reference inserts it into quick-xml's output for the typed worksheet.
#[test]
fn worksheet_writer_inserts_captured_content_by_slot() {
    let seed = 0x6E4E_5EED_0000_0005_u64;
    let cases = generated_cases();
    let pool = field_pool();
    let mut rng = XorShift::new(seed);
    for case in 0..cases {
        let mut worksheet = generated_worksheet(&mut rng, &pool);
        for _ in 0..rng.index(5) {
            worksheet.opaque.push(OpaqueChild {
                slot: EXTRA_SLOTS[rng.index(EXTRA_SLOTS.len())],
                fragment: generated_fragment(&mut rng, 3),
            });
        }
        for _ in 0..rng.index(3) {
            worksheet.ext_lst.push(generated_fragment(&mut rng, 3));
        }

        let serde = quick_xml::se::to_string(&worksheet).unwrap();
        let (root, typed) = root_children(&serde);
        let mut children: Vec<(WorksheetSlot, String)> = typed
            .into_iter()
            .map(|(slot, xml)| (slot, xml.to_string()))
            .collect();
        for child in &worksheet.opaque {
            let at = children
                .iter()
                .position(|(slot, _)| *slot > child.slot)
                .unwrap_or(children.len());
            children.insert(at, (child.slot, child.fragment.to_xml_string()));
        }
        let mut expected = root.to_string();
        for (_, xml) in &children {
            expected.push_str(xml);
        }
        if !worksheet.ext_lst.is_empty() {
            expected.push_str("<extLst>");
            for extension in &worksheet.ext_lst {
                extension.write_xml(&mut expected);
            }
            expected.push_str("</extLst>");
        }
        expected.push_str("</worksheet>");

        for policy in [CharPolicy::Keep, CharPolicy::Drop] {
            let mut sink = FilteredSink::new();
            sink.filtered = policy == CharPolicy::Drop;
            write_worksheet(&worksheet, policy, &mut sink).unwrap();
            let expected = if policy == CharPolicy::Drop {
                sanitize_xml_document(&expected).into_owned()
            } else {
                expected.clone()
            };
            assert!(
                sink.output == expected,
                "seed {seed:#x} case {case} {policy:?}: {}",
                first_difference(sink.output.as_bytes(), expected.as_bytes())
            );
        }
    }
}

fn limit_metadata(error: Error) -> crate::resource::ResourceLimitError {
    match error {
        Error::ResourceLimitExceeded(metadata) => metadata,
        other => panic!("expected a resource limit error, got {other}"),
    }
}

#[test]
fn xml_part_limit_is_exact_on_both_writers() {
    let mut workbook = Workbook::new();
    let mut entries = Vec::new();
    for row in 1..=8_000u32 {
        for column in ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J"] {
            entries.push((
                format!("{column}{row}"),
                CellValue::Number(f64::from(row) + 0.125),
            ));
        }
    }
    workbook.set_cell_values("Sheet1", entries).unwrap();
    let archive = workbook.save_to_buffer().unwrap();
    let parts = package_parts(&archive);
    let size = parts
        .iter()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .map(|(_, data)| u64::try_from(data.len()).unwrap())
        .unwrap();
    assert!(
        size >= 2 * 1024 * 1024,
        "the worksheet must be at least 2 MiB, got {size}"
    );
    assert!(
        parts
            .iter()
            .filter(|(name, _)| name != "xl/worksheets/sheet1.xml")
            .all(|(_, data)| u64::try_from(data.len()).unwrap() < size - 1),
        "the worksheet must be the largest part"
    );

    let exact = SaveLimits {
        xml_part_bytes: size,
        ..SaveLimits::default()
    };
    let below = SaveLimits {
        xml_part_bytes: size - 1,
        ..SaveLimits::default()
    };
    workbook.save_to_buffer_with_limits(exact).unwrap();
    with_oracle(|| workbook.save_to_buffer_with_limits(exact)).unwrap();
    let writer = limit_metadata(workbook.save_to_buffer_with_limits(below).unwrap_err());
    let oracle =
        limit_metadata(with_oracle(|| workbook.save_to_buffer_with_limits(below)).unwrap_err());
    for metadata in [writer, oracle] {
        assert_eq!(metadata.limit(), size - 1);
        assert_eq!(
            metadata.dimension(),
            crate::resource::ResourceDimension::XmlBytes
        );
        assert_eq!(
            metadata.category(),
            crate::resource::ResourceCategory::Output
        );
        assert_eq!(
            metadata.stage(),
            Some(crate::resource::ResourceStage::Serialize)
        );
        assert_eq!(
            metadata.operation(),
            crate::resource::ResourceOperation::WorkbookSave
        );
        assert!(metadata.observed() > metadata.limit());
    }
}

#[test]
fn wide_rows_flush_within_a_row() {
    let mut workbook = Workbook::new();
    let text: String = "wide & <cell> text ".chars().cycle().take(1024).collect();
    let worksheet = workbook.worksheet_mut("Sheet1").unwrap();
    let cells = (1..=16_384u32)
        .map(|column| {
            let mut cell = plain_cell(column, 1);
            cell.t = CellTypeTag::InlineString;
            cell.is = Some(Box::new(InlineString {
                t: Some(text.clone()),
                ..Default::default()
            }));
            cell
        })
        .collect();
    worksheet.sheet_data = SheetData {
        rows: vec![plain_row(1, cells)],
    };

    let mut sink = FilteredSink::new();
    write_worksheet(
        workbook.worksheet_ref("Sheet1").unwrap(),
        CharPolicy::Drop,
        &mut sink,
    )
    .unwrap();
    assert!(
        sink.direct_calls > 200,
        "{} direct calls",
        sink.direct_calls
    );
    assert!(
        sink.largest_direct <= 64 * 1024 + 2 * 1024,
        "a direct piece of {} bytes",
        sink.largest_direct
    );
    assert!(assert_same_save("wide row", &workbook).is_some());
}

// ---- shared string table -------------------------------------------------

/// The table under `Keep`, as one string.
fn shared_strings_keep(table: &SharedStringTable) -> String {
    struct StringSink(String);

    impl WorksheetSink for StringSink {
        fn serialized(&mut self, xml: &str) -> fmt::Result {
            self.0.push_str(xml);
            Ok(())
        }

        fn direct(&mut self, xml: &str) -> fmt::Result {
            self.0.push_str(xml);
            Ok(())
        }
    }

    let mut sink = StringSink(String::new());
    write_shared_strings(
        table.xml_root(),
        table.xml_items(),
        CharPolicy::Keep,
        &mut sink,
    )
    .unwrap();
    sink.0
}

/// Under `Keep` the writer equals quick-xml's serializer; under `Drop`
/// through the filter it equals the filter over quick-xml's output; the
/// length bound covers both.
fn assert_shared_strings_match(table: &SharedStringTable, context: &dyn fmt::Display) {
    let serde = quick_xml::se::to_string(&table.to_sst()).unwrap();
    let keep = shared_strings_keep(table);
    assert!(
        keep == serde,
        "{context}: keep {}",
        first_difference(keep.as_bytes(), serde.as_bytes())
    );
    let mut sink = FilteredSink::new();
    write_shared_strings(
        table.xml_root(),
        table.xml_items(),
        CharPolicy::Drop,
        &mut sink,
    )
    .unwrap();
    let expected = sanitize_xml_document(&serde);
    assert!(
        sink.output == expected,
        "{context}: drop {}",
        first_difference(sink.output.as_bytes(), expected.as_bytes())
    );
    let bound = shared_strings_len_bound(table.xml_root(), table.xml_items());
    let longest = u64::try_from(keep.len().max(sink.output.len())).unwrap();
    assert!(bound >= longest, "{context}: bound {bound} below {longest}");
}

fn table_from_items(items: Vec<Si>) -> SharedStringTable {
    SharedStringTable::from_sst(Sst {
        xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML.to_string(),
        count: None,
        unique_count: None,
        items,
    })
}

const F64_POOL: [f64; 15] = [
    0.0,
    -0.0,
    11.0,
    11.5,
    -0.25,
    1e21,
    1e-7,
    f64::MAX,
    -f64::MAX,
    f64::MIN_POSITIVE,
    5e-324,
    -5e-324,
    f64::NAN,
    f64::INFINITY,
    f64::NEG_INFINITY,
];

fn generated_f64(rng: &mut XorShift) -> f64 {
    F64_POOL[rng.index(F64_POOL.len())]
}

fn generated_u32(rng: &mut XorShift) -> u32 {
    u32::try_from(rng.next() >> 32).unwrap_or(0)
}

fn generated_space(rng: &mut XorShift) -> String {
    match rng.below(3) {
        0 => "preserve".to_string(),
        1 => "default".to_string(),
        _ => generated_text(rng),
    }
}

fn generated_t(rng: &mut XorShift) -> T {
    T {
        xml_space: maybe(rng, 40, generated_space),
        value: generated_text(rng),
    }
}

fn generated_flag(rng: &mut XorShift) -> BoolVal {
    BoolVal {
        val: maybe(rng, 50, |rng| rng.chance(50)),
    }
}

fn generated_run_properties(rng: &mut XorShift) -> RPr {
    RPr {
        charset: maybe(rng, 20, |rng| FontCharset {
            val: generated_u32(rng) as i32,
        }),
        outline: maybe(rng, 20, generated_flag),
        shadow: maybe(rng, 20, generated_flag),
        condense: maybe(rng, 20, generated_flag),
        extend: maybe(rng, 20, generated_flag),
        r_font: maybe(rng, 40, |rng| FontName {
            val: generated_text(rng),
        }),
        family: maybe(rng, 30, |rng| FontFamily {
            val: generated_u32(rng),
        }),
        b: maybe(rng, 30, generated_flag),
        i: maybe(rng, 30, generated_flag),
        strike: maybe(rng, 30, generated_flag),
        color: maybe(rng, 30, |rng| Color {
            auto: maybe(rng, 20, |rng| rng.chance(50)),
            indexed: maybe(rng, 20, generated_u32),
            rgb: maybe(rng, 50, generated_text),
            theme: maybe(rng, 50, generated_u32),
            tint: maybe(rng, 50, generated_f64),
        }),
        sz: maybe(rng, 40, |rng| FontSize {
            val: generated_f64(rng),
        }),
        u: maybe(rng, 20, |rng| Underline {
            val: maybe(rng, 50, generated_text),
        }),
        vert_align: maybe(rng, 20, |rng| VertAlign {
            val: generated_text(rng),
        }),
        scheme: maybe(rng, 20, |rng| FontScheme {
            val: generated_text(rng),
        }),
    }
}

fn generated_phonetic_properties(rng: &mut XorShift) -> Box<XmlFragment> {
    let names = ["fontId", "type", "alignment"];
    let count = rng.index(names.len() + 1);
    Box::new(XmlFragment {
        name: "phoneticPr".to_string(),
        attributes: names[..count]
            .iter()
            .map(|name| (name.to_string(), generated_text(rng)))
            .collect(),
        ..Default::default()
    })
}

fn generated_si(rng: &mut XorShift) -> Si {
    let runs = if rng.chance(30) { 1 + rng.index(3) } else { 0 };
    let guides = if rng.chance(20) { 1 + rng.index(3) } else { 0 };
    Si {
        t: maybe(rng, 80, generated_t),
        r: (0..runs)
            .map(|_| R {
                r_pr: maybe(rng, 60, generated_run_properties),
                t: generated_t(rng),
            })
            .collect(),
        r_ph: (0..guides)
            .map(|_| PhoneticText {
                sb: maybe(rng, 80, generated_u32),
                eb: maybe(rng, 80, generated_u32),
                t: generated_t(rng),
            })
            .collect(),
        phonetic_pr: maybe(rng, 15, generated_phonetic_properties),
    }
}

/// A table loaded from generated items, then grown by plain strings the way
/// the cell API adds them.
fn generated_table(rng: &mut XorShift) -> SharedStringTable {
    let items = (0..rng.index(8)).map(|_| generated_si(rng)).collect();
    let mut table = table_from_items(items);
    for _ in 0..rng.index(6) {
        table.add(&generated_text(rng));
    }
    table
}

fn shared_strings_archive(
    table: &SharedStringTable,
    direct: bool,
    limit: u64,
) -> Result<Vec<u8>, Error> {
    // Pinned like a real save, so two archives built a second apart match.
    let options = SimpleFileOptions::default()
        .compression_method(CompressionMethod::Deflated)
        .last_modified_time(zip::DateTime::default());
    let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    if direct {
        write_shared_strings_part(&mut zip, "xl/sharedStrings.xml", table, options, limit)?;
    } else {
        write_xml_part(
            &mut zip,
            "xl/sharedStrings.xml",
            &table.to_sst(),
            options,
            limit,
        )?;
    }
    Ok(zip.finish().unwrap().into_inner())
}

#[test]
fn shared_strings_writer_matches_serde_on_generated_tables() {
    let seed = 0x55D1_5EED_0000_0005_u64;
    let cases = generated_cases();
    let limit = SaveLimits::default().xml_part_bytes;
    let mut rng = XorShift::new(seed);
    for case in 0..cases {
        let table = generated_table(&mut rng);
        let label = format!("seed {seed:#x} case {case}");
        assert_shared_strings_match(&table, &label);
        let writer = shared_strings_archive(&table, true, limit).unwrap();
        let oracle = shared_strings_archive(&table, false, limit).unwrap();
        assert_same_archive(&label, &writer, &oracle);
    }
    println!("compared {cases} generated shared string tables (seed {seed:#x})");
}

#[test]
fn shared_strings_writer_matches_save_filter_exhaustively() {
    let values = exhaustive_values();
    for value in &values {
        let text = |xml_space: Option<&str>| T {
            xml_space: xml_space.map(str::to_string),
            value: value.clone(),
        };
        let mut table = table_from_items(vec![
            Si {
                t: Some(text(Some(value.as_str()))),
                ..Default::default()
            },
            Si {
                t: Some(text(None)),
                ..Default::default()
            },
            Si {
                r: vec![R {
                    r_pr: Some(RPr {
                        r_font: Some(FontName { val: value.clone() }),
                        scheme: Some(FontScheme { val: value.clone() }),
                        ..Default::default()
                    }),
                    t: text(Some(value.as_str())),
                }],
                ..Default::default()
            },
        ]);
        table.add(value);
        assert_shared_strings_match(&table, &format_args!("{value:?}"));
    }
    println!("compared {} values", values.len());
}

#[test]
fn shared_strings_bound_covers_widest_values() {
    let wide = "\u{1}_x0041_\"".repeat(40);
    let flag = || Some(BoolVal { val: Some(false) });
    let full = RPr {
        charset: Some(FontCharset { val: i32::MIN }),
        outline: flag(),
        shadow: flag(),
        condense: flag(),
        extend: flag(),
        r_font: Some(FontName { val: wide.clone() }),
        family: Some(FontFamily { val: u32::MAX }),
        b: flag(),
        i: flag(),
        strike: flag(),
        color: Some(Color {
            auto: Some(false),
            indexed: Some(u32::MAX),
            rgb: Some(wide.clone()),
            theme: Some(u32::MAX),
            tint: Some(-5e-324),
        }),
        sz: Some(FontSize { val: -5e-324 }),
        u: Some(Underline {
            val: Some(wide.clone()),
        }),
        vert_align: Some(VertAlign { val: wide.clone() }),
        scheme: Some(FontScheme { val: wide.clone() }),
    };
    let mut table = table_from_items(vec![Si {
        t: Some(T {
            xml_space: Some(wide.clone()),
            value: wide.clone(),
        }),
        r: vec![R {
            r_pr: Some(full),
            t: T {
                xml_space: Some(wide.clone()),
                value: wide.clone(),
            },
        }],
        r_ph: vec![PhoneticText {
            sb: Some(u32::MAX),
            eb: Some(u32::MAX),
            t: T {
                xml_space: Some(wide.clone()),
                value: wide.clone(),
            },
        }],
        phonetic_pr: Some(Box::new(XmlFragment {
            name: "phoneticPr".to_string(),
            attributes: vec![("fontId".to_string(), wide.clone())],
            ..Default::default()
        })),
    }]);
    table.add(&wide);
    table.add(&format!(" {wide} "));
    assert_shared_strings_match(&table, &"widest values");
}

#[test]
fn shared_strings_part_limit_matches_serde() {
    let mut workbook = Workbook::new();
    let entries: Vec<(String, CellValue)> = (1..=2_000u32)
        .map(|row| {
            (
                format!("A{row}"),
                CellValue::String(format!("{row:05} {}", "shared & <text> ".repeat(12))),
            )
        })
        .collect();
    workbook.set_cell_values("Sheet1", entries).unwrap();
    let archive = workbook.save_to_buffer().unwrap();
    let parts = package_parts(&archive);
    let size = parts
        .iter()
        .find(|(name, _)| name == "xl/sharedStrings.xml")
        .map(|(_, data)| u64::try_from(data.len()).unwrap())
        .unwrap();
    assert!(
        parts
            .iter()
            .filter(|(name, _)| name != "xl/sharedStrings.xml")
            .all(|(_, data)| u64::try_from(data.len()).unwrap() < size - 1),
        "the shared string table must be the largest part"
    );
    // The exact fit is decided by counting; one byte less takes serde.
    let bound = shared_strings_len_bound(
        workbook.sst_runtime.xml_root(),
        workbook.sst_runtime.xml_items(),
    );
    assert!(
        bound > size,
        "bound {bound} must exceed the part size {size}"
    );
    assert!(shared_strings_fit(&workbook.sst_runtime, size));
    assert!(!shared_strings_fit(&workbook.sst_runtime, size - 1));

    let mut failures = 0usize;
    for limit in [size - 1, size, size + 1, bound + 64] {
        let limits = SaveLimits {
            xml_part_bytes: limit,
            ..SaveLimits::default()
        };
        let label = format!("part limit {limit} for a {size} byte table");
        let writer = workbook.save_to_buffer_with_limits(limits);
        let oracle = with_oracle(|| workbook.save_to_buffer_with_limits(limits));
        match (writer, oracle) {
            (Ok(writer), Ok(oracle)) => assert_same_archive(&label, &writer, &oracle),
            (Err(writer), Err(oracle)) => {
                assert_eq!(writer.to_string(), oracle.to_string(), "{label}");
                let (writer, oracle) = (limit_metadata(writer), limit_metadata(oracle));
                assert_eq!(writer, oracle, "{label}");
                assert_eq!(writer.observed(), oracle.observed(), "{label}");
                failures += 1;
            }
            (writer, oracle) => panic!(
                "{label}: one save failed: writer {:?}, oracle {:?}",
                writer.map(|bytes| bytes.len()),
                oracle.map(|bytes| bytes.len())
            ),
        }
    }
    assert_eq!(failures, 1);
}
