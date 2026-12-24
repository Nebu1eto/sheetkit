//! Structure-aware fuzz drivers shared by the cargo-fuzz targets in "fuzz/"
//! and the bounded stable test "security_structured_fuzz" in sheetkit-core.
//!
//! Every target reads its input as a plan: a byte string whose bytes choose a
//! seed, the mutations applied to the XML inside the package parts, the open
//! mode, and the API calls made on the result. libFuzzer mutates the plan; the
//! stable test generates plans from a fixed pseudo-random sequence. Both run
//! exactly the same code, so the per-PR test keeps the drivers compiling and
//! exercised even where no nightly toolchain or libFuzzer is available.
//!
//! The magnitudes that make a mutation hostile (nesting depth, run length,
//! copy count) come from a [Profile]. The full profile reproduces the shapes
//! that byte-level fuzzing missed; the bounded
//! profile keeps the same operators at sizes that finish quickly in a debug
//! build.

use std::collections::BTreeSet;
use std::io::{Cursor, Read};
use std::sync::OnceLock;

use sheetkit_core::cell::CellValue;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook, WorkbookFormat};

#[path = "fuzz_formula.rs"]
mod fuzz_formula;

/// Size limits that turn the mutation operators into hostile shapes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Profile {
    /// Longest run of repeated bytes written into an attribute or text value.
    pub max_run: usize,
    /// Deepest element nesting inserted by one operator.
    pub max_nest: usize,
    /// Most copies made by one duplication operator.
    pub max_copies: usize,
    /// Largest part size a mutation may produce; larger results are dropped.
    pub max_part_bytes: usize,
    /// Largest accepted target input.
    pub max_input_bytes: usize,
    /// Cap on key-derivation iterations for encrypted opens, if any.
    pub max_kdf_iterations: Option<u64>,
}

/// Returns the full profile (true) used by libFuzzer, or the bounded profile
/// (false) used by the per-PR stable test.
pub fn profile(full: bool) -> Profile {
    if full {
        Profile {
            max_run: 600_000,
            max_nest: 20_000,
            max_copies: 4_096,
            max_part_bytes: 16 * 1024 * 1024,
            max_input_bytes: 8 * 1024 * 1024,
            max_kdf_iterations: None,
        }
    } else {
        Profile {
            max_run: 4_096,
            max_nest: 24,
            max_copies: 24,
            max_part_bytes: 1024 * 1024,
            max_input_bytes: 1024 * 1024,
            max_kdf_iterations: Some(200_000),
        }
    }
}

/// Records which API methods a driver called and a digest of their outcomes.
#[derive(Debug, Default)]
pub struct Trace {
    /// When true, called method names are collected in calls.
    pub record: bool,
    /// Names of the API methods called so far.
    pub calls: BTreeSet<&'static str>,
    /// Order-sensitive digest of call outcomes, used to check determinism.
    pub digest: u64,
}

impl Trace {
    /// Creates a trace; record selects whether method names are collected.
    pub fn new(record: bool) -> Self {
        Self {
            record,
            calls: BTreeSet::new(),
            digest: 0,
        }
    }

    fn hit(&mut self, name: &'static str) {
        if self.record {
            self.calls.insert(name);
        }
    }

    fn observe(&mut self, ok: bool) {
        self.digest = self.digest.rotate_left(5) ^ (u64::from(ok) + 1);
    }
}

/// Calls a Result-returning API, records its name and its outcome.
macro_rules! call {
    ($trace:expr, $name:literal, $expr:expr) => {{
        $trace.hit($name);
        let result = $expr;
        $trace.observe(result.is_ok());
        result
    }};
}

/// Calls an API that does not return a Result and records its name.
macro_rules! touch {
    ($trace:expr, $name:literal, $expr:expr) => {{
        $trace.hit($name);
        $expr
    }};
}

/// Runs one input through the named target.
///
/// Targets: "package_api", "encrypted_open", "vba", "numfmt". An unknown name
/// panics, because it is a harness bug.
pub fn run(target: &str, data: &[u8], profile: &Profile, trace: &mut Trace) {
    if data.len() > profile.max_input_bytes {
        return;
    }
    match target {
        "package_api" => run_package(data, profile, trace),
        "encrypted_open" => run_encrypted(data, profile, trace),
        "vba" => run_vba(data, profile, trace),
        "numfmt" => run_numfmt(data, profile, trace),
        other => panic!("unknown structured fuzz target {other}"),
    }
}

// ---------------------------------------------------------------------------
// Plan decoding

/// Reads decisions from fuzz input; an exhausted plan yields zeros, so a short
/// plan always selects the first, benign choice.
pub struct Plan<'a> {
    data: &'a [u8],
    position: usize,
}

impl<'a> Plan<'a> {
    /// Wraps input bytes.
    pub fn new(data: &'a [u8]) -> Self {
        Self { data, position: 0 }
    }

    fn byte(&mut self) -> u8 {
        let value = self.data.get(self.position).copied().unwrap_or(0);
        self.position = self.position.saturating_add(1);
        value
    }

    fn u32(&mut self) -> u32 {
        u32::from_le_bytes([self.byte(), self.byte(), self.byte(), self.byte()])
    }

    /// Returns a value in 0..n (0 when n is 0).
    fn below(&mut self, n: usize) -> usize {
        if n <= 1 {
            return 0;
        }
        if n <= 256 {
            usize::from(self.byte()) % n
        } else {
            self.u32() as usize % n
        }
    }

    fn flag(&mut self) -> bool {
        self.byte() & 1 == 1
    }

    /// Chooses a size up to max, biased toward sizes that cross 8- and 16-bit
    /// boundaries and toward max itself.
    fn magnitude(&mut self, max: usize) -> usize {
        const SIZES: [usize; 16] = [
            1, 2, 3, 8, 64, 255, 256, 300, 1_024, 4_096, 20_000, 65_535, 65_536, 65_537, 70_000,
            600_000,
        ];
        let choice = self.below(20);
        let size = match choice {
            0..=15 => SIZES[choice],
            16 => max,
            _ => 1 + self.below(max.max(1)),
        };
        size.clamp(1, max.max(1))
    }
}

// ---------------------------------------------------------------------------
// Package parts and ZIP assembly

/// One named part of an OPC package.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Part {
    /// ZIP entry name.
    pub name: String,
    /// Uncompressed entry bytes.
    pub data: Vec<u8>,
}

fn is_xml_part(name: &str) -> bool {
    name.ends_with(".xml") || name.ends_with(".rels") || name.ends_with(".vml")
}

/// Reads all entries of a ZIP package. Returns None when the archive is not
/// readable by the ZIP layer.
pub fn read_parts(package: &[u8]) -> Option<Vec<Part>> {
    let mut archive = zip::ZipArchive::new(Cursor::new(package)).ok()?;
    let mut parts = Vec::with_capacity(archive.len());
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).ok()?;
        let name = entry.name().to_string();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).ok()?;
        parts.push(Part { name, data });
    }
    Some(parts)
}

const fn crc_table() -> [u32; 256] {
    let mut table = [0_u32; 256];
    let mut index = 0;
    while index < 256 {
        let mut value = index as u32;
        let mut bit = 0;
        while bit < 8 {
            value = if value & 1 == 1 {
                0xEDB8_8320 ^ (value >> 1)
            } else {
                value >> 1
            };
            bit += 1;
        }
        table[index] = value;
        index += 1;
    }
    table
}

static CRC_TABLE: [u32; 256] = crc_table();

fn crc32(data: &[u8]) -> u32 {
    let mut crc = u32::MAX;
    for &byte in data {
        crc = CRC_TABLE[((crc ^ u32::from(byte)) & 0xFF) as usize] ^ (crc >> 8);
    }
    !crc
}

/// Builds a stored (uncompressed) ZIP archive. Unlike the library writer it
/// keeps duplicate entry names, so aliasing mutations survive.
pub fn build_zip(parts: &[Part]) -> Vec<u8> {
    let mut output = Vec::new();
    let mut central = Vec::new();
    let mut count = 0_u16;
    for part in parts {
        let (Ok(name_len), Ok(size), Ok(offset)) = (
            u16::try_from(part.name.len()),
            u32::try_from(part.data.len()),
            u32::try_from(output.len()),
        ) else {
            continue;
        };
        let Some(next) = count.checked_add(1) else {
            break;
        };
        count = next;
        let crc = crc32(&part.data);
        output.extend_from_slice(&0x0403_4b50_u32.to_le_bytes());
        output.extend_from_slice(&[20, 0, 0, 0, 0, 0, 0, 0, 0x21, 0]);
        output.extend_from_slice(&crc.to_le_bytes());
        output.extend_from_slice(&size.to_le_bytes());
        output.extend_from_slice(&size.to_le_bytes());
        output.extend_from_slice(&name_len.to_le_bytes());
        output.extend_from_slice(&0_u16.to_le_bytes());
        output.extend_from_slice(part.name.as_bytes());
        output.extend_from_slice(&part.data);

        central.extend_from_slice(&0x0201_4b50_u32.to_le_bytes());
        central.extend_from_slice(&[20, 0, 20, 0, 0, 0, 0, 0, 0, 0, 0x21, 0]);
        central.extend_from_slice(&crc.to_le_bytes());
        central.extend_from_slice(&size.to_le_bytes());
        central.extend_from_slice(&size.to_le_bytes());
        central.extend_from_slice(&name_len.to_le_bytes());
        central.extend_from_slice(&[0; 12]);
        central.extend_from_slice(&offset.to_le_bytes());
        central.extend_from_slice(part.name.as_bytes());
    }
    let central_offset = u32::try_from(output.len()).unwrap_or(u32::MAX);
    let central_size = u32::try_from(central.len()).unwrap_or(u32::MAX);
    output.extend_from_slice(&central);
    output.extend_from_slice(&0x0605_4b50_u32.to_le_bytes());
    output.extend_from_slice(&[0, 0, 0, 0]);
    output.extend_from_slice(&count.to_le_bytes());
    output.extend_from_slice(&count.to_le_bytes());
    output.extend_from_slice(&central_size.to_le_bytes());
    output.extend_from_slice(&central_offset.to_le_bytes());
    output.extend_from_slice(&0_u16.to_le_bytes());
    output
}

// ---------------------------------------------------------------------------
// Seed workbooks

/// Number of built-in seed packages.
pub const SEED_COUNT: usize = 4;

/// Returns the parts of seed package index: 0 feature-rich without a chart,
/// 1 feature-rich with a chart, 2 minimal, 3 minimal with a VBA project.
pub fn seed_parts(index: usize) -> &'static [Part] {
    static SEEDS: OnceLock<Vec<Vec<Part>>> = OnceLock::new();
    let seeds = SEEDS.get_or_init(|| {
        let rich = build_rich_workbook(false);
        let chart = build_rich_workbook(true);
        let mut minimal = Workbook::new();
        minimal
            .set_cell_value("Sheet1", "A1", CellValue::Number(1.0))
            .expect("minimal seed cell must be writable");
        let minimal = minimal
            .save_to_buffer()
            .expect("minimal seed must serialize");
        let minimal = read_parts(&minimal).expect("minimal seed must be readable");
        let mut vba = minimal.clone();
        vba.push(Part {
            name: "xl/vbaProject.bin".to_string(),
            data: VBA_SEED.to_vec(),
        });
        vec![rich, chart, minimal, vba]
    });
    &seeds[index % seeds.len()]
}

/// A minimal one-module VBA project (CFB container).
const VBA_SEED: &[u8] = include_bytes!("fuzz-corpus/vba/one-module-project.seed");

const PNG_1X1: [u8; 67] = [
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 0x0D, 0x49, 0x48, 0x44, 0x52, 0, 0, 0,
    1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 0x1F, 0x15, 0xC4, 0x89, 0, 0, 0, 0x0A, 0x49, 0x44, 0x41, 0x54,
    0x78, 0x9C, 0x63, 0, 1, 0, 0, 5, 0, 1, 0x0D, 0x0A, 0x2D, 0xB4, 0, 0, 0, 0, 0x49, 0x45, 0x4E,
    0x44, 0xAE, 0x42, 0x60, 0x82,
];

const SEED_FORMATS: [&str; 8] = [
    "#,##0.00",
    "0.00E+00",
    "yyyy-mm-dd hh:mm:ss",
    "# ?/?",
    "[Red]0.0;[Blue]-0.0;\"zero\"",
    "\"caf\u{e9} \"@",
    "[$-409]mmmm d, yyyy",
    "0.000%",
];

fn build_rich_workbook(with_chart: bool) -> Vec<Part> {
    use sheetkit_core::comment::CommentConfig;
    use sheetkit_core::conditional::{
        CfOperator, CfValueType, ConditionalFormatRule, ConditionalFormatType,
    };
    use sheetkit_core::doc_props::{AppProperties, CustomPropertyValue, DocProperties};
    use sheetkit_core::style::{NumFmtStyle, Style};
    use sheetkit_core::table::{TableColumn, TableConfig};
    use sheetkit_core::threaded_comment::ThreadedCommentInput;
    use sheetkit_core::validation::DataValidationConfig;

    let mut wb = Workbook::new();
    let sheet = "Sheet1";
    let header = ["Name", "Region", "Sales", "When"];
    for (index, title) in header.iter().enumerate() {
        let cell = format!("{}1", ["A", "B", "C", "D"][index]);
        wb.set_cell_value(sheet, &cell, CellValue::String((*title).to_string()))
            .expect("seed header");
    }
    let names = ["alpha", "b\u{e9}ta", "\u{d55c}\u{ae00}", "emoji \u{1F600}"];
    for (index, name) in names.iter().enumerate() {
        let row = index + 2;
        wb.set_cell_value(
            sheet,
            &format!("A{row}"),
            CellValue::String((*name).to_string()),
        )
        .expect("seed name");
        wb.set_cell_value(
            sheet,
            &format!("B{row}"),
            CellValue::String(if index % 2 == 0 { "East" } else { "West" }.to_string()),
        )
        .expect("seed region");
        wb.set_cell_value(
            sheet,
            &format!("C{row}"),
            CellValue::Number(10.5 * row as f64),
        )
        .expect("seed sales");
        wb.set_cell_value(
            sheet,
            &format!("D{row}"),
            CellValue::Number(45_000.25 + row as f64),
        )
        .expect("seed date");
    }
    for (index, code) in SEED_FORMATS.iter().enumerate() {
        let style = wb
            .add_style(&Style {
                num_fmt: Some(NumFmtStyle::Custom((*code).to_string())),
                ..Style::default()
            })
            .expect("seed style");
        let cell = format!("F{}", index + 1);
        wb.set_cell_value(
            sheet,
            &cell,
            CellValue::Number(-1234.5678 * (index as f64 + 1.0)),
        )
        .expect("seed formatted cell");
        wb.set_cell_style(sheet, &cell, style)
            .expect("seed formatted style");
    }
    wb.set_cell_value(sheet, "G1", CellValue::Bool(true))
        .expect("seed bool");
    wb.set_cell_formula(sheet, "C6", "SUM(C2:C5)")
        .expect("seed formula");
    wb.set_cell_formula(sheet, "E2", "TEXT(C2,\"#,##0.00\")&A2")
        .expect("seed text formula");
    wb.fill_formula(sheet, "H2:H5", "C2*2")
        .expect("seed shared formula");
    wb.merge_cells(sheet, "I1", "J2").expect("seed merge");
    wb.add_table(
        sheet,
        &TableConfig {
            name: "Table1".to_string(),
            display_name: "Table1".to_string(),
            range: "A1:C5".to_string(),
            columns: ["Name", "Region", "Sales"]
                .iter()
                .map(|name| TableColumn {
                    name: (*name).to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                })
                .collect(),
            ..TableConfig::default()
        },
    )
    .expect("seed table");
    wb.add_slicer(
        sheet,
        &sheetkit_core::slicer::SlicerConfig {
            name: "RegionSlicer".to_string(),
            cell: "L1".to_string(),
            table_name: "Table1".to_string(),
            column_name: "Region".to_string(),
            caption: None,
            style: None,
            width: None,
            height: None,
            show_caption: None,
            column_count: None,
        },
    )
    .expect("seed slicer");
    wb.add_comment(
        sheet,
        &CommentConfig {
            cell: "A1".to_string(),
            author: "Author".to_string(),
            text: "note text".to_string(),
        },
    )
    .expect("seed comment");
    wb.add_threaded_comment(
        sheet,
        "B1",
        &ThreadedCommentInput {
            author: "Author".to_string(),
            text: "thread text".to_string(),
            parent_id: None,
        },
    )
    .expect("seed threaded comment");
    wb.add_form_control(
        sheet,
        sheetkit_core::control::FormControlConfig::button("N4", "Run"),
    )
    .expect("seed form control");
    wb.add_sparkline(
        sheet,
        &sheetkit_core::sparkline::SparklineConfig::new("Sheet1!C2:C5", "K2"),
    )
    .expect("seed sparkline");
    wb.add_data_validation(
        sheet,
        &DataValidationConfig::dropdown("B2:B5", &["East", "West"]),
    )
    .expect("seed validation");
    wb.set_conditional_format(
        sheet,
        "C2:C5",
        &[
            ConditionalFormatRule {
                rule_type: ConditionalFormatType::CellIs {
                    operator: CfOperator::LessThan,
                    formula: "20".to_string(),
                    formula2: None,
                },
                format: None,
                priority: Some(1),
                stop_if_true: false,
            },
            ConditionalFormatRule {
                rule_type: ConditionalFormatType::ColorScale {
                    min_type: CfValueType::Min,
                    min_value: None,
                    min_color: "FFF8696B".to_string(),
                    mid_type: None,
                    mid_value: None,
                    mid_color: None,
                    max_type: CfValueType::Max,
                    max_value: None,
                    max_color: "FF63BE7B".to_string(),
                },
                format: None,
                priority: Some(2),
                stop_if_true: false,
            },
        ],
    )
    .expect("seed conditional format");
    wb.add_image(
        sheet,
        &sheetkit_core::image::ImageConfig {
            data: PNG_1X1.to_vec(),
            format: sheetkit_core::image::ImageFormat::Png,
            from_cell: "P1".to_string(),
            width_px: 16,
            height_px: 16,
        },
    )
    .expect("seed image");
    wb.add_shape(
        sheet,
        &sheetkit_core::shape::ShapeConfig {
            shape_type: sheetkit_core::shape::ShapeType::Rect,
            from_cell: "P4".to_string(),
            to_cell: "R8".to_string(),
            text: Some("shape".to_string()),
            fill_color: Some("4472C4".to_string()),
            line_color: None,
            line_width: Some(1.5),
        },
    )
    .expect("seed shape");
    if with_chart {
        wb.add_chart(
            sheet,
            "P10",
            "U20",
            &sheetkit_core::chart::ChartConfig {
                chart_type: sheetkit_core::chart::ChartType::Col,
                title: Some("Sales".to_string()),
                series: vec![sheetkit_core::chart::ChartSeries {
                    name: "Sales".to_string(),
                    categories: "Sheet1!$A$2:$A$5".to_string(),
                    values: "Sheet1!$C$2:$C$5".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: true,
                view_3d: None,
            },
        )
        .expect("seed chart");
    }
    wb.set_cell_hyperlink(
        sheet,
        "A2",
        sheetkit_core::hyperlink::HyperlinkType::External("https://example.com/a".to_string()),
        Some("display"),
        Some("tooltip"),
    )
    .expect("seed hyperlink");
    wb.set_cell_hyperlink(
        sheet,
        "A3",
        sheetkit_core::hyperlink::HyperlinkType::Internal("Data!A1".to_string()),
        None,
        None,
    )
    .expect("seed internal hyperlink");
    wb.set_panes(sheet, "B2").expect("seed panes");
    wb.set_header_footer(sheet, Some("&CHeader"), Some("&CFooter"))
        .expect("seed header footer");
    wb.insert_page_break(sheet, 10).expect("seed page break");
    wb.set_row_height(sheet, 3, 30.0).expect("seed row height");
    wb.set_col_width(sheet, "A", 20.0).expect("seed col width");
    wb.set_row_outline_level(sheet, 4, 1).expect("seed outline");

    wb.new_sheet("Data").expect("seed data sheet");
    for row in 1..=5_u32 {
        let label = if row == 1 {
            "Key".to_string()
        } else {
            format!("k{}", row % 2)
        };
        wb.set_cell_value("Data", &format!("A{row}"), CellValue::String(label))
            .expect("seed data key");
        let value = if row == 1 {
            CellValue::String("Value".to_string())
        } else {
            CellValue::Number(f64::from(row))
        };
        wb.set_cell_value("Data", &format!("B{row}"), value)
            .expect("seed data value");
    }
    wb.add_pivot_table(&sheetkit_core::pivot::PivotTableConfig {
        name: "Pivot1".to_string(),
        source_sheet: "Data".to_string(),
        source_range: "A1:B5".to_string(),
        target_sheet: "Data".to_string(),
        target_cell: "E1".to_string(),
        rows: vec![sheetkit_core::pivot::PivotField {
            name: "Key".to_string(),
        }],
        columns: vec![],
        data: vec![sheetkit_core::pivot::PivotDataField {
            name: "Value".to_string(),
            function: sheetkit_core::pivot::AggregateFunction::Sum,
            display_name: None,
        }],
    })
    .expect("seed pivot");
    wb.set_defined_name("SalesRange", "Sheet1!$C$2:$C$5", None, None)
        .expect("seed defined name");
    wb.set_doc_props(DocProperties {
        title: Some("Seed".to_string()),
        creator: Some("SheetKit fuzz".to_string()),
        ..DocProperties::default()
    });
    wb.set_app_props(AppProperties {
        company: Some("SheetKit".to_string()),
        ..AppProperties::default()
    });
    wb.set_custom_property(
        "Project",
        CustomPropertyValue::String("SheetKit".to_string()),
    );
    let bytes = wb.save_to_buffer().expect("rich seed must serialize");
    read_parts(&bytes).expect("rich seed must be readable")
}

// ---------------------------------------------------------------------------
// XML tokenizer working on bytes, so invalid UTF-8 survives mutation

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum TokenKind {
    Open,
    Empty,
    Close,
    Text,
    Other,
}

#[derive(Debug, Clone, Copy)]
struct Token {
    start: usize,
    end: usize,
    kind: TokenKind,
    name: (usize, usize),
}

fn is_name_byte(byte: u8) -> bool {
    byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b':' | b'.' | b'-') || byte >= 0x80
}

fn find(haystack: &[u8], from: usize, needle: &[u8]) -> Option<usize> {
    haystack
        .get(from..)?
        .windows(needle.len())
        .position(|window| window == needle)
        .map(|offset| from + offset)
}

fn tokenize(data: &[u8]) -> Vec<Token> {
    let mut tokens = Vec::new();
    let mut index = 0;
    while index < data.len() {
        if data[index] != b'<' {
            let end = data[index..]
                .iter()
                .position(|&byte| byte == b'<')
                .map_or(data.len(), |offset| index + offset);
            tokens.push(Token {
                start: index,
                end,
                kind: TokenKind::Text,
                name: (0, 0),
            });
            index = end;
            continue;
        }
        let rest = &data[index..];
        let special = [
            (b"<!--".as_slice(), b"-->".as_slice()),
            (b"<![CDATA[".as_slice(), b"]]>".as_slice()),
            (b"<?".as_slice(), b"?>".as_slice()),
            (b"<!".as_slice(), b">".as_slice()),
        ];
        if let Some((_, terminator)) = special.iter().find(|(open, _)| rest.starts_with(open)) {
            let end =
                find(data, index + 2, terminator).map_or(data.len(), |at| at + terminator.len());
            tokens.push(Token {
                start: index,
                end,
                kind: TokenKind::Other,
                name: (0, 0),
            });
            index = end;
            continue;
        }
        let closing = rest.get(1) == Some(&b'/');
        let name_start = index + 1 + usize::from(closing);
        let mut name_end = name_start;
        while name_end < data.len() && is_name_byte(data[name_end]) {
            name_end += 1;
        }
        if name_end == name_start {
            tokens.push(Token {
                start: index,
                end: index + 1,
                kind: TokenKind::Text,
                name: (0, 0),
            });
            index += 1;
            continue;
        }
        let mut cursor = name_end;
        let mut quote = None;
        while cursor < data.len() {
            let byte = data[cursor];
            match quote {
                Some(open) if byte == open => quote = None,
                Some(_) => {}
                None if byte == b'"' || byte == b'\'' => quote = Some(byte),
                None if byte == b'>' => break,
                None => {}
            }
            cursor += 1;
        }
        let end = (cursor + 1).min(data.len());
        let kind = if closing {
            TokenKind::Close
        } else if cursor > 0 && data.get(cursor - 1) == Some(&b'/') {
            TokenKind::Empty
        } else {
            TokenKind::Open
        };
        tokens.push(Token {
            start: index,
            end,
            kind,
            name: (name_start, name_end),
        });
        index = end;
    }
    tokens
}

#[derive(Debug, Clone, Copy)]
struct Element {
    open: usize,
    close: usize,
    parent: Option<usize>,
}

fn elements(data: &[u8], tokens: &[Token]) -> Vec<Element> {
    let mut found: Vec<Element> = Vec::new();
    let mut stack: Vec<usize> = Vec::new();
    for (index, token) in tokens.iter().enumerate() {
        match token.kind {
            TokenKind::Empty => found.push(Element {
                open: index,
                close: index,
                parent: stack.last().copied(),
            }),
            TokenKind::Open => {
                found.push(Element {
                    open: index,
                    close: usize::MAX,
                    parent: stack.last().copied(),
                });
                stack.push(found.len() - 1);
            }
            TokenKind::Close => {
                let name = &data[token.name.0..token.name.1];
                if let Some(depth) = stack.iter().rposition(|&element| {
                    let open = tokens[found[element].open];
                    &data[open.name.0..open.name.1] == name
                }) {
                    found[stack[depth]].close = index;
                    stack.truncate(depth);
                }
            }
            TokenKind::Text | TokenKind::Other => {}
        }
    }
    // Drop unclosed elements and renumber parent links to the kept list.
    let mut renumbered = vec![None; found.len()];
    let mut kept = Vec::with_capacity(found.len());
    for (index, element) in found.iter().enumerate() {
        if element.close != usize::MAX {
            renumbered[index] = Some(kept.len());
            kept.push(Element {
                parent: element.parent.and_then(|parent| renumbered[parent]),
                ..*element
            });
        }
    }
    kept
}

#[derive(Debug, Clone, Copy)]
struct Attribute {
    name: (usize, usize),
    value: (usize, usize),
    whole: (usize, usize),
}

fn attributes(data: &[u8], tokens: &[Token]) -> Vec<Attribute> {
    let mut found = Vec::new();
    for token in tokens {
        if !matches!(token.kind, TokenKind::Open | TokenKind::Empty) {
            continue;
        }
        let mut cursor = token.name.1;
        while cursor < token.end {
            while cursor < token.end && data[cursor].is_ascii_whitespace() {
                cursor += 1;
            }
            let name_start = cursor;
            while cursor < token.end && is_name_byte(data[cursor]) {
                cursor += 1;
            }
            let name_end = cursor;
            if name_end == name_start || data.get(cursor) != Some(&b'=') {
                break;
            }
            cursor += 1;
            let Some(&quote) = data.get(cursor) else {
                break;
            };
            if quote != b'"' && quote != b'\'' {
                break;
            }
            let value_start = cursor + 1;
            let Some(value_end) = data[value_start..token.end]
                .iter()
                .position(|&byte| byte == quote)
                .map(|offset| value_start + offset)
            else {
                break;
            };
            found.push(Attribute {
                name: (name_start, name_end),
                value: (value_start, value_end),
                whole: (name_start, value_end + 1),
            });
            cursor = value_end + 1;
        }
    }
    found
}

fn texts(data: &[u8], tokens: &[Token]) -> Vec<(usize, usize)> {
    tokens
        .iter()
        .filter(|token| {
            token.kind == TokenKind::Text
                && data[token.start..token.end]
                    .iter()
                    .any(|byte| !byte.is_ascii_whitespace())
        })
        .map(|token| (token.start, token.end))
        .collect()
}

// ---------------------------------------------------------------------------
// Mutation operators

/// Attribute values that exercise numeric extremes, references, entities,
/// path traversal and non-ASCII input.
pub const ATTRIBUTE_POOL: [&str; 40] = [
    "-1",
    "0",
    "1",
    "2",
    "65536",
    "16385",
    "1048577",
    "2147483648",
    "4294967296",
    "99999999999999999999",
    "1e309",
    "NaN",
    "-0",
    "0.5",
    "\u{663}",
    "",
    "&#0;",
    "&#xD800;",
    "&amp;",
    "&lt;x",
    "\u{e9}\u{e9}\u{e9}\u{e9}",
    "\u{1F600}",
    "true",
    "false",
    "rId999",
    "rId1",
    "../../../etc/passwd",
    "/xl/worksheets/sheet1.xml",
    "A1:XFD1048576",
    "XFE1048577",
    "A0",
    "$A$1:$B",
    "'x'!A1",
    "#REF!",
    "A1 B2 C3",
    "B2:A1",
    "A:A",
    " ",
    "\t",
    "\u{FF10}\u{FF10}\u{FF10}",
];

/// Text node values with the same intent as [ATTRIBUTE_POOL].
pub const TEXT_POOL: [&str; 24] = [
    "-1",
    "0",
    "65536",
    "4294967296",
    "99999999999999999999",
    "1e309",
    "NaN",
    "",
    "&#0;",
    "&#xD800;",
    "&undefined;",
    "&lt;",
    "\u{e9}\u{e9}",
    "\u{1F600}",
    "true",
    "#REF!",
    "A1:XFD1048576",
    "=1+1",
    "1, 2, 3, 4, 5, 6, 7, 8",
    "-1, -1, -1, -1, -1, -1, -1, -1",
    "2024-13-45T99:99:99",
    " ",
    "SUM(",
    "_x0000_",
];

const MULTIBYTE: [&str; 3] = ["\u{e9}", "\u{20ac}", "\u{1F600}"];

/// Element-level operators.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ElementOp {
    /// Remove the element and its subtree.
    Delete,
    /// Repeat the element count times.
    Duplicate,
    /// Write the close tag before the content and the start tag after it.
    SwapOpenClose,
    /// Insert a stray close tag before the element.
    CloseFirst,
    /// Drop the close tag.
    DeleteClose,
    /// Drop the start tag.
    DeleteOpen,
    /// Nest the element in itself count times.
    NestSame,
    /// Insert count nested unknown elements inside the element.
    NestUnknown,
    /// Insert count nested mc:AlternateContent/mc:Choice pairs inside it.
    NestMarkupCompatibility,
    /// Swap the element with its next sibling.
    SwapNext,
    /// Move the element to the start of its parent.
    MoveFirst,
    /// Move the element to the end of its parent.
    MoveLast,
    /// Remove all attributes.
    StripAttributes,
    /// Rename the element and its close tag.
    Rename,
    /// Replace the content with nothing.
    Emptyize,
    /// Wrap the content in CDATA.
    Cdata,
    /// Comment the element out.
    Comment,
}

const ELEMENT_OPS: [ElementOp; 17] = [
    ElementOp::Delete,
    ElementOp::Duplicate,
    ElementOp::SwapOpenClose,
    ElementOp::CloseFirst,
    ElementOp::DeleteClose,
    ElementOp::DeleteOpen,
    ElementOp::NestSame,
    ElementOp::NestUnknown,
    ElementOp::NestMarkupCompatibility,
    ElementOp::SwapNext,
    ElementOp::MoveFirst,
    ElementOp::MoveLast,
    ElementOp::StripAttributes,
    ElementOp::Rename,
    ElementOp::Emptyize,
    ElementOp::Cdata,
    ElementOp::Comment,
];

/// One mutation of an XML part. target indexes the matching attribute, text
/// node or element of the part, wrapping around.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum XmlOp {
    /// Replace an attribute value with ATTRIBUTE_POOL[variant].
    AttributePool { target: usize, variant: usize },
    /// Keep the byte length but put a multi-byte character at position 0
    /// (start), 1 (second byte) or 2 (end).
    AttributeSameLength { target: usize, position: usize },
    /// Replace one run of equal bytes in the value by length copies.
    AttributeExpand {
        target: usize,
        run: usize,
        length: usize,
    },
    /// Delete an attribute.
    AttributeDelete { target: usize },
    /// Add copies distinct attributes next to the target attribute.
    AttributeFlood { target: usize, copies: usize },
    /// Add an attribute whose name is length bytes long.
    AttributeLongName { target: usize, length: usize },
    /// Apply an element operator.
    Element {
        target: usize,
        op: ElementOp,
        count: usize,
    },
    /// Replace a text node with TEXT_POOL[variant].
    TextPool { target: usize, variant: usize },
    /// Same-length multi-byte replacement of a text node.
    TextSameLength { target: usize, position: usize },
    /// Expand a run inside a text node to length bytes.
    TextExpand {
        target: usize,
        run: usize,
        length: usize,
    },
    /// Point a relationship Target at another part, an alias, an external or
    /// traversal path, or a name length bytes long.
    RelationshipTarget {
        target: usize,
        choice: usize,
        length: usize,
    },
}

/// Whole-part operators.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PartOp {
    /// Remove the part.
    Delete,
    /// Replace the part with zero bytes.
    Empty,
    /// Keep the first quarters/4 of the part (1..=3), or drop the last byte (0).
    Truncate { quarters: usize },
    /// Prepend a UTF-8 byte-order mark.
    Bom,
    /// Re-encode as UTF-16LE with a byte-order mark.
    Utf16,
    /// Add a DOCTYPE with internal entities and reference one.
    Doctype,
    /// Insert a NUL byte.
    Nul { at: usize },
    /// Insert an invalid UTF-8 sequence.
    InvalidUtf8 { at: usize },
    /// Append length spaces.
    Pad { length: usize },
    /// Add a second entry with the same name and half the content.
    DuplicateEntry,
}

/// One mutation of a package.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Mutation {
    /// A whole-part operator on part index part.
    Part { part: usize, op: PartOp },
    /// An XML operator on part index part.
    Xml { part: usize, op: XmlOp },
}

/// Decodes one mutation from the plan for the given parts.
pub fn decode_mutation(plan: &mut Plan<'_>, parts: &[Part], profile: &Profile) -> Mutation {
    let part = plan.below(parts.len());
    let roll = plan.below(100);
    let target = plan.below(1 << 16);
    if roll < 5 {
        let op = match plan.below(10) {
            0 => PartOp::Delete,
            1 => PartOp::Empty,
            2 => PartOp::Truncate {
                quarters: plan.below(4),
            },
            3 => PartOp::Bom,
            4 => PartOp::Utf16,
            5 => PartOp::Doctype,
            6 => PartOp::Nul { at: target },
            7 => PartOp::InvalidUtf8 { at: target },
            8 => PartOp::Pad {
                length: plan.magnitude(profile.max_run),
            },
            _ => PartOp::DuplicateEntry,
        };
        return Mutation::Part { part, op };
    }
    let op = if roll < 45 {
        match plan.below(8) {
            0..=2 => XmlOp::AttributePool {
                target,
                variant: plan.below(ATTRIBUTE_POOL.len()),
            },
            3 => XmlOp::AttributeSameLength {
                target,
                position: plan.below(3),
            },
            4 => XmlOp::AttributeExpand {
                target,
                run: plan.below(8),
                length: plan.magnitude(profile.max_run),
            },
            5 => XmlOp::AttributeDelete { target },
            6 => XmlOp::AttributeFlood {
                target,
                copies: plan.magnitude(profile.max_copies),
            },
            _ => XmlOp::AttributeLongName {
                target,
                length: plan.magnitude(profile.max_run),
            },
        }
    } else if roll < 80 {
        let op = ELEMENT_OPS[plan.below(ELEMENT_OPS.len())];
        let limit = match op {
            ElementOp::NestSame | ElementOp::NestUnknown | ElementOp::NestMarkupCompatibility => {
                profile.max_nest
            }
            _ => profile.max_copies,
        };
        XmlOp::Element {
            target,
            op,
            count: plan.magnitude(limit),
        }
    } else if roll < 93 {
        match plan.below(4) {
            0 | 1 => XmlOp::TextPool {
                target,
                variant: plan.below(TEXT_POOL.len()),
            },
            2 => XmlOp::TextSameLength {
                target,
                position: plan.below(3),
            },
            _ => XmlOp::TextExpand {
                target,
                run: plan.below(8),
                length: plan.magnitude(profile.max_run),
            },
        }
    } else {
        XmlOp::RelationshipTarget {
            target,
            choice: plan.below(12),
            length: plan.magnitude(profile.max_run),
        }
    };
    Mutation::Xml { part, op }
}

/// Applies a mutation in place. Returns false when it did not apply (wrong
/// part kind, no target, or the result would exceed max_part_bytes).
pub fn apply_mutation(parts: &mut Vec<Part>, mutation: Mutation, profile: &Profile) -> bool {
    match mutation {
        Mutation::Part { part, op } => {
            if part >= parts.len() {
                return false;
            }
            apply_part_op(parts, part, op, profile)
        }
        Mutation::Xml { part, op } => {
            if part >= parts.len() || !is_xml_part(&parts[part].name) {
                return false;
            }
            let names: Vec<String> = parts.iter().map(|part| part.name.clone()).collect();
            match apply_xml_op(&parts[part].data, op, profile, &names) {
                Some(data) => {
                    parts[part].data = data;
                    true
                }
                None => false,
            }
        }
    }
}

fn apply_part_op(parts: &mut Vec<Part>, index: usize, op: PartOp, profile: &Profile) -> bool {
    let data = &parts[index].data;
    let replacement = match op {
        PartOp::Delete => {
            parts.remove(index);
            return true;
        }
        PartOp::Empty => Vec::new(),
        PartOp::Truncate { quarters } => {
            let keep = if quarters == 0 {
                data.len().saturating_sub(1)
            } else {
                data.len() * quarters.min(3) / 4
            };
            data[..keep].to_vec()
        }
        PartOp::Bom => [b"\xEF\xBB\xBF".as_slice(), data].concat(),
        PartOp::Utf16 => {
            let text = String::from_utf8_lossy(data);
            let mut encoded = vec![0xFF, 0xFE];
            for unit in text.encode_utf16() {
                encoded.extend_from_slice(&unit.to_le_bytes());
            }
            encoded
        }
        PartOp::Doctype => {
            let Some(declaration_end) = find(data, 0, b"?>") else {
                return false;
            };
            let body = &data[declaration_end + 2..];
            let mut output = data[..declaration_end + 2].to_vec();
            output.extend_from_slice(
                b"<!DOCTYPE x [<!ENTITY e \"eeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeee\"><!ENTITY f \"&e;&e;&e;&e;&e;&e;&e;&e;\">]>",
            );
            let tokens = tokenize(body);
            match texts(body, &tokens).first() {
                Some(&(start, end)) => {
                    output.extend_from_slice(&body[..start]);
                    output.extend_from_slice(b"&f;");
                    output.extend_from_slice(&body[end..]);
                }
                None => output.extend_from_slice(body),
            }
            output
        }
        PartOp::Nul { at } => insert_bytes(data, at, b"\0"),
        PartOp::InvalidUtf8 { at } => insert_bytes(data, at, b"\xFF\xC0\x80"),
        PartOp::Pad { length } => {
            let mut output = data.clone();
            output.resize(data.len().saturating_add(length), b' ');
            output
        }
        PartOp::DuplicateEntry => {
            let duplicate = Part {
                name: parts[index].name.clone(),
                data: data[..data.len() / 2].to_vec(),
            };
            parts.push(duplicate);
            return true;
        }
    };
    if replacement.len() > profile.max_part_bytes {
        return false;
    }
    parts[index].data = replacement;
    true
}

fn insert_bytes(data: &[u8], at: usize, inserted: &[u8]) -> Vec<u8> {
    let at = if data.is_empty() { 0 } else { at % data.len() };
    [&data[..at], inserted, &data[at..]].concat()
}

fn splice(data: &[u8], start: usize, end: usize, replacement: &[u8]) -> Vec<u8> {
    let mut output = Vec::with_capacity(data.len() - (end - start) + replacement.len());
    output.extend_from_slice(&data[..start]);
    output.extend_from_slice(replacement);
    output.extend_from_slice(&data[end..]);
    output
}

fn same_length(value: &[u8], position: usize) -> Vec<u8> {
    for multibyte in MULTIBYTE {
        let multibyte = multibyte.as_bytes();
        if value.len() < multibyte.len() {
            continue;
        }
        let at = match position {
            0 => 0,
            1 => 1.min(value.len() - multibyte.len()),
            _ => value.len() - multibyte.len(),
        };
        return splice(value, at, at + multibyte.len(), multibyte);
    }
    MULTIBYTE[0].as_bytes().to_vec()
}

fn expand_run(value: &[u8], run: usize, length: usize) -> Vec<u8> {
    let mut runs = Vec::new();
    let mut index = 0;
    while index < value.len() {
        let mut end = index + 1;
        while end < value.len() && value[end] == value[index] {
            end += 1;
        }
        runs.push((index, end));
        index = end;
    }
    match runs.get(run % runs.len().max(1)) {
        Some(&(start, end)) => splice(value, start, end, &vec![value[start]; length]),
        None => vec![b'0'; length],
    }
}

/// Applies one XML operator to a part and returns the new bytes, or None when
/// the operator has no target in this part or the result is too large.
pub fn apply_xml_op(
    data: &[u8],
    op: XmlOp,
    profile: &Profile,
    part_names: &[String],
) -> Option<Vec<u8>> {
    let tokens = tokenize(data);
    let output = match op {
        XmlOp::AttributePool { target, variant } => {
            let attribute = pick(&attributes(data, &tokens), target)?;
            let value = ATTRIBUTE_POOL[variant % ATTRIBUTE_POOL.len()].as_bytes();
            splice(data, attribute.value.0, attribute.value.1, value)
        }
        XmlOp::AttributeSameLength { target, position } => {
            let attribute = pick(&attributes(data, &tokens), target)?;
            let value = same_length(&data[attribute.value.0..attribute.value.1], position);
            splice(data, attribute.value.0, attribute.value.1, &value)
        }
        XmlOp::AttributeExpand {
            target,
            run,
            length,
        } => {
            let attribute = pick(&attributes(data, &tokens), target)?;
            let value = expand_run(&data[attribute.value.0..attribute.value.1], run, length);
            splice(data, attribute.value.0, attribute.value.1, &value)
        }
        XmlOp::AttributeDelete { target } => {
            let attribute = pick(&attributes(data, &tokens), target)?;
            splice(data, attribute.whole.0, attribute.whole.1, b"")
        }
        XmlOp::AttributeFlood { target, copies } => {
            let attribute = pick(&attributes(data, &tokens), target)?;
            let value = &data[attribute.value.0..attribute.value.1];
            let mut flood = Vec::new();
            for index in 0..copies {
                flood.extend_from_slice(format!(" x{index}=\"").as_bytes());
                flood.extend_from_slice(value);
                flood.push(b'"');
                if flood.len() > profile.max_part_bytes {
                    return None;
                }
            }
            splice(data, attribute.whole.1, attribute.whole.1, &flood)
        }
        XmlOp::AttributeLongName { target, length } => {
            let attribute = pick(&attributes(data, &tokens), target)?;
            let mut inserted = vec![b' '];
            inserted.extend(std::iter::repeat_n(b'a', length));
            inserted.extend_from_slice(b"=\"1\"");
            splice(data, attribute.whole.1, attribute.whole.1, &inserted)
        }
        XmlOp::TextPool { target, variant } => {
            let (start, end) = pick(&texts(data, &tokens), target)?;
            splice(
                data,
                start,
                end,
                TEXT_POOL[variant % TEXT_POOL.len()].as_bytes(),
            )
        }
        XmlOp::TextSameLength { target, position } => {
            let (start, end) = pick(&texts(data, &tokens), target)?;
            splice(data, start, end, &same_length(&data[start..end], position))
        }
        XmlOp::TextExpand {
            target,
            run,
            length,
        } => {
            let (start, end) = pick(&texts(data, &tokens), target)?;
            splice(
                data,
                start,
                end,
                &expand_run(&data[start..end], run, length),
            )
        }
        XmlOp::RelationshipTarget {
            target,
            choice,
            length,
        } => {
            let targets: Vec<Attribute> = attributes(data, &tokens)
                .into_iter()
                .filter(|attribute| &data[attribute.name.0..attribute.name.1] == b"Target")
                .collect();
            let attribute = pick(&targets, target)?;
            let value = relationship_target(data, &targets, part_names, target, choice, length);
            splice(data, attribute.value.0, attribute.value.1, &value)
        }
        XmlOp::Element { target, op, count } => {
            let found = elements(data, &tokens);
            if found.is_empty() {
                return None;
            }
            let document = Document {
                data,
                tokens: &tokens,
                elements: &found,
            };
            apply_element_op(&document, target % found.len(), op, count, profile)?
        }
    };
    (output.len() <= profile.max_part_bytes).then_some(output)
}

fn pick<T: Copy>(items: &[T], target: usize) -> Option<T> {
    if items.is_empty() {
        None
    } else {
        Some(items[target % items.len()])
    }
}

fn relationship_target(
    data: &[u8],
    targets: &[Attribute],
    part_names: &[String],
    target: usize,
    choice: usize,
    length: usize,
) -> Vec<u8> {
    let other_part = || {
        if part_names.is_empty() {
            String::new()
        } else {
            part_names[target % part_names.len()].clone()
        }
    };
    match choice {
        0 => format!("/{}", other_part()).into_bytes(),
        1 => format!("../{}", other_part()).into_bytes(),
        2 => {
            // Alias: reuse another relationship's target from the same part.
            let alias = targets[(target + 1) % targets.len()];
            data[alias.value.0..alias.value.1].to_vec()
        }
        3 => b"https://example.invalid/payload".to_vec(),
        4 => Vec::new(),
        5 => b"/".to_vec(),
        6 => b"../../../../../../etc/passwd".to_vec(),
        7 => b"worksheets/%2e%2e/sheet1.xml".to_vec(),
        8 => b"worksheets\\sheet1.xml".to_vec(),
        9 => b"/xl/worksheets/SHEET1.XML".to_vec(),
        10 => "worksheets/sh\u{e9}et1.xml".as_bytes().to_vec(),
        _ => {
            let mut long = b"../".to_vec();
            long.extend(std::iter::repeat_n(b'a', length));
            long.extend_from_slice(b".xml");
            long
        }
    }
}

struct Document<'a> {
    data: &'a [u8],
    tokens: &'a [Token],
    elements: &'a [Element],
}

fn apply_element_op(
    document: &Document<'_>,
    element_index: usize,
    op: ElementOp,
    count: usize,
    profile: &Profile,
) -> Option<Vec<u8>> {
    let (data, tokens, found) = (document.data, document.tokens, document.elements);
    let element = found[element_index];
    let open = tokens[element.open];
    let close = tokens[element.close];
    let empty = element.open == element.close;
    let name = &data[open.name.0..open.name.1];
    let open_text = &data[open.start..open.end];
    let whole = &data[open.start..close.end];
    let inner: &[u8] = if empty {
        b""
    } else {
        &data[open.end..close.start]
    };
    let close_text: Vec<u8> = if empty {
        [b"</".as_slice(), name, b">"].concat()
    } else {
        data[close.start..close.end].to_vec()
    };
    let open_as_start: Vec<u8> = if empty && open_text.ends_with(b"/>") {
        [&open_text[..open_text.len() - 2], b">".as_slice()].concat()
    } else {
        open_text.to_vec()
    };
    let budget = profile.max_part_bytes;
    let replace = |replacement: &[u8]| splice(data, open.start, close.end, replacement);
    let repeated = |unit: &[u8], times: usize| -> Option<Vec<u8>> {
        if unit.len().saturating_mul(times) > budget {
            return None;
        }
        Some(unit.repeat(times))
    };
    let output = match op {
        ElementOp::Delete => replace(b""),
        ElementOp::Duplicate => replace(&repeated(whole, count.max(2))?),
        ElementOp::SwapOpenClose => {
            replace(&[close_text.as_slice(), inner, &open_as_start].concat())
        }
        ElementOp::CloseFirst => replace(&[close_text.as_slice(), whole].concat()),
        ElementOp::DeleteClose => replace(&[open_as_start.as_slice(), inner].concat()),
        ElementOp::DeleteOpen => replace(&[inner, close_text.as_slice()].concat()),
        ElementOp::NestSame => {
            let opens = repeated(&open_as_start, count)?;
            let closes = repeated(&close_text, count)?;
            replace(&[opens.as_slice(), inner, &closes].concat())
        }
        ElementOp::NestUnknown | ElementOp::NestMarkupCompatibility => {
            let (unit_open, unit_close): (&[u8], &[u8]) = if op == ElementOp::NestUnknown {
                (b"<x>", b"</x>")
            } else {
                (
                    b"<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"x\">",
                    b"</mc:Choice></mc:AlternateContent>",
                )
            };
            let opens = repeated(unit_open, count)?;
            let closes = repeated(unit_close, count)?;
            replace(
                &[
                    open_as_start.as_slice(),
                    &opens,
                    &closes,
                    inner,
                    &close_text,
                ]
                .concat(),
            )
        }
        ElementOp::SwapNext => {
            let sibling = found.iter().skip(element_index + 1).find(|candidate| {
                candidate.parent == element.parent && tokens[candidate.open].start >= close.end
            })?;
            let sibling_start = tokens[sibling.open].start;
            let sibling_end = tokens[sibling.close].end;
            [
                &data[..open.start],
                &data[sibling_start..sibling_end],
                &data[close.end..sibling_start],
                whole,
                &data[sibling_end..],
            ]
            .concat()
        }
        ElementOp::MoveFirst | ElementOp::MoveLast => {
            let parent = found[element.parent?];
            if parent.open == parent.close {
                return None;
            }
            let without = splice(data, open.start, close.end, b"");
            let at = if op == ElementOp::MoveFirst {
                tokens[parent.open].end
            } else {
                tokens[parent.close].start.checked_sub(whole.len())?
            };
            if at > without.len() {
                return None;
            }
            splice(&without, at, at, whole)
        }
        ElementOp::StripAttributes => {
            let bare: Vec<u8> = if empty {
                [b"<".as_slice(), name, b"/>"].concat()
            } else {
                [b"<".as_slice(), name, b">", inner, &close_text].concat()
            };
            replace(&bare)
        }
        ElementOp::Rename => {
            let mut renamed = b"q".to_vec();
            renamed.extend(name.iter().filter(|&&byte| byte != b':'));
            let new_open = [b"<".as_slice(), &renamed, &open_text[1 + name.len()..]].concat();
            if empty {
                replace(&new_open)
            } else {
                replace(&[new_open.as_slice(), inner, b"</", &renamed, b">"].concat())
            }
        }
        ElementOp::Emptyize => {
            let mut emptied = open_as_start.clone();
            emptied.pop();
            emptied.extend_from_slice(b"/>");
            replace(&emptied)
        }
        ElementOp::Cdata => {
            if empty {
                return None;
            }
            let cleaned: Vec<u8> = inner.iter().copied().filter(|&byte| byte != b']').collect();
            replace(&[open_text, b"<![CDATA[", &cleaned, b"]]>", &close_text].concat())
        }
        ElementOp::Comment => {
            let mut cleaned = Vec::with_capacity(whole.len());
            for (index, &byte) in whole.iter().enumerate() {
                cleaned.push(byte);
                if byte == b'-' && whole.get(index + 1) == Some(&b'-') {
                    cleaned.push(b' ');
                }
            }
            replace(&[b"<!--".as_slice(), &cleaned, b"-->"].concat())
        }
    };
    Some(output)
}

/// Builds the mutated parts selected by a plan: one seed, then zero to four
/// mutations. Returns the parts and how many mutations applied.
pub fn mutate_parts(plan: &mut Plan<'_>, profile: &Profile) -> (Vec<Part>, usize) {
    let mut parts = seed_parts(plan.below(SEED_COUNT)).to_vec();
    let count = plan.below(5);
    let mut applied = 0;
    for _ in 0..count {
        let mutation = decode_mutation(plan, &parts, profile);
        if apply_mutation(&mut parts, mutation, profile) {
            applied += 1;
        }
    }
    (parts, applied)
}

// ---------------------------------------------------------------------------
// Package API driver

const ZIP_MAGIC: &[u8] = b"PK\x03\x04";
const MAX_DRIVEN_SHEETS: usize = 4;
const MAX_CELL_PROBES: usize = 48;
const STREAM_BATCH: usize = 256;
const MAX_STREAM_BATCHES: usize = 4_096;

/// Number of mutator steps the driver knows; isolated mode runs one of them.
pub const MUTATOR_COUNT: usize = 40;

fn run_package(data: &[u8], profile: &Profile, trace: &mut Trace) {
    if data.starts_with(ZIP_MAGIC) {
        // A literal package (for example a minimized crasher): drive it in
        // every read mode with benign arguments.
        for mode in 0..4 {
            let mut plan = Plan::new(&[]);
            drive_package(data, mode, None, &mut plan, profile, trace);
        }
        return;
    }
    let mut plan = Plan::new(data);
    let (parts, _) = mutate_parts(&mut plan, profile);
    let package = build_zip(&parts);
    let mode = plan.below(4);
    let isolated = (plan.below(6) == 5).then(|| plan.below(MUTATOR_COUNT));
    drive_package(&package, mode, isolated, &mut plan, profile, trace);
}

fn open_options(mode: usize) -> OpenOptions {
    match mode {
        0 => OpenOptions::new(),
        1 => OpenOptions::new().read_mode(ReadMode::Eager),
        2 => OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad),
        _ => OpenOptions::new()
            .read_mode(ReadMode::Stream)
            .sheet_rows(3)
            .sheets(vec!["Sheet1".to_string(), "Data".to_string()]),
    }
}

/// Opens a package in the given mode (0 lazy, 1 eager, 2 eager with eager
/// auxiliary parts, 3 stream mode with row and sheet filters), then reads,
/// edits, saves and reopens it. isolated runs only that mutator step.
pub fn drive_package(
    package: &[u8],
    mode: usize,
    isolated: Option<usize>,
    plan: &mut Plan<'_>,
    profile: &Profile,
    trace: &mut Trace,
) {
    let options = open_options(mode);
    let Ok(mut wb) = call!(
        trace,
        "open_from_buffer_with_options",
        Workbook::open_from_buffer_with_options(package, &options)
    ) else {
        return;
    };
    if mode == 0 {
        let _ = call!(
            trace,
            "open_from_buffer",
            Workbook::open_from_buffer(package)
        );
    }

    // Untouched save first: exercises the raw passthrough of unparsed parts.
    if let Ok(saved) = call!(trace, "save_to_buffer", wb.save_to_buffer()) {
        if let Ok(reopened) = Workbook::open_from_buffer(&saved) {
            for sheet in sheet_list(&reopened) {
                let _ = call!(trace, "get_rows", reopened.get_rows(&sheet));
            }
        }
    }

    read_workbook(&mut wb, trace);
    for sheet in sheet_list(&wb) {
        read_sheet(&mut wb, &sheet, trace);
    }

    let sheet = sheet_list(&wb).into_iter().next().unwrap_or_default();
    match isolated {
        Some(step) => mutate_step(&mut wb, &sheet, step, plan, profile, trace),
        None => {
            for step in 0..MUTATOR_COUNT {
                mutate_step(&mut wb, &sheet, step, plan, profile, trace);
            }
        }
    }
    let _ = call!(
        trace,
        "save_to_buffer_with_limits",
        wb.save_to_buffer_with_limits(sheetkit_core::save::SaveLimits::default())
    );
    let Ok(saved) = call!(trace, "save_to_buffer", wb.save_to_buffer()) else {
        return;
    };
    drop(wb);

    // Reopen SheetKit's own output eagerly: hostile content that survived a
    // save must still parse.
    let Ok(mut reopened) = Workbook::open_from_buffer_with_options(&saved, &open_options(2)) else {
        return;
    };
    read_workbook(&mut reopened, trace);
    for sheet in sheet_list(&reopened) {
        read_sheet(&mut reopened, &sheet, trace);
    }
    let _ = call!(trace, "save_to_buffer", reopened.save_to_buffer());
}

fn sheet_list(wb: &Workbook) -> Vec<String> {
    wb.sheet_names()
        .into_iter()
        .take(MAX_DRIVEN_SHEETS)
        .map(str::to_string)
        .collect()
}

fn cell_name(column: u32, row: u32) -> String {
    sheetkit_core::utils::cell_ref::coordinates_to_cell_name(column, row)
        .unwrap_or_else(|_| "A1".to_string())
}

fn drain_reader<R: std::io::BufRead>(
    reader: &mut sheetkit_core::stream_reader::SheetStreamReader<'_, R>,
) -> sheetkit_core::error::Result<usize> {
    let mut rows = 0;
    for _ in 0..MAX_STREAM_BATCHES {
        let batch = reader.next_batch(STREAM_BATCH)?;
        if batch.is_empty() {
            break;
        }
        rows += batch.len();
    }
    Ok(rows)
}

fn read_workbook(wb: &mut Workbook, trace: &mut Trace) {
    use sheetkit_core::formula::FormulaLimits;

    let _ = touch!(trace, "sheet_names", wb.sheet_names().len());
    let _ = touch!(trace, "get_active_sheet", wb.get_active_sheet().len());
    let _ = touch!(trace, "format", wb.format());
    let _ = touch!(trace, "date_system", wb.date_system());
    let _ = touch!(trace, "get_pivot_tables", wb.get_pivot_tables());
    let _ = touch!(trace, "get_doc_props", wb.get_doc_props());
    #[cfg(feature = "encryption")]
    let _ = touch!(trace, "encryption_type", wb.encryption_type());
    let _ = touch!(trace, "get_app_props", wb.get_app_props());
    let _ = touch!(
        trace,
        "get_custom_property",
        wb.get_custom_property("Project")
    );
    let names = touch!(trace, "get_all_defined_names", wb.get_all_defined_names());
    for name in names.iter().take(8) {
        let _ = call!(
            trace,
            "get_defined_name",
            wb.get_defined_name(&name.name, None)
        );
    }
    let _ = touch!(trace, "get_persons", wb.get_persons());
    for index in 0..14 {
        for tint in [None, Some(0.5), Some(-0.5), Some(1.0)] {
            let _ = touch!(trace, "get_theme_color", wb.get_theme_color(index, tint));
        }
    }
    let _ = touch!(
        trace,
        "get_vba_project",
        wb.get_vba_project().map(<[u8]>::len)
    );
    let _ = call!(trace, "get_vba_modules", wb.get_vba_modules());
    let _ = call!(
        trace,
        "get_vba_modules_with_limits",
        wb.get_vba_modules_with_limits(sheetkit_core::vba::VbaLimits::default())
    );
    let _ = touch!(trace, "is_workbook_protected", wb.is_workbook_protected());
    let _ = touch!(
        trace,
        "transfer_date_style_lookup",
        wb.transfer_date_style_lookup()
    );
    let _ = touch!(trace, "sst_ref", wb.sst_ref().len());
    if let Some(sheet) = sheet_list(wb).into_iter().next() {
        for formula in [
            "SUM(A1:Z100)",
            "TEXT(1234.5,\"#,##0.00\")",
            "VLOOKUP(\"alpha\",A1:C10,3,FALSE)",
            "COUNTIF(A1:A100,\"*a*\")",
            "SalesRange",
        ] {
            let _ = call!(
                trace,
                "evaluate_formula",
                wb.evaluate_formula(&sheet, formula)
            );
        }
        let _ = call!(
            trace,
            "evaluate_formula_with_limits",
            wb.evaluate_formula_with_limits(&sheet, "SUM(C:C)", FormulaLimits::secure_default())
        );
        let _ = call!(
            trace,
            "evaluate_formula_array",
            wb.evaluate_formula_array(&sheet, "SORT(A1:C10*{1,2,3})")
        );
        let _ = call!(
            trace,
            "evaluate_formula_array_with_limits",
            wb.evaluate_formula_array_with_limits(
                &sheet,
                "SORT(A1:C10*{1,2,3})",
                FormulaLimits::secure_default()
            )
        );
    }
    let _ = call!(trace, "calculate_all", wb.calculate_all());
    let _ = call!(
        trace,
        "calculate_all_with_limits",
        wb.calculate_all_with_limits(FormulaLimits::secure_default())
    );
}

fn read_sheet(wb: &mut Workbook, sheet: &str, trace: &mut Trace) {
    use sheetkit_core::traversal::TraversalLimits;

    let rows = call!(trace, "get_rows", wb.get_rows(sheet)).unwrap_or_default();
    let _ = call!(
        trace,
        "get_rows_with_limits",
        wb.get_rows_with_limits(sheet, TraversalLimits::default())
    );
    let _ = call!(trace, "get_cols", wb.get_cols(sheet));
    let _ = call!(
        trace,
        "get_cols_with_limits",
        wb.get_cols_with_limits(sheet, TraversalLimits::default())
    );
    let _ = call!(trace, "get_occupied_cells", wb.get_occupied_cells(sheet));
    let _ = call!(
        trace,
        "serialize_csv",
        sheetkit_core::output::serialize_csv(&rows)
    );
    let mut probes = vec!["A1".to_string(), "XFD1048576".to_string()];
    for (row, cells) in &rows {
        for (column, _) in cells {
            if probes.len() >= MAX_CELL_PROBES {
                break;
            }
            probes.push(cell_name(*column, *row));
        }
    }
    for cell in &probes {
        let _ = call!(trace, "get_cell_value", wb.get_cell_value(sheet, cell));
        let _ = call!(
            trace,
            "get_cell_formatted_value",
            wb.get_cell_formatted_value(sheet, cell)
        );
        let _ = call!(trace, "get_cell_style", wb.get_cell_style(sheet, cell));
        let _ = call!(
            trace,
            "get_cell_rich_text",
            wb.get_cell_rich_text(sheet, cell)
        );
        let _ = call!(
            trace,
            "get_cell_hyperlink",
            wb.get_cell_hyperlink(sheet, cell)
        );
        let _ = call!(trace, "get_pictures", wb.get_pictures(sheet, cell));
    }
    let _ = call!(
        trace,
        "get_cell_value_with_limits",
        wb.get_cell_value_with_limits(sheet, "A1", TraversalLimits::default())
    );
    let _ = call!(trace, "get_merge_cells", wb.get_merge_cells(sheet));
    if let Ok(mut reader) = call!(trace, "open_sheet_reader", wb.open_sheet_reader(sheet)) {
        let _ = drain_reader(&mut reader);
    }
    if let Ok(mut reader) = call!(
        trace,
        "open_sheet_reader_owned",
        wb.open_sheet_reader_owned(sheet)
    ) {
        for _ in 0..MAX_STREAM_BATCHES {
            match reader.next_batch(STREAM_BATCH) {
                Ok(batch) if !batch.is_empty() => {}
                _ => break,
            }
        }
    }
    if let Ok(worksheet) = call!(trace, "worksheet_xml_ref", wb.worksheet_xml_ref(sheet)) {
        let sst = wb.sst_ref();
        if let Ok(buffer) = call!(
            trace,
            "sheet_to_raw_buffer",
            sheetkit_core::raw_transfer::sheet_to_raw_buffer(worksheet, sst)
        ) {
            let _ = call!(
                trace,
                "raw_buffer_to_cells",
                sheetkit_core::raw_transfer_write::raw_buffer_to_cells(&buffer)
            );
        }
        let _ = call!(
            trace,
            "sheet_to_raw_buffer_v2",
            sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2(worksheet, sst)
        );
        if let Ok(buffer) = call!(
            trace,
            "sheet_to_raw_buffer_v2_with_string_references",
            sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2_with_options(
                worksheet,
                sst,
                sheetkit_core::traversal::TraversalOptions::default().with_string_references(true),
            )
        ) {
            let _ = call!(
                trace,
                "raw_buffer_v2_with_string_references_to_cells",
                sheetkit_core::raw_transfer_write::raw_buffer_to_cells(&buffer)
            );
        }
    }
    let _ = call!(trace, "get_comments", wb.get_comments(sheet));
    let _ = call!(
        trace,
        "get_threaded_comments",
        wb.get_threaded_comments(sheet)
    );
    let _ = call!(
        trace,
        "get_threaded_comments_by_cell",
        wb.get_threaded_comments_by_cell(sheet, "B1")
    );
    let _ = call!(trace, "get_tables", wb.get_tables(sheet));
    let _ = call!(trace, "get_slicers", wb.get_slicers(sheet));
    let _ = call!(trace, "get_sparklines", wb.get_sparklines(sheet));
    let _ = call!(
        trace,
        "get_data_validations",
        wb.get_data_validations(sheet)
    );
    let _ = call!(
        trace,
        "get_conditional_formats",
        wb.get_conditional_formats(sheet)
    );
    if let Ok(cells) = call!(trace, "get_picture_cells", wb.get_picture_cells(sheet)) {
        for cell in cells.iter().take(8) {
            let _ = call!(trace, "get_pictures", wb.get_pictures(sheet, cell));
        }
    }
    let _ = call!(trace, "get_form_controls", wb.get_form_controls(sheet));
    let _ = call!(trace, "get_header_footer", wb.get_header_footer(sheet));
    let _ = call!(
        trace,
        "get_sheet_view_options",
        wb.get_sheet_view_options(sheet)
    );
    let _ = call!(
        trace,
        "get_sheet_visibility",
        wb.get_sheet_visibility(sheet)
    );
    let _ = call!(trace, "get_panes", wb.get_panes(sheet));
    let _ = call!(trace, "get_page_margins", wb.get_page_margins(sheet));
    let _ = call!(trace, "get_orientation", wb.get_orientation(sheet));
    let _ = call!(trace, "get_paper_size", wb.get_paper_size(sheet));
    let _ = call!(
        trace,
        "get_page_setup_details",
        wb.get_page_setup_details(sheet)
    );
    let _ = call!(trace, "get_print_options", wb.get_print_options(sheet));
    let _ = call!(trace, "get_page_breaks", wb.get_page_breaks(sheet));
    let _ = call!(trace, "is_sheet_protected", wb.is_sheet_protected(sheet));
    for row in [1, 3, 1_048_576] {
        let _ = call!(trace, "get_row_height", wb.get_row_height(sheet, row));
        let _ = call!(trace, "get_row_visible", wb.get_row_visible(sheet, row));
        let _ = call!(
            trace,
            "get_row_outline_level",
            wb.get_row_outline_level(sheet, row)
        );
        let _ = call!(trace, "get_row_style", wb.get_row_style(sheet, row));
    }
    for column in ["A", "XFD"] {
        let _ = call!(trace, "get_col_width", wb.get_col_width(sheet, column));
        let _ = call!(trace, "get_col_visible", wb.get_col_visible(sheet, column));
        let _ = call!(
            trace,
            "get_col_outline_level",
            wb.get_col_outline_level(sheet, column)
        );
        let _ = call!(trace, "get_col_style", wb.get_col_style(sheet, column));
    }
    let _ = touch!(trace, "get_sheet_index", wb.get_sheet_index(sheet));
    let options = sheetkit_core::render::RenderOptions {
        sheet_name: sheet.to_string(),
        ..Default::default()
    };
    let _ = call!(trace, "render_to_svg", wb.render_to_svg(&options));
    let ranged = sheetkit_core::render::RenderOptions {
        sheet_name: sheet.to_string(),
        range: Some("A1:Z50".to_string()),
        show_headers: true,
        ..Default::default()
    };
    let _ = call!(
        trace,
        "render_to_svg_with_limits",
        wb.render_to_svg_with_limits(&ranged, TraversalLimits::default())
    );
}

const ROW_CHOICES: [u32; 8] = [2, 1, 3, 5, 1_048_576, 1_048_577, 0, 100];
const COUNT_CHOICES: [u32; 6] = [1, 2, 3, 100, 16_384, 0];
const COLUMN_CHOICES: [&str; 6] = ["B", "A", "C", "XFD", "XFE", ""];

fn text_argument(plan: &mut Plan<'_>, profile: &Profile) -> String {
    match plan.below(8) {
        0..=3 => "value".to_string(),
        4 => "caf\u{e9} \u{1F600}".to_string(),
        5 => String::new(),
        6 => "x".repeat(plan.magnitude(profile.max_run)),
        _ => "<&\"'>".to_string(),
    }
}

/// Writes formulas of the grammar in "fuzz_formula.rs" to the sheet and calculates
/// them, on their own and with the workbook.
fn write_random_formulas(wb: &mut Workbook, sheet: &str, plan: &mut Plan<'_>, trace: &mut Trace) {
    use sheetkit_core::formula::FormulaLimits;

    let limits = FormulaLimits {
        operation_range_cells: 1 << 20,
        operation_evaluation_steps: 1 << 20,
        operation_output_bytes: 1 << 24,
        ..FormulaLimits::secure_default()
    };
    for cell in ["W1", "W2", "W3"] {
        let is_local = plan.flag();
        let mut below = |bound: usize| plan.below(bound);
        let formula = fuzz_formula::Formulas::new(&mut below, 40, is_local).expression(4);
        let _ = call!(
            trace,
            "evaluate_formula_with_limits",
            wb.evaluate_formula_with_limits(sheet, &formula, limits)
        );
        let _ = call!(
            trace,
            "evaluate_formula_array_with_limits",
            wb.evaluate_formula_array_with_limits(sheet, &formula, limits)
        );
        let _ = call!(
            trace,
            "set_cell_formula",
            wb.set_cell_formula(sheet, cell, &formula)
        );
    }
    let _ = call!(
        trace,
        "calculate_all_with_limits",
        wb.calculate_all_with_limits(limits)
    );
}

/// Runs mutator step on sheet. Steps beyond MUTATOR_COUNT do nothing.
fn mutate_step(
    wb: &mut Workbook,
    sheet: &str,
    step: usize,
    plan: &mut Plan<'_>,
    profile: &Profile,
    trace: &mut Trace,
) {
    use sheetkit_core::comment::CommentConfig;
    use sheetkit_core::conditional::{ConditionalFormatRule, ConditionalFormatType};
    use sheetkit_core::formula::FormulaLimits;
    use sheetkit_core::hyperlink::HyperlinkType;
    use sheetkit_core::style::{NumFmtStyle, Style};
    use sheetkit_core::table::{TableColumn, TableConfig};
    use sheetkit_core::threaded_comment::{PersonInput, ThreadedCommentInput};
    use sheetkit_core::validation::DataValidationConfig;

    let row = ROW_CHOICES[plan.below(ROW_CHOICES.len())];
    let count = COUNT_CHOICES[plan.below(COUNT_CHOICES.len())];
    let column = COLUMN_CHOICES[plan.below(COLUMN_CHOICES.len())];
    let text = text_argument(plan, profile);
    match step {
        0 => {
            let _ = call!(trace, "insert_rows", wb.insert_rows(sheet, row, count));
        }
        1 => {
            let _ = call!(trace, "insert_cols", wb.insert_cols(sheet, column, count));
        }
        2 => {
            let _ = call!(trace, "remove_row", wb.remove_row(sheet, row));
            let _ = call!(trace, "remove_rows", wb.remove_rows(sheet, row, count));
        }
        3 => {
            let _ = call!(trace, "remove_col", wb.remove_col(sheet, column));
            let _ = call!(trace, "remove_cols", wb.remove_cols(sheet, column, count));
        }
        4 => {
            let _ = call!(trace, "duplicate_row", wb.duplicate_row(sheet, row));
        }
        5 => {
            if call!(trace, "copy_sheet", wb.copy_sheet(sheet, "FuzzCopy")).is_ok() {
                read_sheet(wb, "FuzzCopy", trace);
            }
        }
        6 => {
            let _ = call!(
                trace,
                "set_sheet_name",
                wb.set_sheet_name("FuzzCopy", "FuzzRenamed")
            );
        }
        7 => {
            let _ = call!(trace, "delete_sheet", wb.delete_sheet("FuzzRenamed"));
        }
        8 => {
            let _ = call!(trace, "new_sheet", wb.new_sheet("FuzzNew"));
        }
        9 => {
            let _ = call!(trace, "set_active_sheet", wb.set_active_sheet(sheet));
        }
        10 => {
            let _ = call!(
                trace,
                "set_cell_value",
                wb.set_cell_value(sheet, "A1", CellValue::String(text.clone()))
            );
            let _ = call!(
                trace,
                "set_cell_values",
                wb.set_cell_values(
                    sheet,
                    vec![
                        ("B2".to_string(), CellValue::Number(f64::MAX)),
                        ("C3".to_string(), CellValue::Bool(false)),
                    ]
                )
            );
            let _ = call!(
                trace,
                "set_row_values",
                wb.set_row_values(
                    sheet,
                    row,
                    1,
                    vec![CellValue::Number(1.0), CellValue::Empty]
                )
            );
            let _ = call!(
                trace,
                "set_sheet_data",
                wb.set_sheet_data(
                    sheet,
                    vec![vec![
                        CellValue::String(text.clone()),
                        CellValue::Number(-0.0)
                    ]],
                    row,
                    1
                )
            );
        }
        11 => {
            let _ = call!(
                trace,
                "set_cell_formula",
                wb.set_cell_formula(sheet, "Z1", "SUM(A1:C10)&TEXT(1,\"0.0\")")
            );
            let _ = call!(
                trace,
                "set_cell_formula_with_limits",
                wb.set_cell_formula_with_limits(
                    sheet,
                    "Z2",
                    "Z1&\"x\"",
                    FormulaLimits::secure_default()
                )
            );
            let _ = call!(
                trace,
                "fill_formula",
                wb.fill_formula(sheet, "Y1:Y20", "A1*2")
            );
            let _ = call!(
                trace,
                "fill_formula_with_limits",
                wb.fill_formula_with_limits(
                    sheet,
                    "X1:X4",
                    "B1+1",
                    FormulaLimits::secure_default()
                )
            );
            write_random_formulas(wb, sheet, plan, trace);
        }
        12 => {
            let code = SEED_FORMATS[plan.below(SEED_FORMATS.len())].to_string();
            if let Ok(style) = call!(
                trace,
                "add_style",
                wb.add_style(&Style {
                    num_fmt: Some(NumFmtStyle::Custom(code)),
                    ..Style::default()
                })
            ) {
                let _ = call!(
                    trace,
                    "set_cell_style",
                    wb.set_cell_style(sheet, "A2", style)
                );
                let _ = call!(trace, "set_row_style", wb.set_row_style(sheet, row, style));
                let _ = call!(
                    trace,
                    "set_col_style",
                    wb.set_col_style(sheet, column, style)
                );
            }
        }
        13 => {
            let _ = call!(trace, "merge_cells", wb.merge_cells(sheet, "D10", "E12"));
            let _ = call!(trace, "unmerge_cell", wb.unmerge_cell(sheet, "I1:J2"));
        }
        14 => {
            let run = sheetkit_core::rich_text::RichTextRun {
                text: text.clone(),
                font: Some("Arial".to_string()),
                size: Some(11.0),
                bold: true,
                italic: false,
                color: Some("#FF0000".to_string()),
            };
            let _ = call!(
                trace,
                "set_cell_rich_text",
                wb.set_cell_rich_text(sheet, "A4", vec![run])
            );
        }
        15 => {
            let rows = [(
                1,
                vec![
                    (1, CellValue::String(text.clone())),
                    (3, CellValue::Number(2.0)),
                ],
            )];
            if let Ok(buffer) = sheetkit_core::raw_transfer_write::cells_to_raw_buffer(&rows) {
                let _ = call!(
                    trace,
                    "set_sheet_data_buffer",
                    wb.set_sheet_data_buffer(sheet, &buffer, "A1")
                );
                if let Ok(transfer) =
                    sheetkit_core::raw_transfer_write::raw_buffer_to_validated_cell_transfer(
                        &buffer,
                        row.max(1),
                        1,
                    )
                {
                    let _ = call!(
                        trace,
                        "set_validated_cell_transfer",
                        wb.set_validated_cell_transfer(sheet, transfer)
                    );
                }
            }
        }
        16 => {
            let config = sheetkit_core::chart::ChartConfig {
                chart_type: sheetkit_core::chart::ChartType::Line,
                title: Some(text.clone()),
                series: vec![sheetkit_core::chart::ChartSeries {
                    name: "S".to_string(),
                    categories: format!("'{sheet}'!$A$2:$A$5"),
                    values: format!("'{sheet}'!$C$2:$C$5"),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: true,
                view_3d: None,
            };
            let _ = call!(
                trace,
                "add_chart",
                wb.add_chart(sheet, "W1", "AB10", &config)
            );
        }
        17 => {
            let config = sheetkit_core::image::ImageConfig {
                data: PNG_1X1.to_vec(),
                format: sheetkit_core::image::ImageFormat::Png,
                from_cell: "W12".to_string(),
                width_px: 8,
                height_px: 8,
            };
            let _ = call!(trace, "add_image", wb.add_image(sheet, &config));
        }
        18 => {
            let config = sheetkit_core::shape::ShapeConfig {
                shape_type: sheetkit_core::shape::ShapeType::Ellipse,
                from_cell: "W20".to_string(),
                to_cell: "Z24".to_string(),
                text: Some(text.clone()),
                fill_color: None,
                line_color: Some("2F528F".to_string()),
                line_width: None,
            };
            let _ = call!(trace, "add_shape", wb.add_shape(sheet, &config));
        }
        19 => {
            let table_name = wb
                .get_tables(sheet)
                .ok()
                .and_then(|tables| tables.first().map(|table| table.name.clone()))
                .unwrap_or_else(|| "Table1".to_string());
            let config = sheetkit_core::slicer::SlicerConfig {
                name: "FuzzSlicer".to_string(),
                cell: "AD1".to_string(),
                table_name,
                column_name: "Region".to_string(),
                caption: Some(text.clone()),
                style: None,
                width: None,
                height: None,
                show_caption: Some(true),
                column_count: Some(1),
            };
            let _ = call!(trace, "add_slicer", wb.add_slicer(sheet, &config));
        }
        20 => {
            let _ = call!(
                trace,
                "delete_slicer",
                wb.delete_slicer(sheet, "RegionSlicer")
            );
            let _ = call!(trace, "delete_chart", wb.delete_chart(sheet, "P10"));
            let _ = call!(trace, "delete_picture", wb.delete_picture(sheet, "P1"));
        }
        21 => {
            let config = CommentConfig {
                cell: "C3".to_string(),
                author: text.clone(),
                text: text.clone(),
            };
            let _ = call!(trace, "add_comment", wb.add_comment(sheet, &config));
            let _ = call!(trace, "remove_comment", wb.remove_comment(sheet, "A1"));
        }
        22 => {
            let _ = touch!(
                trace,
                "add_person",
                wb.add_person(&PersonInput {
                    display_name: text.clone(),
                    user_id: None,
                    provider_id: None,
                })
            );
            let _ = touch!(
                trace,
                "try_add_person",
                wb.try_add_person(&PersonInput {
                    display_name: "Fuzz person".to_string(),
                    user_id: Some(text.clone()),
                    provider_id: None,
                })
            );
            let input = ThreadedCommentInput {
                author: "Fuzz".to_string(),
                text: text.clone(),
                parent_id: None,
            };
            if let Ok(id) = call!(
                trace,
                "add_threaded_comment",
                wb.add_threaded_comment(sheet, "C4", &input)
            ) {
                let _ = call!(
                    trace,
                    "resolve_threaded_comment",
                    wb.resolve_threaded_comment(sheet, &id, true)
                );
                let _ = call!(
                    trace,
                    "delete_threaded_comment",
                    wb.delete_threaded_comment(sheet, &id)
                );
            }
        }
        23 => {
            let config = TableConfig {
                name: "FuzzTable".to_string(),
                display_name: "FuzzTable".to_string(),
                range: "AF1:AG3".to_string(),
                columns: vec![
                    TableColumn {
                        name: "One".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    TableColumn {
                        name: "Two".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..TableConfig::default()
            };
            let _ = call!(trace, "add_table", wb.add_table(sheet, &config));
            let _ = call!(trace, "delete_table", wb.delete_table(sheet, "Table1"));
        }
        24 => {
            let config = DataValidationConfig::whole_number("AH1:AH10", -5, i64::from(count));
            let _ = call!(
                trace,
                "add_data_validation",
                wb.add_data_validation(sheet, &config)
            );
            let _ = call!(
                trace,
                "remove_data_validation",
                wb.remove_data_validation(sheet, "B2:B5")
            );
        }
        25 => {
            let rules = [ConditionalFormatRule {
                rule_type: ConditionalFormatType::ContainsText { text: text.clone() },
                format: None,
                priority: None,
                stop_if_true: true,
            }];
            let _ = call!(
                trace,
                "set_conditional_format",
                wb.set_conditional_format(sheet, "A1:A20", &rules)
            );
            let _ = call!(
                trace,
                "delete_conditional_format",
                wb.delete_conditional_format(sheet, "C2:C5")
            );
        }
        26 => {
            let config = sheetkit_core::control::FormControlConfig::button("AJ2", &text);
            let _ = call!(
                trace,
                "add_form_control",
                wb.add_form_control(sheet, config)
            );
            let _ = call!(
                trace,
                "delete_form_control",
                wb.delete_form_control(sheet, 0)
            );
        }
        27 => {
            let config =
                sheetkit_core::sparkline::SparklineConfig::new(&format!("'{sheet}'!A1:A5"), "AK1");
            let _ = call!(trace, "add_sparkline", wb.add_sparkline(sheet, &config));
            let _ = call!(trace, "remove_sparkline", wb.remove_sparkline(sheet, "K2"));
        }
        28 => {
            let config = sheetkit_core::pivot::PivotTableConfig {
                name: "FuzzPivot".to_string(),
                source_sheet: sheet.to_string(),
                source_range: "A1:C5".to_string(),
                target_sheet: sheet.to_string(),
                target_cell: "AM1".to_string(),
                rows: vec![sheetkit_core::pivot::PivotField {
                    name: "Name".to_string(),
                }],
                columns: vec![],
                data: vec![sheetkit_core::pivot::PivotDataField {
                    name: "Sales".to_string(),
                    function: sheetkit_core::pivot::AggregateFunction::Count,
                    display_name: Some(text.clone()),
                }],
            };
            let _ = call!(trace, "add_pivot_table", wb.add_pivot_table(&config));
            let renamed = sheetkit_core::pivot::PivotTableConfig {
                name: "FuzzPivot2".to_string(),
                target_cell: "AR1".to_string(),
                ..config
            };
            let _ = call!(
                trace,
                "add_pivot_table_with_limits",
                wb.add_pivot_table_with_limits(
                    &renamed,
                    sheetkit_core::traversal::TraversalLimits::default()
                )
            );
            let _ = call!(trace, "delete_pivot_table", wb.delete_pivot_table("Pivot1"));
        }
        29 => {
            let links = [
                HyperlinkType::External(format!("https://example.com/{text}")),
                HyperlinkType::Internal(format!("'{sheet}'!B2")),
                HyperlinkType::Email(format!("mailto:{text}@example.com")),
            ];
            let entries: Vec<_> = links
                .iter()
                .map(|link| ("AU1", link.clone(), Some(text.as_str()), None))
                .collect();
            let _ = call!(
                trace,
                "set_cell_hyperlinks",
                wb.set_cell_hyperlinks(sheet, &entries)
            );
            for (index, link) in links.into_iter().enumerate() {
                let cell = format!("AT{}", index + 1);
                let _ = call!(
                    trace,
                    "set_cell_hyperlink",
                    wb.set_cell_hyperlink(sheet, &cell, link, Some(&text), None)
                );
            }
            let _ = call!(
                trace,
                "delete_cell_hyperlink",
                wb.delete_cell_hyperlink(sheet, "A2")
            );
        }
        30 => {
            let _ = call!(
                trace,
                "set_defined_name",
                wb.set_defined_name("FuzzName", &format!("'{sheet}'!$A$1"), Some(sheet), None)
            );
            let _ = call!(
                trace,
                "delete_defined_name",
                wb.delete_defined_name("SalesRange", None)
            );
        }
        31 => {
            let _ = call!(trace, "set_auto_filter", wb.set_auto_filter(sheet, "A1:D5"));
            let _ = call!(trace, "remove_auto_filter", wb.remove_auto_filter(sheet));
        }
        32 => {
            let _ = call!(trace, "set_panes", wb.set_panes(sheet, "C3"));
            let _ = call!(trace, "unset_panes", wb.unset_panes(sheet));
            let options = sheetkit_core::sheet::SheetViewOptions {
                show_gridlines: Some(false),
                zoom_scale: Some(count.clamp(10, 400)),
                top_left_cell: Some("B2".to_string()),
                ..Default::default()
            };
            let _ = call!(
                trace,
                "set_sheet_view_options",
                wb.set_sheet_view_options(sheet, &options)
            );
            let _ = call!(
                trace,
                "set_sheet_visibility",
                wb.set_sheet_visibility(sheet, sheetkit_core::sheet::SheetVisibility::Visible)
            );
        }
        33 => {
            let _ = call!(
                trace,
                "set_page_margins",
                wb.set_page_margins(
                    sheet,
                    &sheetkit_core::page_layout::PageMarginsConfig::default()
                )
            );
            let _ = call!(
                trace,
                "set_page_setup",
                wb.set_page_setup(
                    sheet,
                    Some(sheetkit_core::page_layout::Orientation::Landscape),
                    Some(sheetkit_core::page_layout::PaperSize::Legal),
                    Some(count),
                    Some(1),
                    None
                )
            );
            let _ = call!(
                trace,
                "set_header_footer",
                wb.set_header_footer(sheet, Some(&text), None)
            );
            let _ = call!(
                trace,
                "set_print_options",
                wb.set_print_options(sheet, Some(true), None, Some(false), None)
            );
            let _ = call!(trace, "insert_page_break", wb.insert_page_break(sheet, row));
            let _ = call!(trace, "remove_page_break", wb.remove_page_break(sheet, 10));
        }
        34 => {
            let config = sheetkit_core::sheet::SheetProtectionConfig {
                password: Some(text.clone()),
                ..Default::default()
            };
            let _ = call!(trace, "protect_sheet", wb.protect_sheet(sheet, &config));
            let _ = call!(trace, "unprotect_sheet", wb.unprotect_sheet(sheet));
            touch!(
                trace,
                "protect_workbook",
                wb.protect_workbook(sheetkit_core::protection::WorkbookProtectionConfig {
                    password: Some(text.clone()),
                    lock_structure: true,
                    ..Default::default()
                })
            );
            touch!(trace, "unprotect_workbook", wb.unprotect_workbook());
        }
        35 => {
            let _ = call!(
                trace,
                "set_row_height",
                wb.set_row_height(sheet, row, 409.0)
            );
            let _ = call!(
                trace,
                "set_row_visible",
                wb.set_row_visible(sheet, row, false)
            );
            let _ = call!(
                trace,
                "set_row_outline_level",
                wb.set_row_outline_level(sheet, row, 7)
            );
            let _ = call!(
                trace,
                "set_col_width",
                wb.set_col_width(sheet, column, 255.0)
            );
            let _ = call!(
                trace,
                "set_col_visible",
                wb.set_col_visible(sheet, column, false)
            );
            let _ = call!(
                trace,
                "set_col_outline_level",
                wb.set_col_outline_level(sheet, column, 7)
            );
        }
        36 => {
            let mut props = wb.get_doc_props();
            props.title = Some(text.clone());
            touch!(trace, "set_doc_props", wb.set_doc_props(props));
            let mut app = wb.get_app_props();
            app.company = Some(text.clone());
            touch!(trace, "set_app_props", wb.set_app_props(app));
            touch!(
                trace,
                "set_custom_property",
                wb.set_custom_property(
                    "Fuzz",
                    sheetkit_core::doc_props::CustomPropertyValue::String(text.clone())
                )
            );
            let _ = touch!(
                trace,
                "try_set_custom_property",
                wb.try_set_custom_property(
                    "FuzzNumber",
                    sheetkit_core::doc_props::CustomPropertyValue::Float(f64::NAN)
                )
            );
            let _ = touch!(
                trace,
                "delete_custom_property",
                wb.delete_custom_property("Project")
            );
        }
        37 => {
            if let Ok(mut writer) = call!(
                trace,
                "new_stream_writer",
                wb.new_stream_writer("FuzzStream")
            ) {
                for index in 1..=3 {
                    let _ = writer.write_row(
                        index,
                        &[
                            CellValue::String(text.clone()),
                            CellValue::Number(f64::from(index)),
                        ],
                    );
                }
                let _ = call!(trace, "apply_stream_writer", wb.apply_stream_writer(writer));
            }
            let _ = call!(
                trace,
                "new_stream_writer_with_limits",
                wb.new_stream_writer_with_limits(
                    "FuzzStream2",
                    sheetkit_core::save::StreamLimits::default()
                )
            );
        }
        38 => {
            let format = if plan.flag() {
                WorkbookFormat::Xlsm
            } else {
                WorkbookFormat::Xlsx
            };
            touch!(trace, "set_format", wb.set_format(format));
        }
        39 => {
            let _ = call!(trace, "calculate_all", wb.calculate_all());
        }
        _ => {}
    }
}

// ---------------------------------------------------------------------------
// Encrypted open

/// Agile-encrypted workbook written by msoffcrypto-tool 6.0.0.
#[cfg(feature = "encryption")]
const AGILE_SEED: &[u8] = include_bytes!(
    "../crates/sheetkit-core/tests/fixtures/encryption/msoffcrypto-tool-v6.0.0/agile-password.xlsx"
);
/// Standard-encrypted document written by msoffcrypto-tool 6.0.0.
#[cfg(feature = "encryption")]
const STANDARD_SEED: &[u8] = include_bytes!(
    "../crates/sheetkit-core/tests/fixtures/encryption/msoffcrypto-tool-v6.0.0/standard-password.docx"
);
#[cfg(feature = "encryption")]
const SEED_PASSWORD: &str = "Password1234_";

/// CFB header fields worth corrupting: sector shifts, FAT, directory,
/// mini-FAT and DIFAT counts and start sectors, and the first DIFAT slots.
#[cfg(feature = "encryption")]
const CFB_FIELDS: [(usize, usize); 12] = [
    (0x1A, 2),
    (0x1E, 2),
    (0x20, 2),
    (0x2C, 4),
    (0x30, 4),
    (0x38, 4),
    (0x3C, 4),
    (0x40, 4),
    (0x44, 4),
    (0x48, 4),
    (0x4C, 4),
    (0x50, 4),
];

#[cfg(feature = "encryption")]
const INTERESTING_U32: [u32; 10] = [
    0,
    1,
    0x7F,
    0xFF,
    0xFFFF,
    0x0010_0000,
    0x7FFF_FFFF,
    0xFFFF_FFFA,
    0xFFFF_FFFE,
    0xFFFF_FFFF,
];

#[cfg(feature = "encryption")]
fn run_encrypted(data: &[u8], profile: &Profile, trace: &mut Trace) {
    use sheetkit_core::crypt::CryptLimits;

    let mut plan = Plan::new(data);
    let mode = plan.below(4);
    let container = if mode == 0 {
        data.get(1..).unwrap_or_default().to_vec()
    } else {
        let mut container = if mode == 3 { STANDARD_SEED } else { AGILE_SEED }.to_vec();
        for _ in 0..plan.below(4) {
            mutate_container(&mut container, &mut plan);
        }
        container
    };
    let password = [SEED_PASSWORD, "wrong", ""][plan.below(3)];
    let mut limits = CryptLimits::default();
    if let Some(cap) = profile.max_kdf_iterations {
        limits.kdf_iterations = limits.kdf_iterations.min(cap);
        limits.kdf_work = limits.kdf_work.min(cap.saturating_mul(3));
    }
    let _ = sheetkit_core::crypt::detect_container_format(&container);
    let options = open_options(plan.below(3)).crypt_limits(limits);
    let opened = call!(
        trace,
        "open_from_buffer_with_password_with_options",
        Workbook::open_from_buffer_with_password_with_options(&container, password, &options)
    );
    let Ok(mut wb) = opened else {
        let _ = call!(
            trace,
            "decrypt_xlsx_with_limits",
            sheetkit_core::crypt::decrypt_xlsx_with_limits(&container, password, limits)
        );
        return;
    };
    read_workbook(&mut wb, trace);
    if let Some(sheet) = sheet_list(&wb).into_iter().next() {
        read_sheet(&mut wb, &sheet, trace);
    }
    let Ok(saved) = call!(trace, "save_to_buffer", wb.save_to_buffer()) else {
        return;
    };
    if plan.flag() {
        // Round trip oracle: SheetKit must decrypt what it encrypts.
        let encrypted = sheetkit_core::crypt::encrypt_xlsx(&saved, "fuzz password")
            .expect("encrypting a SheetKit-written package must succeed");
        let decrypted = sheetkit_core::crypt::decrypt_xlsx(&encrypted, "fuzz password")
            .expect("decrypting SheetKit's own encrypted output must succeed");
        assert_eq!(
            decrypted, saved,
            "encryption round trip changed the package"
        );
        let _ = call!(
            trace,
            "open_from_buffer_with_password",
            Workbook::open_from_buffer_with_password(&encrypted, "fuzz password")
        );
    }
}

/// Encrypted opens need the encryption feature; without it the target does
/// nothing.
#[cfg(not(feature = "encryption"))]
fn run_encrypted(data: &[u8], profile: &Profile, trace: &mut Trace) {
    let _ = (data, profile.max_kdf_iterations);
    trace.observe(false);
}

/// Applies one mutation to a CFB container in place: a header field, a byte,
/// or a same-length edit of the EncryptionInfo XML so stream sizes stay valid.
#[cfg(feature = "encryption")]
fn mutate_container(container: &mut [u8], plan: &mut Plan<'_>) {
    match plan.below(4) {
        0 => {
            let (offset, width) = CFB_FIELDS[plan.below(CFB_FIELDS.len())];
            let value = INTERESTING_U32[plan.below(INTERESTING_U32.len())].to_le_bytes();
            if let Some(slot) = container.get_mut(offset..offset + width) {
                slot.copy_from_slice(&value[..width]);
            }
        }
        1 => {
            if !container.is_empty() {
                let offset = plan.below(container.len());
                container[offset] ^= 1 << plan.below(8);
            }
        }
        _ => {
            let Some(start) = find(container, 0, b"<encryption") else {
                return;
            };
            let end = find(container, start, b"</encryption>").unwrap_or(container.len());
            let xml = &container[start..end];
            let tokens = tokenize(xml);
            let found = attributes(xml, &tokens);
            let Some(attribute) = pick(&found, plan.below(1 << 16)) else {
                return;
            };
            let (value_start, value_end) = (start + attribute.value.0, start + attribute.value.1);
            let length = value_end - value_start;
            let replacement: Vec<u8> = match plan.below(5) {
                0 => vec![b'9'; length],
                1 => vec![b'0'; length],
                2 => std::iter::once(b'-')
                    .chain(std::iter::repeat_n(b'1', length.saturating_sub(1)))
                    .take(length)
                    .collect(),
                3 => same_length(&container[value_start..value_end], plan.below(3)),
                _ => vec![b'A'; length],
            };
            if replacement.len() == length {
                container[value_start..value_end].copy_from_slice(&replacement);
            }
        }
    }
}

// ---------------------------------------------------------------------------
// VBA

fn run_vba(data: &[u8], profile: &Profile, trace: &mut Trace) {
    use sheetkit_core::vba::{
        decompress_vba_stream, extract_vba_modules, extract_vba_modules_with_limits, VbaLimits,
    };

    let mut plan = Plan::new(data);
    match plan.below(3) {
        0 => {
            let project = data.get(1..).unwrap_or_default();
            let _ = call!(trace, "extract_vba_modules", extract_vba_modules(project));
        }
        1 => {
            let mut project = VBA_SEED.to_vec();
            for _ in 0..plan.below(6) {
                if project.is_empty() {
                    break;
                }
                let offset = plan.below(project.len());
                match plan.below(3) {
                    0 => project[offset] ^= 1 << plan.below(8),
                    1 => project[offset] = plan.byte(),
                    _ => project.truncate(offset),
                }
            }
            let direct = call!(
                trace,
                "extract_vba_modules_with_limits",
                extract_vba_modules_with_limits(&project, VbaLimits::default())
            );
            // Package route: the same project inside a workbook, through open,
            // the getters, a save and an eager reopen.
            let mut parts = seed_parts(2).to_vec();
            parts.push(Part {
                name: "xl/vbaProject.bin".to_string(),
                data: project.clone(),
            });
            let package = build_zip(&parts);
            let mut no_args = Plan::new(&[]);
            drive_package(
                &package,
                plan.below(3),
                Some(MUTATOR_COUNT),
                &mut no_args,
                profile,
                trace,
            );
            if let (Ok(direct), Ok(wb)) = (direct, Workbook::open_from_buffer(&package)) {
                // Oracle: the workbook getter returns what the extractor returns.
                let through_workbook = wb
                    .get_vba_modules()
                    .expect("a project that extracts directly must extract through the workbook")
                    .expect("the package carries a VBA project");
                assert_eq!(
                    through_workbook.modules.len(),
                    direct.modules.len(),
                    "workbook and direct VBA extraction disagree"
                );
                assert_eq!(wb.get_vba_project(), Some(project.as_slice()));
            }
        }
        _ => {
            let stream = compressed_container(&mut plan, profile);
            let _ = call!(
                trace,
                "decompress_vba_stream",
                decompress_vba_stream(&stream)
            );
        }
    }
}

/// Builds an MS-OVBA compressed container from the plan: up to four chunks of
/// literal and copy tokens with plan-chosen headers, so the decompressor gets
/// past the first chunk header instead of rejecting random bytes.
fn compressed_container(plan: &mut Plan<'_>, profile: &Profile) -> Vec<u8> {
    let mut stream = vec![if plan.below(16) == 0 { plan.byte() } else { 1 }];
    for _ in 0..=plan.below(4) {
        let mut chunk = Vec::new();
        let compressed = plan.below(8) != 0;
        if compressed {
            let groups = 1 + plan.below(profile.max_copies.clamp(1, 512));
            for _ in 0..groups {
                let flags = plan.byte();
                chunk.push(flags);
                for bit in 0..8 {
                    if flags & (1 << bit) == 0 {
                        chunk.push(plan.byte());
                    } else {
                        chunk.extend_from_slice(&[plan.byte(), plan.byte()]);
                    }
                }
            }
        } else {
            chunk.resize(4_096, b'A');
        }
        let declared = if plan.below(8) == 0 {
            plan.below(4_096)
        } else {
            chunk.len().saturating_sub(1).min(4_095)
        };
        let header = (declared as u16) | 0x3000 | if compressed { 0x8000 } else { 0 };
        stream.extend_from_slice(&header.to_le_bytes());
        stream.extend_from_slice(&chunk);
    }
    stream
}

// ---------------------------------------------------------------------------
// Number formats

const FORMAT_VALUES: [f64; 16] = [
    0.0,
    -0.0,
    1.0,
    -1.0,
    0.5,
    1234.5678,
    1e15,
    1e308,
    f64::MAX,
    f64::MIN_POSITIVE,
    2_958_465.999,
    2_958_466.0,
    60.0,
    9_007_199_254_740_993.0,
    9.223_372_036_854_776e18,
    -45_000.25,
];

const FORMAT_ATOMS: [&str; 40] = [
    "0",
    "#",
    "?",
    ".",
    ",",
    "%",
    "E+",
    "E-",
    "e+",
    "/",
    "y",
    "yyyy",
    "m",
    "mmmm",
    "d",
    "dddd",
    "h",
    "hh",
    "s",
    "ss",
    "AM/PM",
    "[h]",
    "[mm]",
    "[ss]",
    ".000",
    "\"lit\"",
    "\\x",
    "_)",
    "*-",
    "@",
    ";",
    "[>=100]",
    "[Red]",
    "[Color12]",
    "[$-409]",
    "[$\u{20ac}-2]",
    "[DBNum1]",
    "General",
    "\u{e9}",
    " ",
];

/// Builds a format code from grammar atoms and repeated runs (digits, commas,
/// zeros after a decimal point) whose length comes from the profile.
fn format_code(plan: &mut Plan<'_>, profile: &Profile) -> String {
    let mut code = String::new();
    for _ in 0..=plan.below(24) {
        match plan.below(10) {
            0 => {
                let unit = ["0", ",", "#", "?", "s", "E+0"][plan.below(6)];
                code.push_str(&unit.repeat(plan.magnitude(profile.max_run)));
            }
            1 => {
                code.push_str("0.");
                code.push_str(&"0".repeat(plan.magnitude(profile.max_run)));
            }
            _ => code.push_str(FORMAT_ATOMS[plan.below(FORMAT_ATOMS.len())]),
        }
        if code.len() > profile.max_part_bytes {
            break;
        }
    }
    code
}

fn run_numfmt(data: &[u8], profile: &Profile, trace: &mut Trace) {
    use sheetkit_core::numfmt::{builtin_format_code, format_number, format_with_builtin};
    use sheetkit_core::style::{NumFmtStyle, Style};

    let mut plan = Plan::new(data);
    let code = if plan.below(8) == 0 {
        String::from_utf8_lossy(data.get(1..).unwrap_or_default()).into_owned()
    } else {
        format_code(&mut plan, profile)
    };
    let mut values = FORMAT_VALUES.to_vec();
    values.push(f64::from_bits(
        u64::from(plan.u32()) << 32 | u64::from(plan.u32()),
    ));
    for &value in values.iter().take(1 + plan.below(values.len())) {
        let _ = touch!(trace, "format_number", format_number(value, &code));
        let id = plan.below(256) as u32;
        let _ = touch!(trace, "format_with_builtin", format_with_builtin(value, id));
        let _ = touch!(trace, "builtin_format_code", builtin_format_code(id));
    }

    // Workbook route: the same code as a cell style, read back formatted,
    // rendered, saved and reopened, and through TEXT().
    let mut wb = Workbook::new();
    let value = values[plan.below(values.len())];
    let _ = wb.set_cell_value("Sheet1", "A1", CellValue::Number(value));
    if let Ok(style) = call!(
        trace,
        "add_style",
        wb.add_style(&Style {
            num_fmt: Some(NumFmtStyle::Custom(code.clone())),
            ..Style::default()
        })
    ) {
        let _ = call!(
            trace,
            "set_cell_style",
            wb.set_cell_style("Sheet1", "A1", style)
        );
    }
    let _ = call!(
        trace,
        "get_cell_formatted_value",
        wb.get_cell_formatted_value("Sheet1", "A1")
    );
    let options = sheetkit_core::render::RenderOptions {
        sheet_name: "Sheet1".to_string(),
        ..Default::default()
    };
    let _ = call!(trace, "render_to_svg", wb.render_to_svg(&options));
    let formula = format!("TEXT(A1,\"{}\")", code.replace('"', "\"\""));
    let _ = call!(
        trace,
        "evaluate_formula",
        wb.evaluate_formula("Sheet1", &formula)
    );
    if let Ok(saved) = call!(trace, "save_to_buffer", wb.save_to_buffer()) {
        if let Ok(reopened) = Workbook::open_from_buffer(&saved) {
            let _ = call!(
                trace,
                "get_cell_formatted_value",
                reopened.get_cell_formatted_value("Sheet1", "A1")
            );
        }
    }
}
