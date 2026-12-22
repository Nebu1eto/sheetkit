//! Read-path parity regression.
//!
//! Every cell of a corpus is read through `get_cell_value`, `get_rows`,
//! `get_cols`, both streaming readers, both raw-transfer buffers, and the
//! formula-cell list. The paths must either all fail or all return the same
//! value. The corpus is the repository's workbook fixtures, workbooks that
//! SheetKit writes, and generated edge cases.
//!
//! Known, documented differences that this test encodes explicitly:
//! - The streaming reader reads a shared-formula follower as its cached value
//!   (see "The streaming reader does not resolve shared formulas" in the
//!   known limitations).
//! - The typed reader trims surrounding whitespace from text values; the
//!   corpus therefore avoids padded text (padded numbers are covered).

use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};
use std::path::Path;

use sheetkit_core::cell::CellValue;
use sheetkit_core::raw_transfer::{sheet_formula_cells, sheet_to_raw_buffer_with_date_styles};
use sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2_with_date_styles;
use sheetkit_core::raw_transfer_write::raw_buffer_to_cells;
use sheetkit_core::rich_text::RichTextRun;
use sheetkit_core::traversal::TraversalOptions;
use sheetkit_core::utils::cell_ref::coordinates_to_cell_name;
use sheetkit_core::workbook::{DateInterpretation, OpenOptions, ReadMode, Workbook};
use zip::write::SimpleFileOptions;

const SHEET_PART: &str = "xl/worksheets/sheet1.xml";
const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

type Grid = BTreeMap<(u32, u32), CellValue>;

fn parts(buffer: &[u8]) -> Vec<(String, Vec<u8>)> {
    let mut archive = zip::ZipArchive::new(Cursor::new(buffer)).unwrap();
    let mut output = Vec::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        output.push((entry.name().to_string(), bytes));
    }
    output
}

fn with_sheet_xml(base: &[u8], xml: &str) -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in parts(base) {
        writer
            .start_file(name.as_str(), SimpleFileOptions::default())
            .unwrap();
        if name == SHEET_PART {
            writer.write_all(xml.as_bytes()).unwrap();
        } else {
            writer.write_all(&bytes).unwrap();
        }
    }
    writer.finish().unwrap().into_inner()
}

fn sheet_xml(sheet_data: &str, tail: &str) -> String {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <worksheet xmlns=\"{MAIN_NS}\" \
         xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">\
         <sheetData>{sheet_data}</sheetData>{tail}</worksheet>"
    )
}

/// A SheetKit-written workbook with shared strings "hello" (0), "world" (1),
/// a rich shared string (2), and a date style. Returns the package and the
/// date style index.
fn base_package() -> (Vec<u8>, u32) {
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", CellValue::String("hello".into()))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "A2", CellValue::String("world".into()))
        .unwrap();
    let run = |text: &str, bold: bool| RichTextRun {
        text: text.to_string(),
        font: None,
        size: None,
        bold,
        italic: false,
        color: None,
    };
    workbook
        .set_cell_rich_text("Sheet1", "A3", vec![run("rich", true), run("-text", false)])
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "A4", CellValue::Date(45_000.0))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "A5", CellValue::Number(-12.5))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "A6", CellValue::Bool(true))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "A7", CellValue::Error("#N/A".into()))
        .unwrap();
    workbook.set_cell_formula("Sheet1", "A8", "A5*2").unwrap();
    let buffer = workbook.save_to_buffer().unwrap();
    let sheet = parts(&buffer)
        .into_iter()
        .find(|(name, _)| name == SHEET_PART)
        .unwrap()
        .1;
    let sheet = String::from_utf8(sheet).unwrap();
    let start = sheet.find("r=\"A4\" s=\"").unwrap() + "r=\"A4\" s=\"".len();
    let end = start + sheet[start..].find('"').unwrap();
    (buffer, sheet[start..end].parse().unwrap())
}

/// Values every path agrees on, keyed by (row, column).
struct Reads {
    rows: Result<Grid, String>,
    cols: Result<Grid, String>,
    stream: Result<Grid, String>,
    owned_stream: Result<Grid, String>,
    raw_v1: Result<Grid, String>,
    raw_v2: Result<Grid, String>,
    formulas: Result<Grid, String>,
    cells: Vec<((u32, u32), Result<CellValue, String>)>,
    followers: Vec<(u32, u32)>,
}

fn grid_from_rows(rows: Vec<(u32, Vec<(u32, CellValue)>)>) -> Grid {
    let mut grid = Grid::new();
    for (row, cells) in rows {
        for (col, value) in cells {
            assert!(
                grid.insert((row, col), value).is_none(),
                "duplicate {row}:{col}"
            );
        }
    }
    grid
}

fn read_all(workbook: &Workbook, sheet: &str) -> Reads {
    let err = |error: sheetkit_core::error::Error| error.to_string();
    let rows = workbook.get_rows(sheet).map(grid_from_rows).map_err(err);
    let cols = workbook
        .get_cols(sheet)
        .map(|cols| {
            let mut grid = Grid::new();
            for (name, cells) in cols {
                let col = sheetkit_core::utils::cell_ref::column_name_to_number(&name).unwrap();
                for (row, value) in cells {
                    grid.insert((row, col), value);
                }
            }
            grid
        })
        .map_err(err);
    let stream = (|| {
        let mut reader = workbook.open_sheet_reader(sheet)?;
        let mut rows = Vec::new();
        loop {
            let batch = reader.next_batch(3)?;
            if batch.is_empty() {
                return Ok(rows);
            }
            rows.extend(batch.into_iter().map(|row| (row.row_number, row.cells)));
        }
    })()
    .map(grid_from_rows)
    .map_err(err);
    let owned_stream = (|| {
        let mut reader = workbook.open_sheet_reader_owned(sheet)?;
        let mut rows = Vec::new();
        loop {
            let batch = reader.next_batch(2)?;
            if batch.is_empty() {
                return Ok(rows);
            }
            rows.extend(batch.into_iter().map(|row| (row.row_number, row.cells)));
        }
    })()
    .map(grid_from_rows)
    .map_err(err);
    let dates = workbook.transfer_date_style_lookup();
    let raw = |v2: bool| {
        let ws = workbook.worksheet_xml_ref(sheet)?;
        let buffer = if v2 {
            sheet_to_raw_buffer_v2_with_date_styles(ws, workbook.sst_ref(), &dates)?
        } else {
            sheet_to_raw_buffer_with_date_styles(ws, workbook.sst_ref(), &dates)?
        };
        raw_buffer_to_cells(&buffer)
    };
    let raw_v1 = raw(false).map(grid_from_rows).map_err(err);
    let raw_v2 = raw(true).map(grid_from_rows).map_err(err);
    let formulas = workbook
        .worksheet_xml_ref(sheet)
        .and_then(|ws| {
            sheet_formula_cells(
                ws,
                workbook.sst_ref(),
                &dates,
                TraversalOptions::default(),
                0,
            )
        })
        .map(|cells| {
            cells
                .into_iter()
                .map(|cell| ((cell.row, cell.col), cell.value))
                .collect()
        })
        .map_err(err);

    let mut cells = Vec::new();
    let mut followers = Vec::new();
    if let Ok(ws) = workbook.worksheet_xml_ref(sheet) {
        for row in &ws.sheet_data.rows {
            for cell in &row.cells {
                let key = (row.r, cell.col);
                let name = coordinates_to_cell_name(cell.col, row.r).unwrap();
                cells.push((key, workbook.get_cell_value(sheet, &name).map_err(err)));
                if let Some(formula) = cell.f.as_deref() {
                    if formula.t.as_deref() == Some("shared")
                        && formula.value.as_deref().unwrap_or("").is_empty()
                    {
                        followers.push(key);
                    }
                }
            }
        }
    } else {
        cells.push(((1, 1), workbook.get_cell_value(sheet, "A1").map_err(err)));
    }
    Reads {
        rows,
        cols,
        stream,
        owned_stream,
        raw_v1,
        raw_v2,
        formulas,
        cells,
        followers,
    }
}

/// The raw-transfer buffers carry no Empty cells and no cached formula
/// results; project a typed grid onto that shape.
fn raw_projection(grid: &Grid) -> Grid {
    grid.iter()
        .filter(|(_, value)| !matches!(value, CellValue::Empty))
        .map(|(key, value)| {
            let value = match value {
                CellValue::Formula { expr, .. } => CellValue::Formula {
                    expr: expr.clone(),
                    result: None,
                },
                other => other.clone(),
            };
            (*key, value)
        })
        .collect()
}

/// The streaming reader reads shared-formula followers as their cached value.
fn stream_projection(grid: &Grid, followers: &[(u32, u32)]) -> Grid {
    grid.iter()
        .map(|(key, value)| {
            let value = match value {
                CellValue::Formula { result, .. } if followers.contains(key) => {
                    result.as_deref().cloned().unwrap_or(CellValue::Empty)
                }
                other => other.clone(),
            };
            (*key, value)
        })
        .collect()
}

/// Assert that all read paths agree. Returns whether the paths succeeded.
fn assert_paths_agree(label: &str, workbook: &Workbook, sheet: &str) -> bool {
    let reads = read_all(workbook, sheet);
    let Ok(rows) = &reads.rows else {
        let error = reads.rows.as_ref().unwrap_err();
        for (path, result) in [
            ("get_cols", &reads.cols),
            ("stream", &reads.stream),
            ("owned stream", &reads.owned_stream),
            ("raw v1", &reads.raw_v1),
            ("raw v2", &reads.raw_v2),
        ] {
            assert!(
                result.is_err(),
                "{label}: get_rows failed ({error}) but {path} returned {result:?}"
            );
        }
        assert!(
            reads.cells.iter().any(|(_, value)| value.is_err()),
            "{label}: get_rows failed ({error}) but every get_cell_value succeeded"
        );
        return false;
    };

    assert_eq!(reads.cols.as_ref(), Ok(rows), "{label}: get_cols");
    let stream_expected = stream_projection(rows, &reads.followers);
    assert_eq!(
        reads.stream.as_ref(),
        Ok(&stream_expected),
        "{label}: stream"
    );
    assert_eq!(
        reads.owned_stream.as_ref(),
        Ok(&stream_expected),
        "{label}: owned stream"
    );
    let raw_expected = raw_projection(rows);
    assert_eq!(
        reads.raw_v1.as_ref().map(raw_projection),
        Ok(raw_expected.clone()),
        "{label}: raw v1"
    );
    assert_eq!(
        reads.raw_v2.as_ref().map(raw_projection),
        Ok(raw_expected),
        "{label}: raw v2"
    );
    let formulas: Grid = rows
        .iter()
        .filter(|(_, value)| matches!(value, CellValue::Formula { .. }))
        .map(|(key, value)| (*key, value.clone()))
        .collect();
    assert_eq!(
        reads.formulas.as_ref(),
        Ok(&formulas),
        "{label}: formula cells"
    );
    for (key, value) in &reads.cells {
        let expected = rows.get(key).cloned().unwrap_or(CellValue::Empty);
        assert_eq!(
            value.as_ref(),
            Ok(&expected),
            "{label}: get_cell_value {key:?}"
        );
    }
    for value in rows.values() {
        let numbers = match value {
            CellValue::Number(n) | CellValue::Date(n) => vec![*n],
            CellValue::Formula { result, .. } => match result.as_deref() {
                Some(CellValue::Number(n) | CellValue::Date(n)) => vec![*n],
                _ => Vec::new(),
            },
            _ => Vec::new(),
        };
        assert!(
            numbers.iter().all(|n| n.is_finite()),
            "{label}: non-finite value {value:?}"
        );
    }
    true
}

fn open_variants(package: &[u8]) -> Vec<(String, Result<Workbook, String>)> {
    let mut variants = Vec::new();
    for mode in [ReadMode::Eager, ReadMode::Lazy] {
        for dates in [DateInterpretation::NumFmt, DateInterpretation::CellType] {
            let options = OpenOptions::new()
                .read_mode(mode)
                .date_interpretation(dates);
            variants.push((
                format!("{mode:?}/{dates:?}"),
                Workbook::open_from_buffer_with_options(package, &options)
                    .map_err(|error| error.to_string()),
            ));
        }
    }
    variants
}

/// Check one package in every open variant; returns whether reads succeeded
/// (an open failure counts as a failure of every path).
fn check_package(label: &str, package: &[u8]) -> bool {
    let mut outcomes = Vec::new();
    for (variant, workbook) in open_variants(package) {
        let label = format!("{label} [{variant}]");
        let outcome = match workbook {
            Ok(workbook) => {
                let sheets: Vec<String> = workbook
                    .sheet_names()
                    .iter()
                    .map(|name| name.to_string())
                    .collect();
                sheets
                    .iter()
                    .all(|sheet| assert_paths_agree(&label, &workbook, sheet))
            }
            Err(_) => false,
        };
        outcomes.push(outcome);
    }
    outcomes[0]
}

/// Edge cases that every path must read, as (label, sheetData, tail).
fn accepted_cases(date_style: u32) -> Vec<(&'static str, String, &'static str)> {
    let d = date_style;
    vec![
        (
            "plain types",
            "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\"><v>42.5</v></c>\
             <c r=\"C1\" t=\"b\"><v>1</v></c><c r=\"D1\" t=\"e\"><v>#DIV/0!</v></c>\
             <c r=\"E1\" t=\"str\"><v>text</v></c><c r=\"F1\" t=\"n\"><v>-0</v></c>\
             <c r=\"G1\" t=\"d\"><v>2024-01-02</v></c>\
             <c r=\"H1\" t=\"d\"><v>2024-01-02T12:00:00</v></c>\
             <c r=\"I1\" t=\"d\"><v>45000.5</v></c><c r=\"J1\" t=\"s\"><v>2</v></c>\
             <c r=\"K1\" t=\"s\"><v>1</v></c></row>"
                .to_string(),
            "",
        ),
        (
            "inline strings",
            "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>plain</t></is></c>\
             <c r=\"B1\" t=\"inlineStr\"><is><r><t>rich</t></r>\
             <r><rPr><b/></rPr><t>-runs</t></r></is></c>\
             <c r=\"C1\" t=\"inlineStr\"><is><t>lead</t><r><t>-run</t></r></is></c>\
             <c r=\"D1\" t=\"inlineStr\"><is><r><t>ab</t></r>\
             <rPh sb=\"0\" eb=\"1\">PH</rPh></is></c>\
             <c r=\"E1\" t=\"inlineStr\"><is><t>a</t><rPh sb=\"0\" eb=\"1\">PH</rPh></is></c>\
             <c r=\"F1\" t=\"inlineStr\"><v>from-v</v></c><c r=\"G1\" t=\"inlineStr\"/>\
             <c r=\"H1\" t=\"inlineStr\"><is><t>a&amp;b</t></is></c>\
             <c r=\"I1\" t=\"inlineStr\"><is/></c></row>"
                .to_string(),
            "",
        ),
        (
            "cdata",
            "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>benign<![CDATA[-hidden]]></t></is></c>\
             <c r=\"B1\" t=\"str\"><v><![CDATA[cdata-str]]></v></c>\
             <c r=\"C1\"><f>1+1<![CDATA[+HYPERLINK(\"http://evil\")]]></f><v>2</v></c>\
             <c r=\"D1\"><v><![CDATA[42]]></v></c>\
             <c r=\"E1\" t=\"e\"><v><![CDATA[#N/A]]></v></c>\
             <c r=\"F1\" t=\"inlineStr\"><is><r><t><![CDATA[run]]></t></r></is></c></row>"
                .to_string(),
            "",
        ),
        (
            "type attribute variants",
            "<row r=\"1\"><c r=\"A1\" t=\"&#115;\"><v>0</v></c>\
             <c r=\"B1\" t=\"inlineSt&#114;\"><is><t>hidden</t></is></c>\
             <c r=\"C1\" t=\"zz\"><v>5</v></c><c r=\"D1\" t=\"\"><v>6</v></c>\
             <c r=\"E1\" t=\"S\"><v>7</v></c><c r=\"A&#70;1\" t='str'><v>sq</v></c></row>"
                .to_string(),
            "",
        ),
        (
            "error cells",
            "<row r=\"1\"><c r=\"A1\" t=\"e\"><v>#N/A</v></c>\
             <c r=\"B1\" t=\"e\"><v>=HYPERLINK(\"http://x\")</v></c><c r=\"C1\" t=\"e\"/>\
             <c r=\"D1\" t=\"e\"><v></v></c><c r=\"E1\" t=\"e\"><f>1/0</f><v>#DIV/0!</v></c>\
             <c r=\"F1\" t=\"e\"><f>1</f><v>=EVIL()</v></c></row>"
                .to_string(),
            "",
        ),
        (
            "booleans with odd text",
            "<row r=\"1\"><c r=\"A1\" t=\"b\"><v>0</v></c><c r=\"B1\" t=\"b\"><v>1</v></c>\
             <c r=\"C1\" t=\"b\"><v>true</v></c><c r=\"D1\" t=\"b\"><v>TRUE</v></c>\
             <c r=\"E1\" t=\"b\"><v>2</v></c><c r=\"F1\" t=\"b\"><v>yes</v></c>\
             <c r=\"G1\" t=\"b\"/><c r=\"H1\" t=\"b\"><v></v></c>\
             <c r=\"I1\" t=\"b\"><v> 1 </v></c></row>"
                .to_string(),
            "",
        ),
        (
            "numbers with whitespace",
            "<row r=\"1\"><c r=\"A1\"><v> 5 </v></c><c r=\"B1\"><v>&#9;7&#10;</v></c>\
             <c r=\"C1\" t=\"s\"><v> 0 </v></c><c r=\"D1\"><v>+5</v></c><c r=\"E1\"><v>.5</v></c>\
             <c r=\"F1\"><v>1E+308</v></c><c r=\"G1\"><v>1e-400</v></c><c r=\"H1\"><v></v></c>\
             <c r=\"I1\" t=\"s\"><v/></c><c r=\"J1\" t=\"d\"><v></v></c></row>"
                .to_string(),
            "",
        ),
        (
            "formulas",
            format!(
                "<row r=\"1\"><c r=\"A1\"><f>SUM(B1:C1)</f><v>3</v></c>\
                 <c r=\"B1\" t=\"str\"><f>\"x\"</f><v>x</v></c>\
                 <c r=\"C1\" t=\"b\"><f>TRUE</f><v>1</v></c>\
                 <c r=\"D1\" t=\"s\"><f>1+1</f><v>0</v></c>\
                 <c r=\"E1\" t=\"inlineStr\"><f>1</f><is><t>cached</t></is></c>\
                 <c r=\"F1\" t=\"d\"><f>1</f><v>2024-01-02</v></c>\
                 <c r=\"G1\"><f>1/0</f><v>NaN</v></c><c r=\"H1\"><f>1</f><v>abc</v></c>\
                 <c r=\"I1\"><f>1</f><v></v></c><c r=\"J1\" s=\"{d}\"><f>1</f><v>45000</v></c>\
                 <c r=\"K1\"><f>1</f></c><c r=\"L1\" t=\"s\"><f>1</f><v>99</v></c>\
                 <c r=\"M1\"><f>1</f><v>inf</v></c></row>"
            ),
            "",
        ),
        (
            "date styles",
            format!(
                "<row r=\"1\"><c r=\"A1\" s=\"{d}\"><v>45000</v></c>\
                 <c r=\"B1\" s=\"{d}\" t=\"n\"><v>45000.25</v></c>\
                 <c r=\"C1\" s=\"{d}\" t=\"s\"><v>0</v></c></row>"
            ),
            "",
        ),
        (
            "shared formulas",
            "<row r=\"1\"><c r=\"A1\"><f t=\"shared\" si=\"0\" ref=\"A1:A3\">B1*2</f><v>4</v></c></row>\
             <row r=\"2\"><c r=\"A2\"><f t=\"shared\" si=\"0\"/><v>6</v></c></row>\
             <row r=\"3\"><c r=\"A3\"><f t=\"shared\" si=\"0\"/></c></row>"
                .to_string(),
            "",
        ),
        (
            "rows outside sheetData",
            "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>\
             <row r=\"3\"><foo><row r=\"7\"><c r=\"A7\"><v>7</v></c></row></foo>\
             <c r=\"A3\"><v>3</v></c></row>\
             <mc:AlternateContent><mc:Choice Requires=\"x14\"><row r=\"8\">\
             <c r=\"A8\"><v>8</v></c></row></mc:Choice></mc:AlternateContent>"
                .to_string(),
            "<extLst><ext uri=\"{x}\"><row r=\"9\"><c r=\"A9\"><v>999</v></c></row></ext></extLst>",
        ),
        (
            "markup inside cells",
            "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>ab<!-- c -->cd</v></c>\
             <c r=\"B1\" t=\"inlineStr\"><is><t>a</t><foo><t>hidden</t></foo></is></c>\
             <c r=\"C1\"><extLst><v>9</v></extLst><v>1</v></c></row>"
                .to_string(),
            "",
        ),
    ]
}

/// Edge cases that every path must reject, as (label, sheetData, tail).
fn rejected_cases() -> Vec<(&'static str, &'static str, &'static str)> {
    vec![
        ("NaN", "<row r=\"1\"><c r=\"A1\"><v>NaN</v></c></row>", ""),
        ("inf", "<row r=\"1\"><c r=\"A1\"><v>inf</v></c></row>", ""),
        ("-Infinity", "<row r=\"1\"><c r=\"A1\" t=\"n\"><v>-Infinity</v></c></row>", ""),
        ("1e999", "<row r=\"1\"><c r=\"A1\"><v>1e999</v></c></row>", ""),
        ("date NaN", "<row r=\"1\"><c r=\"A1\" t=\"d\"><v>NaN</v></c></row>", ""),
        ("date text", "<row r=\"1\"><c r=\"A1\" t=\"d\"><v>soon</v></c></row>", ""),
        ("invalid number", "<row r=\"1\"><c r=\"A1\"><v>abc</v></c></row>", ""),
        ("SST out of range", "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>999</v></c></row>", ""),
        ("SST negative", "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>-1</v></c></row>", ""),
        ("SST text", "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>x</v></c></row>", ""),
        ("cell in wrong row", "<row r=\"1\"><c r=\"A5\"><v>1</v></c></row>", ""),
        ("lowercase ref", "<row r=\"1\"><c r=\"a1\"><v>1</v></c></row>", ""),
        ("absolute ref", "<row r=\"1\"><c r=\"$A$1\"><v>1</v></c></row>", ""),
        ("duplicate attribute", "<row r=\"1\"><c r=\"A1\" t=\"str\" t=\"n\"><v>1</v></c></row>", ""),
        ("unquoted attribute", "<row r=\"1\"><c r=\"A1\" t=str><v>1</v></c></row>", ""),
        ("invalid style", "<row r=\"1\"><c r=\"A1\" s=\"x\"><v>1</v></c></row>", ""),
        ("nested markup in v", "<row r=\"1\"><c r=\"A1\"><v>1<x>2</x>3</v></c></row>", ""),
        ("two v", "<row r=\"1\"><c r=\"A1\"><v>1</v><v>2</v></c></row>", ""),
        ("two f", "<row r=\"1\"><c r=\"A1\"><f>1</f><f>2</f></c></row>", ""),
        ("duplicate row", "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row><row r=\"1\"><c r=\"B1\"><v>2</v></c></row>", ""),
    ]
}

#[test]
fn generated_edge_cases_read_identically_on_every_path() {
    let (base, date_style) = base_package();
    for (label, sheet_data, tail) in accepted_cases(date_style) {
        let package = with_sheet_xml(&base, &sheet_xml(&sheet_data, tail));
        assert!(
            check_package(label, &package),
            "{label}: expected every path to read"
        );
    }
    for (label, sheet_data, tail) in rejected_cases() {
        let package = with_sheet_xml(&base, &sheet_xml(sheet_data, tail));
        assert!(
            !check_package(label, &package),
            "{label}: expected every path to fail"
        );
    }
}

#[test]
fn truncated_worksheet_fails_on_every_path() {
    let (base, _) = base_package();
    let truncated = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?><worksheet xmlns=\"{MAIN_NS}\">\
         <sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row>"
    );
    let package = with_sheet_xml(&base, &truncated);
    assert!(!check_package("truncated after </row>", &package));
}

#[test]
fn content_after_the_root_element_is_ignored_on_every_path() {
    let (base, _) = base_package();
    let xml = format!(
        "{}<worksheet xmlns=\"{MAIN_NS}\"><sheetData><row r=\"1\"><c r=\"A1\"><v>2</v></c></row>\
         </sheetData></worksheet>",
        sheet_xml("<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>", "")
    );
    let package = with_sheet_xml(&base, &xml);
    assert!(check_package("trailing root", &package));
    let workbook = Workbook::open_from_buffer(&package).unwrap();
    assert_eq!(
        workbook.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::Number(1.0)
    );
}

#[test]
fn cells_are_classified_once() {
    let (base, _) = base_package();
    let cells = [
        (
            "<c r=\"B1\" t=\"e\"><v>=HYPERLINK(\"http://x\")</v></c>",
            CellValue::String("=HYPERLINK(\"http://x\")".into()),
        ),
        (
            "<c r=\"B1\" t=\"s\"><f>1+1</f><v>0</v></c>",
            CellValue::Formula {
                expr: "1+1".into(),
                result: Some(Box::new(CellValue::String("hello".into()))),
            },
        ),
        (
            "<c r=\"B1\" t=\"inlineStr\"><is><r><t>rich-inline</t></r></is></c>",
            CellValue::String("rich-inline".into()),
        ),
    ];
    for (cell, expected) in cells {
        let package = with_sheet_xml(&base, &sheet_xml(&format!("<row r=\"1\">{cell}</row>"), ""));
        assert!(check_package(cell, &package));
        let workbook = Workbook::open_from_buffer(&package).unwrap();
        assert_eq!(
            workbook.get_cell_value("Sheet1", "B1").unwrap(),
            expected,
            "{cell}"
        );
    }
}

#[test]
fn sheetkit_written_workbooks_read_identically_on_every_path() {
    let (base, _) = base_package();
    assert!(check_package("base package", &base));

    let reopened = Workbook::open_from_buffer(&base).unwrap();
    let resaved = reopened.save_to_buffer().unwrap();
    assert!(check_package("resaved base package", &resaved));
}

#[test]
fn repository_fixtures_read_identically_on_every_path() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/encryption/msoffcrypto-tool-v6.0.0");
    let plain = std::fs::read(root.join("agile-plain.xlsx")).unwrap();
    assert!(check_package("agile-plain.xlsx", &plain));

    #[cfg(feature = "encryption")]
    {
        let encrypted = std::fs::read(root.join("agile-password.xlsx")).unwrap();
        let workbook =
            Workbook::open_from_buffer_with_password(&encrypted, "Password1234_").unwrap();
        let decrypted = workbook.save_to_buffer().unwrap();
        assert!(check_package("agile-password.xlsx (decrypted)", &decrypted));
    }
}
