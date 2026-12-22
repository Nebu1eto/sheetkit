//! What writing to a cell does to its format, to the formulas that depend on
//! it, to the columns and rows around it, and which text it accepts.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::raw_transfer_write::cells_to_raw_buffer;
use sheetkit_core::rich_text::RichTextRun;
use sheetkit_core::workbook::{OpenOptions, ReadMode, Workbook};
use support::package::{assert_package_consistent, part_text, with_part};

const SHEET: &str = "xl/worksheets/sheet1.xml";
const STYLES: &str = "xl/styles.xml";
const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

/// Style 1 is a custom date-time format, style 2 a decimal one. Both have a
/// font and a fill with properties that `Style` cannot express.
const CELL_XFS: &str = concat!(
    r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#,
    r#"<xf numFmtId="164" fontId="1" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/>"#,
    r#"<xf numFmtId="2" fontId="1" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" readingOrder="2"/></xf>"#,
);

type Write = (&'static str, fn(&mut Workbook, CellValue) -> Result<()>);

type BoxedEdit = Box<dyn Fn(&mut Workbook) -> Result<()>>;

/// Every way to write `value` to B2 of Sheet1, the single-cell one first.
fn writes() -> [Write; 5] {
    [
        ("set_cell_value", |wb, value| {
            wb.set_cell_value("Sheet1", "B2", value)
        }),
        ("set_cell_values", |wb, value| {
            wb.set_cell_values("Sheet1", vec![("B2".to_string(), value)])
        }),
        ("set_row_values", |wb, value| {
            wb.set_row_values("Sheet1", 2, 2, vec![value])
        }),
        ("set_sheet_data", |wb, value| {
            wb.set_sheet_data("Sheet1", vec![vec![value]], 2, 2)
        }),
        ("set_sheet_data_buffer", |wb, value| {
            let buffer = cells_to_raw_buffer(&[(1, vec![(1, value)])])?;
            wb.set_sheet_data_buffer("Sheet1", &buffer, "B2")
        }),
    ]
}

/// A package whose first sheet has the content `content` after its root tag.
fn package(content: &str) -> Vec<u8> {
    let new = Workbook::new().save_to_buffer().unwrap();
    with_part(
        &new,
        SHEET,
        format!(r#"<worksheet xmlns="{NS}">{content}</worksheet>"#),
    )
}

/// A package with [`CELL_XFS`] and the cell B2 of the format `style`.
fn styled_package(style: u32) -> Vec<u8> {
    let styles = format!(
        concat!(
            r#"<styleSheet xmlns="{ns}"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\-mm\-dd\ hh:mm"/></numFmts>"#,
            r#"<fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>"#,
            r#"<font><vertAlign val="superscript"/><sz val="11"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>"#,
            r#"<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>"#,
            r#"<fill><patternFill patternType="solid"><fgColor theme="4" tint="0.7999"/><bgColor indexed="64"/></patternFill></fill></fills>"#,
            r#"<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"#,
            r#"<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>"#,
            r#"<cellXfs count="3">{xfs}</cellXfs></styleSheet>"#,
        ),
        ns = NS,
        xfs = CELL_XFS,
    );
    let sheet =
        format!(r#"<sheetData><row r="2"><c r="B2" s="{style}"><v>1</v></c></row></sheetData>"#);
    with_part(&package(&sheet), STYLES, styles)
}

/// The formats of the saved workbook: the `cellXfs` content.
fn cell_xfs(wb: &Workbook) -> String {
    let styles = part_text(&wb.save_to_buffer().unwrap(), STYLES);
    let start = styles.find("<cellXfs").unwrap();
    styles[start..styles.find("</cellXfs>").unwrap()].to_string()
}

fn style(wb: &Workbook) -> Option<u32> {
    wb.get_cell_style("Sheet1", "B2").unwrap()
}

#[test]
fn a_date_keeps_a_date_format_through_every_write() {
    let bytes = styled_package(1);
    for (name, write) in writes() {
        let mut wb = Workbook::open_from_buffer(&bytes).unwrap();
        let formats = cell_xfs(&wb);
        write(&mut wb, CellValue::Date(45_306.5)).unwrap();
        assert_eq!(style(&wb), Some(1), "{name}");
        assert_eq!(cell_xfs(&wb), formats, "{name}");
        assert_eq!(
            wb.get_cell_formatted_value("Sheet1", "B2").unwrap(),
            "2024-01-15 12:00",
            "{name}"
        );
        let styles = part_text(&wb.save_to_buffer().unwrap(), STYLES);
        assert!(styles.contains(r#"tint="0.7999""#), "{name}: {styles}");
    }
}

#[test]
fn a_single_date_write_changes_only_the_number_format() {
    let bytes = styled_package(2);
    let mut wb = Workbook::open_from_buffer(&bytes).unwrap();
    let before = part_text(&wb.save_to_buffer().unwrap(), STYLES);
    let format = wb.get_cell_style("Sheet1", "B2").unwrap();
    assert_eq!(format, Some(2));
    for _ in 0..2 {
        // The second write finds the date format of the first one.
        wb.set_cell_value("Sheet1", "B2", CellValue::Date(45_306.0))
            .unwrap();
        assert_eq!(style(&wb), Some(3));
    }
    wb.set_cell_value("Sheet1", "C3", 1.0).unwrap();
    wb.set_cell_style("Sheet1", "C3", 2).unwrap();
    wb.set_cell_value("Sheet1", "C3", CellValue::Date(45_306.0))
        .unwrap();
    assert_eq!(wb.get_cell_style("Sheet1", "C3").unwrap(), Some(3));

    // One format more: a copy of the third with another number format.
    let after = part_text(&wb.save_to_buffer().unwrap(), STYLES);
    let start = before.find(r#"<xf numFmtId="2""#).unwrap();
    let end = before.find("</cellXfs>").unwrap();
    let copy = before[start..end].replacen(r#"numFmtId="2""#, r#"numFmtId="14""#, 1);
    let expected = before
        .replacen("</cellXfs>", &format!("{copy}</cellXfs>"), 1)
        .replacen(r#"<cellXfs count="3">"#, r#"<cellXfs count="4">"#, 1);
    let after = after.replace(r#"="true""#, r#"="1""#);
    assert!(after.ends_with(&expected), "{after}\n{expected}");
}

#[test]
fn only_the_single_write_formats_a_date_in_an_unstyled_cell() {
    for (name, write) in writes() {
        let mut wb = Workbook::new();
        let formats = cell_xfs(&wb);
        write(&mut wb, CellValue::Date(45_306.0)).unwrap();
        let value = wb.get_cell_value("Sheet1", "B2").unwrap();
        if name == "set_cell_value" {
            assert_eq!(value, CellValue::Date(45_306.0));
            let xfs = cell_xfs(&wb);
            assert!(xfs.contains(r#"numFmtId="14""#), "{xfs}");
        } else {
            assert_eq!(value, CellValue::Number(45_306.0), "{name}");
            assert_eq!(style(&wb), None, "{name}");
            assert_eq!(cell_xfs(&wb), formats, "{name}");
        }
    }
}

/// Column B holds the group 0 (B2 to B4, defined in B2) and column C the group
/// 1 (C2 to C3).
const SHARED: &str = concat!(
    r#"<sheetData><row r="2"><c r="B2"><f t="shared" ref="B2:B4" si="0">A2+$A$1</f><v>1</v></c>"#,
    r#"<c r="C2"><f t="shared" ref="C2:C3" si="1">A2*2</f><v>2</v></c></row>"#,
    r#"<row r="3"><c r="B3"><f t="shared" si="0"/><v>3</v></c><c r="C3"><f t="shared" si="1"/><v>4</v></c></row>"#,
    r#"<row r="4"><c r="B4"><f t="shared" si="0"/><v>5</v></c></row></sheetData>"#,
);

fn expression(wb: &Workbook, cell: &str) -> String {
    match wb.get_cell_value("Sheet1", cell).unwrap() {
        CellValue::Formula { expr, .. } => expr,
        value => panic!("{cell}: {value:?}"),
    }
}

#[test]
fn replacing_the_master_of_a_shared_formula_keeps_the_followers() {
    let bytes = package(SHARED);
    let mut edits: Vec<(String, BoxedEdit)> = Vec::new();
    for (name, write) in writes() {
        edits.push((
            name.to_string(),
            Box::new(move |wb| write(wb, CellValue::Number(7.0))),
        ));
        if name != "set_sheet_data_buffer" {
            // The buffer has no entry for an empty cell.
            edits.push((
                format!("{name}, cleared"),
                Box::new(move |wb| write(wb, CellValue::Empty)),
            ));
        }
    }
    edits.push((
        "set_cell_formula".to_string(),
        Box::new(|wb| wb.set_cell_formula("Sheet1", "B2", "1+1")),
    ));
    edits.push((
        "fill_formula".to_string(),
        Box::new(|wb| wb.fill_formula("Sheet1", "B1:B2", "Z1")),
    ));
    edits.push((
        "set_cell_rich_text".to_string(),
        Box::new(|wb| wb.set_cell_rich_text("Sheet1", "B2", vec![run("rich")])),
    ));

    for (name, edit) in edits {
        for mode in [ReadMode::Lazy, ReadMode::Eager] {
            let options = OpenOptions::new().read_mode(mode);
            let mut wb = Workbook::open_from_buffer_with_options(&bytes, &options).unwrap();
            // A read before the edit keeps an index of the shared formulas.
            assert_eq!(expression(&wb, "B4"), "A4+$A$1");
            edit(&mut wb).unwrap();
            let saved = wb.save_to_buffer().unwrap();
            assert_package_consistent(&saved);
            for wb in [wb, Workbook::open_from_buffer(&saved).unwrap()] {
                assert_eq!(expression(&wb, "B3"), "A3+$A$1", "{name}");
                assert_eq!(expression(&wb, "B4"), "A4+$A$1", "{name}");
                assert_eq!(expression(&wb, "C3"), "A3*2", "{name}");
            }
            let sheet = part_text(&saved, SHEET);
            assert!(!sheet.contains(r#"si="0""#), "{name}: {sheet}");
            assert_eq!(sheet.matches(r#"si="1""#).count(), 2, "{name}: {sheet}");
            assert!(sheet.contains("<v>5</v>"), "{name}: {sheet}");
        }
    }
}

#[test]
fn styling_a_master_or_replacing_a_follower_keeps_the_group_shared() {
    let mut wb = Workbook::open_from_buffer(&package(SHARED)).unwrap();
    wb.set_cell_style("Sheet1", "B2", 0).unwrap();
    wb.set_cell_value("Sheet1", "B3", 1.0).unwrap();
    wb.set_cell_values("Sheet1", vec![("C3".to_string(), CellValue::Empty)])
        .unwrap();
    assert_eq!(expression(&wb, "B4"), "A4+$A$1");
    let sheet = part_text(&wb.save_to_buffer().unwrap(), SHEET);
    assert_eq!(sheet.matches(r#"si="0""#).count(), 2, "{sheet}");
    assert_eq!(sheet.matches(r#"si="1""#).count(), 1, "{sheet}");
}

fn run(text: &str) -> RichTextRun {
    RichTextRun {
        text: text.to_string(),
        font: None,
        size: None,
        bold: false,
        italic: false,
        color: None,
    }
}

#[test]
fn text_length_is_counted_in_utf16_units_on_every_write() {
    let cached = |text: String| CellValue::Formula {
        expr: "A1".to_string(),
        result: Some(Box::new(CellValue::String(text))),
    };
    let rich = |text: String| {
        let half = text.char_indices().nth(5_000).unwrap().0;
        CellValue::RichString(vec![run(&text[..half]), run(&text[half..])])
    };
    let kinds: [(&str, &dyn Fn(String) -> CellValue); 3] = [
        ("text", &CellValue::String),
        ("rich", &rich),
        ("cached", &cached),
    ];
    // Three bytes and one unit, and four bytes and two units, per character.
    let accepted = ["\u{d55c}".repeat(11_000), "\u{1f600}".repeat(16_383)];
    let refused = [
        ("\u{d55c}".repeat(32_768), 32_768),
        ("\u{1f600}".repeat(16_384), 32_768),
    ];
    for (name, write) in writes() {
        for (kind, value) in kinds {
            if name == "set_sheet_data_buffer" && kind != "text" {
                // The buffer holds neither runs nor cached results.
                continue;
            }
            let mut wb = Workbook::new();
            for text in &accepted {
                let value = value(text.clone());
                write(&mut wb, value.clone()).unwrap_or_else(|e| panic!("{name} {kind}: {e}"));
                let stored = wb.get_cell_value("Sheet1", "B2").unwrap();
                assert!(stored.to_string() == value.to_string(), "{name} {kind}");
            }
            for (text, units) in &refused {
                let error = write(&mut wb, value(text.clone())).unwrap_err();
                assert!(
                    matches!(error, Error::CellValueTooLong { length, max: 32_767 } if length == *units),
                    "{name} {kind}: {error}"
                );
            }
        }
    }
}

#[test]
fn columns_are_written_in_order_and_never_overlap() {
    let mut wb = Workbook::new();
    wb.set_col_width("Sheet1", "D", 20.0).unwrap();
    wb.set_col_width("Sheet1", "A", 10.0).unwrap();
    wb.set_col_visible("Sheet1", "B", false).unwrap();
    assert_eq!(columns(&wb), ["1-1", "2-2", "4-4"]);

    // Setting one column of a span leaves the rest of the span as it was.
    let content = concat!(
        r#"<cols><col min="2" max="6" width="30" style="0" hidden="1" outlineLevel="2" customWidth="1"/>"#,
        r#"<col min="9" max="9" width="5" customWidth="1"/></cols><sheetData/>"#
    );
    let mut wb = Workbook::open_from_buffer(&package(content)).unwrap();
    wb.set_col_width("Sheet1", "D", 12.0).unwrap();
    wb.set_col_width("Sheet1", "H", 8.0).unwrap();
    assert_eq!(columns(&wb), ["2-3", "4-4", "5-6", "8-8", "9-9"]);
    for col in ["B", "C", "E", "F"] {
        assert_eq!(wb.get_col_width("Sheet1", col).unwrap(), Some(30.0));
        assert!(!wb.get_col_visible("Sheet1", col).unwrap());
        assert_eq!(wb.get_col_outline_level("Sheet1", col).unwrap(), 2);
    }
    assert_eq!(wb.get_col_width("Sheet1", "D").unwrap(), Some(12.0));
    assert!(!wb.get_col_visible("Sheet1", "D").unwrap());
}

/// The spans of the saved `<col>` elements, in document order.
fn columns(wb: &Workbook) -> Vec<String> {
    let sheet = part_text(&wb.save_to_buffer().unwrap(), SHEET);
    let attribute = |col: &str, name: &str| {
        let value = col.split_once(&format!(" {name}=\"")).unwrap().1;
        value.split_once('"').unwrap().0.to_string()
    };
    sheet
        .split("<col ")
        .skip(1)
        .map(|col| {
            let col = format!(" {col}");
            format!("{}-{}", attribute(&col, "min"), attribute(&col, "max"))
        })
        .collect()
}

#[test]
fn an_edit_of_a_row_limited_sheet_keeps_all_rows() {
    let mut full = Workbook::new();
    for row in 1..=100 {
        full.set_cell_value("Sheet1", &format!("A{row}"), row)
            .unwrap();
    }
    full.set_cell_formula("Sheet1", "B1", "SUM(A1:A100)")
        .unwrap();
    let bytes = full.save_to_buffer().unwrap();

    type Edit = fn(&mut Workbook) -> Result<()>;
    let edits: [(&str, Edit); 9] = [
        ("value", |wb| wb.set_cell_value("Sheet1", "C1", 1.0)),
        ("values", |wb| {
            wb.set_cell_values("Sheet1", vec![("C1".to_string(), 1.0.into())])
        }),
        ("data", |wb| {
            wb.set_sheet_data("Sheet1", vec![vec![1.0.into()]], 1, 3)
        }),
        ("style", |wb| wb.set_cell_style("Sheet1", "A1", 0)),
        ("column", |wb| wb.set_col_width("Sheet1", "A", 20.0)),
        // The first edit does not touch the worksheet model, the second does.
        ("comment", |wb| {
            let comment = CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Note".to_string(),
            };
            wb.add_comment("Sheet1", &comment)
        }),
        ("comment and value", |wb| {
            let comment = CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Note".to_string(),
            };
            wb.add_comment("Sheet1", &comment)?;
            assert_eq!(wb.get_rows("Sheet1")?.len(), 100);
            wb.set_cell_value("Sheet1", "C1", 1.0)?;
            wb.add_comment("Sheet1", &comment)
        }),
        ("calculation", Workbook::calculate_all),
        ("copy", |wb| wb.copy_sheet("Sheet1", "Copy").map(drop)),
    ];
    for mode in [ReadMode::Lazy, ReadMode::Eager] {
        let options = OpenOptions::new().read_mode(mode).sheet_rows(5);
        for read_first in [false, true] {
            for (name, edit) in edits {
                let label = format!("{name}, {mode:?}, read first: {read_first}");
                let mut wb = Workbook::open_from_buffer_with_options(&bytes, &options).unwrap();
                if read_first {
                    assert_eq!(wb.get_rows("Sheet1").unwrap().len(), 5, "{label}");
                    assert_eq!(streamed_rows(&wb), 5, "{label}");
                }
                edit(&mut wb).unwrap();
                assert_eq!(wb.get_rows("Sheet1").unwrap().len(), 100, "{label}");
                assert_eq!(streamed_rows(&wb), 100, "{label}");
                let saved = wb.save_to_buffer().unwrap();
                let saved = Workbook::open_from_buffer(&saved).unwrap();
                for sheet in saved.sheet_names() {
                    assert_eq!(saved.get_rows(sheet).unwrap().len(), 100, "{label} {sheet}");
                }
                if name == "calculation" {
                    let sum = saved.get_cell_value("Sheet1", "B1").unwrap();
                    assert!(
                        matches!(&sum, CellValue::Formula { result: Some(result), .. }
                            if **result == CellValue::Number(5_050.0)),
                        "{label}: {sum:?}"
                    );
                }
            }
        }
    }
}

fn streamed_rows(wb: &Workbook) -> usize {
    let mut reader = wb.open_sheet_reader("Sheet1").unwrap();
    let mut rows = 0;
    loop {
        let batch = reader.next_batch(64).unwrap();
        if batch.is_empty() {
            return rows;
        }
        rows += batch.len();
    }
}

#[test]
fn a_date_written_past_the_row_limit_finds_the_style_of_its_cell() {
    let mut full = Workbook::open_from_buffer(&styled_package(2)).unwrap();
    full.set_cell_value("Sheet1", "A1", 1.0).unwrap();
    let options = OpenOptions::new().sheet_rows(1);
    let bytes = full.save_to_buffer().unwrap();
    let mut wb = Workbook::open_from_buffer_with_options(&bytes, &options).unwrap();
    assert_eq!(style(&wb), None);
    wb.set_cell_value("Sheet1", "B2", CellValue::Date(45_306.0))
        .unwrap();
    assert_eq!(style(&wb), Some(3));
    let xfs = cell_xfs(&wb);
    assert!(
        xfs.contains(r#"<xf numFmtId="14" fontId="1" fillId="2""#),
        "{xfs}"
    );
}

#[test]
fn reading_each_follower_of_a_shared_formula_takes_linear_time() {
    const FOLLOWERS: u32 = 32_000;
    let mut rows = String::from(
        r#"<sheetData><row r="1"><c r="B1"><f t="shared" ref="B1:B32001" si="0">A1+$A$1</f></c></row>"#,
    );
    for row in 2..=FOLLOWERS + 1 {
        rows.push_str(&format!(
            r#"<row r="{row}"><c r="B{row}"><f t="shared" si="0"/></c></row>"#
        ));
    }
    rows.push_str("</sheetData>");
    let wb = Workbook::open_from_buffer(&package(&rows)).unwrap();
    let start = std::time::Instant::now();
    for row in 2..=FOLLOWERS + 1 {
        assert_eq!(expression(&wb, &format!("B{row}")), format!("A{row}+$A$1"));
    }
    // Scanning the sheet for each cell visits a billion cells, which takes
    // minutes in a debug build. One index takes well under a second.
    let elapsed = start.elapsed();
    assert!(elapsed.as_secs() < 10, "{elapsed:?}");
}
