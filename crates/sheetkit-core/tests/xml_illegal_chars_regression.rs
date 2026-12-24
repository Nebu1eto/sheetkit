//! Regression tests for XML-illegal characters and `_xHHHH_` escapes on save
//! and open.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::doc_props::{AppProperties, CustomPropertyValue, DocProperties};
use sheetkit_core::error::Error;
use sheetkit_core::hyperlink::HyperlinkType;
use sheetkit_core::raw_transfer::{sheet_formula_cells, sheet_to_raw_buffer};
use sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2;
use sheetkit_core::rich_text::RichTextRun;
use sheetkit_core::shape::{ShapeConfig, ShapeType};
use sheetkit_core::sst::SharedStringTable;
use sheetkit_core::style::{FontStyle, NumFmtStyle, Style};
use sheetkit_core::threaded_comment::{PersonInput, ThreadedCommentInput};
use sheetkit_core::traversal::TraversalOptions;
use sheetkit_core::validation::{DataValidationConfig, ValidationType};
use sheetkit_core::workbook::Workbook;
use sheetkit_xml::worksheet::WorksheetXml;
use support::package::{part_text, parts, with_part};

/// XML 1.0 `Char` production.
fn is_xml_char(ch: char) -> bool {
    matches!(ch, '\t' | '\n' | '\r')
        || matches!(ch as u32, 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF)
}

fn xml_parts(bytes: &[u8]) -> Vec<(String, String)> {
    let is_xml = |name: &String| {
        [".xml", ".rels", ".vml"]
            .iter()
            .any(|end| name.ends_with(end))
    };
    parts(bytes)
        .into_iter()
        .filter(|(name, _)| is_xml(name))
        .map(|(name, content)| (name, String::from_utf8(content).unwrap()))
        .collect()
}

/// Assert the XML 1.0 properties a strict parser checks and quick-xml does
/// not: every character is a legal `Char`, no raw carriage return remains
/// (parsers normalize it), and attribute values hold no raw tab or line feed.
fn assert_strict_xml(name: &str, xml: &str) {
    if let Some(bad) = xml.chars().find(|ch| !is_xml_char(*ch)) {
        panic!("{name} contains the XML-illegal character {bad:?}");
    }
    assert!(!xml.contains('\r'), "{name} contains a raw carriage return");
    let mut reader = quick_xml::Reader::from_str(xml);
    loop {
        match reader.read_event() {
            Ok(quick_xml::events::Event::Start(element))
            | Ok(quick_xml::events::Event::Empty(element)) => {
                for attribute in element.attributes() {
                    let attribute = attribute.unwrap_or_else(|error| panic!("{name}: {error}"));
                    assert!(
                        !attribute.value.contains(['\t', '\n']),
                        "{name} has raw white space in attribute {:?}",
                        attribute.key.as_ref()
                    );
                }
            }
            Ok(quick_xml::events::Event::Eof) => break,
            Ok(_) => {}
            Err(error) => panic!("{name} is not well-formed: {error}"),
        }
    }
}

fn assert_package_strict(bytes: &[u8]) {
    for (name, xml) in xml_parts(bytes) {
        assert_strict_xml(&name, &xml);
    }
}

/// Write `payload` into the string sinks of a new workbook.
fn workbook_with_payload(payload: &str) -> Workbook {
    let p = payload;
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", p).unwrap();
    wb.set_cell_formula("Sheet1", "A3", &format!("\"{p}\""))
        .unwrap();
    wb.set_cell_rich_text(
        "Sheet1",
        "A4",
        vec![RichTextRun {
            text: p.to_string(),
            font: Some(p.to_string()),
            size: None,
            bold: true,
            italic: false,
            color: None,
        }],
    )
    .unwrap();
    wb.add_comment(
        "Sheet1",
        &CommentConfig {
            cell: "B1".into(),
            author: p.into(),
            text: p.into(),
        },
    )
    .unwrap();
    wb.add_person(&PersonInput {
        display_name: p.into(),
        user_id: Some(p.into()),
        provider_id: Some(p.into()),
    });
    wb.add_threaded_comment(
        "Sheet1",
        "B2",
        &ThreadedCommentInput {
            author: p.into(),
            text: p.into(),
            parent_id: None,
        },
    )
    .unwrap();
    // External targets with control characters are rejected on write, so
    // only the remaining characters reach the saved target.
    let external: String = p.chars().filter(|ch| !ch.is_control()).collect();
    wb.set_cell_hyperlink(
        "Sheet1",
        "C1",
        HyperlinkType::External(external),
        Some(p),
        Some(p),
    )
    .unwrap();
    wb.set_cell_hyperlink(
        "Sheet1",
        "C2",
        HyperlinkType::Internal(p.into()),
        Some(p),
        Some(p),
    )
    .unwrap();
    wb.set_defined_name("GoodName", p, None, Some(p)).unwrap();
    wb.add_data_validation(
        "Sheet1",
        &DataValidationConfig {
            sqref: "D1:D5".into(),
            validation_type: ValidationType::Custom,
            operator: None,
            formula1: Some(p.into()),
            formula2: None,
            allow_blank: true,
            error_style: None,
            error_title: Some(p.into()),
            error_message: Some(p.into()),
            prompt_title: Some(p.into()),
            prompt_message: Some(p.into()),
            show_input_message: true,
            show_error_message: true,
        },
    )
    .unwrap();
    wb.set_header_footer("Sheet1", Some(p), Some(p)).unwrap();
    wb.set_doc_props(DocProperties {
        title: Some(p.into()),
        creator: Some(p.into()),
        ..Default::default()
    });
    wb.set_app_props(AppProperties {
        company: Some(p.into()),
        ..Default::default()
    });
    wb.set_custom_property(p, CustomPropertyValue::String(p.into()));
    wb.add_chart(
        "Sheet1",
        "M1",
        "R10",
        &ChartConfig {
            chart_type: ChartType::Col,
            title: Some(p.into()),
            series: vec![ChartSeries {
                name: p.into(),
                categories: p.into(),
                values: p.into(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: true,
            view_3d: None,
        },
    )
    .unwrap();
    wb.add_shape(
        "Sheet1",
        &ShapeConfig {
            shape_type: ShapeType::Rect,
            from_cell: "M12".into(),
            to_cell: "O15".into(),
            text: Some(p.into()),
            fill_color: None,
            line_color: None,
            line_width: Some(1.0),
        },
    )
    .unwrap();
    let style = wb
        .add_style(&Style {
            font: Some(FontStyle {
                name: Some(p.into()),
                ..Default::default()
            }),
            num_fmt: Some(NumFmtStyle::Custom(format!("\"{p}\""))),
            ..Default::default()
        })
        .unwrap();
    wb.set_cell_style("Sheet1", "A1", style).unwrap();
    let mut sw = wb.new_stream_writer("Streamed").unwrap();
    sw.write_row(
        1,
        &[
            CellValue::String(p.into()),
            CellValue::Formula {
                expr: p.into(),
                result: None,
            },
        ],
    )
    .unwrap();
    wb.apply_stream_writer(sw).unwrap();
    wb
}

#[test]
fn hostile_characters_in_every_sink_save_strict_xml() {
    for payload in [
        "x\u{1}y\u{b}z",
        "x\u{0}y",
        "x\u{fffe}y\u{ffff}z",
        "\u{1b}[31mred",
    ] {
        let wb = workbook_with_payload(payload);
        let rejected = Workbook::new()
            .set_cell_hyperlink(
                "Sheet1",
                "C1",
                HyperlinkType::External(payload.into()),
                None,
                None,
            )
            .is_err();
        assert_eq!(
            rejected,
            payload.chars().any(char::is_control),
            "{payload:?}"
        );
        let saved = wb.save_to_buffer().unwrap();
        assert_package_strict(&saved);

        // Cell and comment text are ST_Xstring: the characters survive as
        // _xHHHH_ escapes and read back unchanged, on every read path.
        let sst = part_text(&saved, "xl/sharedStrings.xml");
        assert!(sst.contains("_x00") || sst.contains("_xFFF"), "{sst}");
        let mut reopened = Workbook::open_from_buffer(&saved).unwrap();
        assert_eq!(
            reopened.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String(payload.to_string())
        );
        assert_eq!(
            reopened.get_cell_value("Streamed", "A1").unwrap(),
            CellValue::String(payload.to_string())
        );
        let mut reader = reopened.open_sheet_reader("Streamed").unwrap();
        let rows = reader.next_batch(10).unwrap();
        assert_eq!(rows[0].cells[0].1, CellValue::String(payload.to_string()));
        drop(reader);
        let comments = reopened.get_comments("Sheet1").unwrap();
        assert_eq!(comments[0].text, payload);

        // Other fields have no escape form; the characters are removed.
        let stripped: String = payload.chars().filter(|ch| is_xml_char(*ch)).collect();
        assert_eq!(
            reopened.get_doc_props().title.as_deref(),
            Some(stripped.as_str())
        );
        let link = reopened
            .get_cell_hyperlink("Sheet1", "C1")
            .unwrap()
            .unwrap();
        assert_eq!(link.tooltip.as_deref(), Some(stripped.as_str()));
        let styles = part_text(&saved, "xl/styles.xml");
        let format_code = format!("formatCode=\"&quot;{stripped}&quot;\"");
        assert!(styles.contains(&format_code), "{styles}");

        // A second save of the reopened workbook stays strict as well.
        assert_package_strict(&reopened.save_to_buffer().unwrap());
    }
}

#[test]
fn white_space_survives_conforming_parsers() {
    let text = "line1\r\nline2\rline3\ttab";
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", text).unwrap();
    wb.set_cell_hyperlink(
        "Sheet1",
        "B1",
        HyperlinkType::External("https://example.com/".into()),
        Some("display"),
        Some(text),
    )
    .unwrap();
    let saved = wb.save_to_buffer().unwrap();
    assert_package_strict(&saved);
    assert!(part_text(&saved, "xl/sharedStrings.xml").contains("line1&#13;\nline2&#13;line3\ttab"));
    assert!(part_text(&saved, "xl/worksheets/sheet1.xml")
        .contains("tooltip=\"line1&#13;&#10;line2&#13;line3&#9;tab\""));

    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        reopened.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String(text.to_string())
    );
    let link = reopened
        .get_cell_hyperlink("Sheet1", "B1")
        .unwrap()
        .unwrap();
    assert_eq!(link.tooltip.as_deref(), Some(text));
}

#[test]
fn literal_escape_sequences_round_trip() {
    let text = "lit_x0041_ and _x000D_ end";
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", text).unwrap();
    wb.add_comment(
        "Sheet1",
        &CommentConfig {
            cell: "B1".into(),
            author: "author".into(),
            text: text.into(),
        },
    )
    .unwrap();
    let mut sw = wb.new_stream_writer("Streamed").unwrap();
    sw.write_row(1, &[CellValue::String(text.into())]).unwrap();
    wb.apply_stream_writer(sw).unwrap();
    let saved = wb.save_to_buffer().unwrap();

    let escaped = "lit_x005F_x0041_ and _x005F_x000D_ end";
    assert!(part_text(&saved, "xl/sharedStrings.xml").contains(escaped));
    assert!(part_text(&saved, "xl/comments1.xml").contains(escaped));
    assert!(part_text(&saved, "xl/worksheets/sheet2.xml").contains(escaped));

    let mut reopened = Workbook::open_from_buffer(&saved).unwrap();
    for sheet in ["Sheet1", "Streamed"] {
        assert_eq!(
            reopened.get_cell_value(sheet, "A1").unwrap(),
            CellValue::String(text.to_string())
        );
    }
    assert_eq!(reopened.get_comments("Sheet1").unwrap()[0].text, text);
}

#[test]
fn escapes_written_by_excel_are_decoded_on_every_read_path() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "PLAIN").unwrap();
    wb.set_cell_value("Sheet1", "A2", "SPACED").unwrap();
    wb.add_comment(
        "Sheet1",
        &CommentConfig {
            cell: "B1".into(),
            author: "author".into(),
            text: "NOTE".into(),
        },
    )
    .unwrap();
    let mut sw = wb.new_stream_writer("Streamed").unwrap();
    sw.write_row(1, &[CellValue::String("INLINE".into())])
        .unwrap();
    wb.apply_stream_writer(sw).unwrap();
    let saved = wb.save_to_buffer().unwrap();

    let sst = part_text(&saved, "xl/sharedStrings.xml")
        .replace(">PLAIN<", ">_x0041__x000D_<")
        .replace("<t>SPACED</t>", "<t xml:space=\"preserve\"> _x0042_</t>");
    let saved = with_part(&saved, "xl/sharedStrings.xml", sst);
    let comments = part_text(&saved, "xl/comments1.xml").replace(">NOTE<", ">n_x0043_<");
    let saved = with_part(&saved, "xl/comments1.xml", comments);
    let sheet =
        part_text(&saved, "xl/worksheets/sheet2.xml").replace(">INLINE<", ">_x0044__x005F_x0045_<");
    let saved = with_part(&saved, "xl/worksheets/sheet2.xml", sheet);

    let mut reopened = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        reopened.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("A\r".to_string())
    );
    assert_eq!(
        reopened.get_cell_value("Sheet1", "A2").unwrap(),
        CellValue::String(" B".to_string())
    );
    assert_eq!(reopened.get_comments("Sheet1").unwrap()[0].text, "nC");
    assert_eq!(
        reopened.get_cell_value("Streamed", "A1").unwrap(),
        CellValue::String("D_x0045_".to_string())
    );
    let mut reader = reopened.open_sheet_reader("Streamed").unwrap();
    let rows = reader.next_batch(10).unwrap();
    assert_eq!(
        rows[0].cells[0].1,
        CellValue::String("D_x0045_".to_string())
    );
}

/// Sheet XML as Excel 16.118 writes it for text results that hold control
/// characters. A4 follows the form Excel uses for the same text in shared strings.
const EXCEL_TEXT_RESULTS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="str"><f>"x"&amp;CHAR(13)&amp;"y"</f><v>x_x000D_y</v></c></row><row r="2"><c r="A2" t="str"><f>IFERROR(_xlfn.UNICHAR(2),"ERR")</f><v>_x0002_</v></c></row><row r="3"><c r="A3" t="str"><f>"plain"&amp;"_x"</f><v>plain_x</v></c></row><row r="4"><c r="A4" t="str"><f>"a_"&amp;"x000D_b"</f><v>a_x005F_x000D_b</v></c></row></sheetData></worksheet>"#;

/// The texts of [`EXCEL_TEXT_RESULTS`], from A1 down.
const TEXT_RESULTS: [&str; 4] = ["x\ry", "\u{2}", "plain_x", "a_x000D_b"];

/// The text of a formula cell's result.
fn result_text(value: &CellValue) -> &str {
    match value {
        CellValue::Formula {
            result: Some(result),
            ..
        } => match result.as_ref() {
            CellValue::String(text) => text,
            other => panic!("not a text result: {other:?}"),
        },
        other => panic!("not a formula with a result: {other:?}"),
    }
}

/// Assert that both readers give [`TEXT_RESULTS`] for column A of `sheet`.
fn assert_text_results(wb: &Workbook, sheet: &str) {
    let rows = wb.get_rows(sheet).unwrap();
    let mut reader = wb.open_sheet_reader(sheet).unwrap();
    let streamed = reader.next_batch(10).unwrap();
    for (index, text) in TEXT_RESULTS.iter().enumerate() {
        let cell = wb
            .get_cell_value(sheet, &format!("A{}", index + 1))
            .unwrap();
        assert_eq!(result_text(&cell), *text);
        assert_eq!(result_text(&rows[index].1[0].1), *text);
        assert_eq!(result_text(&streamed[index].cells[0].1), *text);
    }
}

#[test]
fn text_results_of_formulas_are_decoded_and_encoded() {
    let saved = Workbook::new().save_to_buffer().unwrap();
    let saved = with_part(
        &saved,
        "xl/worksheets/sheet1.xml",
        EXCEL_TEXT_RESULTS.to_string(),
    );
    let mut wb = Workbook::open_from_buffer(&saved).unwrap();
    assert_text_results(&wb, "Sheet1");

    // The edit makes SheetKit write the sheet again.
    wb.set_cell_value("Sheet1", "C1", "edit").unwrap();
    let resaved = wb.save_to_buffer().unwrap();
    let xml = part_text(&resaved, "xl/worksheets/sheet1.xml");
    assert_strict_xml("sheet1.xml", &xml);
    for value in ["_x0002_", "plain_x", "a_x005F_x000D_b"] {
        assert!(xml.contains(&format!("<v>{value}</v>")), "{xml}");
    }
    let mut reopened = Workbook::open_from_buffer(&resaved).unwrap();
    assert_text_results(&reopened, "Sheet1");

    // Calculated results are the same texts and are stored in the same way.
    reopened
        .set_cell_formula("Sheet1", "A2", "CHAR(2)")
        .unwrap();
    reopened.calculate_all().unwrap();
    assert_text_results(&reopened, "Sheet1");
    let calculated = reopened.save_to_buffer().unwrap();
    let xml = part_text(&calculated, "xl/worksheets/sheet1.xml");
    assert!(xml.contains("<v>_x0002_</v>"), "{xml}");
    assert_text_results(&Workbook::open_from_buffer(&calculated).unwrap(), "Sheet1");
}

#[test]
fn streamed_text_results_of_formulas_are_encoded() {
    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("Streamed").unwrap();
    for (index, text) in TEXT_RESULTS.iter().enumerate() {
        let formula = CellValue::Formula {
            expr: "B1".to_string(),
            result: Some(Box::new(CellValue::String(text.to_string()))),
        };
        sw.write_row(index as u32 + 1, &[formula]).unwrap();
    }
    wb.apply_stream_writer(sw).unwrap();
    let saved = wb.save_to_buffer().unwrap();
    let xml = part_text(&saved, "xl/worksheets/sheet2.xml");
    assert_strict_xml("sheet2.xml", &xml);
    assert!(xml.contains("<v>_x0002_</v>"), "{xml}");
    assert!(xml.contains("<v>a_x005F_x000D_b</v>"), "{xml}");
    assert_text_results(&Workbook::open_from_buffer(&saved).unwrap(), "Streamed");
}

/// Excel reads LEN("a_x000D_b") in a file as 3, and writes a carriage return in a
/// formula like that.
#[test]
fn formula_texts_are_decoded_and_encoded() {
    const LENGTHS: [(&str, &str, f64); 3] = [
        ("LEN(\"a_x000D_b\")", "LEN(\"a\rb\")", 3.0),
        ("LEN(\"a_x0002_b\")", "LEN(\"a\u{2}b\")", 3.0),
        ("LEN(\"a_x005F_x000D_b\")", "LEN(\"a_x000D_b\")", 9.0),
    ];
    let check = |wb: &Workbook, sheet: &str| {
        for (row, (_, text, length)) in (1..).zip(LENGTHS) {
            let cell = format!("A{row}");
            let CellValue::Formula { expr, .. } = wb.get_cell_value(sheet, &cell).unwrap() else {
                panic!("{cell} holds no formula");
            };
            assert_eq!(expr, text, "{sheet}!{cell}");
            let value = wb.evaluate_formula(sheet, &cell).unwrap();
            assert_eq!(value, CellValue::Number(length), "{sheet}!{cell}");
        }
    };
    let rows: String = (1..)
        .zip(LENGTHS)
        .map(|(row, (stored, ..))| {
            format!(r#"<row r="{row}"><c r="A{row}"><f>{stored}</f></c></row>"#)
        })
        .collect();
    let saved = Workbook::new().save_to_buffer().unwrap();
    let part = "xl/worksheets/sheet1.xml";
    let xml = part_text(&saved, part);
    let (head, rest) = xml.split_once("<sheetData").unwrap();
    let tail = rest
        .split_once("</sheetData>")
        .map_or_else(|| rest.split_once("/>").unwrap().1, |(_, tail)| tail);
    let xml = format!("{head}<sheetData>{rows}</sheetData>{tail}");
    let mut wb = Workbook::open_from_buffer(&with_part(&saved, part, xml)).unwrap();
    check(&wb, "Sheet1");

    // SheetKit writes the sheet again, and another one row by row.
    let mut writer = wb.new_stream_writer("Streamed").unwrap();
    for (row, (_, text, _)) in (1..).zip(LENGTHS) {
        let formula = CellValue::Formula {
            expr: text.to_string(),
            result: None,
        };
        writer.write_row(row, &[formula]).unwrap();
    }
    wb.apply_stream_writer(writer).unwrap();
    wb.set_cell_value("Sheet1", "C1", "edit").unwrap();
    let saved = wb.save_to_buffer().unwrap();
    for part in [part, "xl/worksheets/sheet2.xml"] {
        let xml = part_text(&saved, part);
        assert_strict_xml(part, &xml);
        for (stored, ..) in &LENGTHS[1..] {
            let stored = stored.replace('"', "&quot;");
            let plain = xml.replace("&quot;", "\"").replace('"', "&quot;");
            assert!(plain.contains(&stored), "{stored} in {xml}");
        }
    }
    let wb = Workbook::open_from_buffer(&saved).unwrap();
    check(&wb, "Sheet1");
    check(&wb, "Streamed");
}

#[test]
fn raw_transfer_gives_decoded_text_results() {
    let mut sheet: WorksheetXml = quick_xml::de::from_str(EXCEL_TEXT_RESULTS).unwrap();
    for row in &mut sheet.sheet_data.rows {
        row.cells[0].col = 1;
    }
    let sst = SharedStringTable::new();
    let formulas = sheet_formula_cells(&sheet, &sst, &[], TraversalOptions::default(), 0).unwrap();
    let results: Vec<&str> = formulas
        .iter()
        .map(|cell| result_text(&cell.value))
        .collect();
    assert_eq!(results, TEXT_RESULTS);

    // A buffer holds the text of a cell with t="str" only if it has no formula.
    for row in &mut sheet.sheet_data.rows {
        row.cells[0].f = None;
    }
    for buffer in [
        sheet_to_raw_buffer(&sheet, &sst).unwrap(),
        sheet_to_raw_buffer_v2(&sheet, &sst).unwrap(),
    ] {
        let holds = |text: &str| {
            buffer
                .windows(text.len())
                .any(|window| window == text.as_bytes())
        };
        for text in TEXT_RESULTS {
            assert!(holds(text), "{text:?}");
        }
        assert!(!holds("x_x000D_y") && !holds("_x005F_"));
    }
}

#[test]
fn forbidden_character_references_are_not_written_back_raw() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "AQQB").unwrap();
    wb.add_comment(
        "Sheet1",
        &CommentConfig {
            cell: "B1".into(),
            author: "author".into(),
            text: "CQQD".into(),
        },
    )
    .unwrap();
    let mut sw = wb.new_stream_writer("Streamed").unwrap();
    sw.write_row(1, &[CellValue::String("EQQF".into())])
        .unwrap();
    wb.apply_stream_writer(sw).unwrap();
    let saved = wb.save_to_buffer().unwrap();
    let saved = with_part(
        &saved,
        "xl/sharedStrings.xml",
        part_text(&saved, "xl/sharedStrings.xml").replace("QQ", "&#1;"),
    );
    let saved = with_part(
        &saved,
        "xl/comments1.xml",
        part_text(&saved, "xl/comments1.xml").replace("QQ", "&#xFFFE;"),
    );
    let saved = with_part(
        &saved,
        "xl/worksheets/sheet2.xml",
        part_text(&saved, "xl/worksheets/sheet2.xml").replace("QQ", "&#xB;"),
    );

    let mut wb = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("A\u{1}B".to_string())
    );
    assert_eq!(wb.get_comments("Sheet1").unwrap()[0].text, "C\u{fffe}D");
    assert_eq!(
        wb.get_cell_value("Streamed", "A1").unwrap(),
        CellValue::String("E\u{b}F".to_string())
    );
    // Edit both sheets so SheetKit regenerates every part that holds the text.
    wb.set_cell_value("Sheet1", "Z1", "edit").unwrap();
    wb.set_cell_value("Streamed", "Z1", "edit").unwrap();
    wb.add_comment(
        "Sheet1",
        &CommentConfig {
            cell: "B2".into(),
            author: "author".into(),
            text: "second".into(),
        },
    )
    .unwrap();
    let resaved = wb.save_to_buffer().unwrap();
    for name in [
        "xl/sharedStrings.xml",
        "xl/comments1.xml",
        "xl/worksheets/sheet1.xml",
        "xl/worksheets/sheet2.xml",
    ] {
        assert_strict_xml(name, &part_text(&resaved, name));
    }

    let mut reopened = Workbook::open_from_buffer(&resaved).unwrap();
    assert_eq!(
        reopened.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("A\u{1}B".to_string())
    );
    assert_eq!(
        reopened.get_comments("Sheet1").unwrap()[0].text,
        "C\u{fffe}D"
    );
    assert_eq!(
        reopened.get_cell_value("Streamed", "A1").unwrap(),
        CellValue::String("E\u{b}F".to_string())
    );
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
fn rich_text_length_is_bounded_like_plain_text() {
    let mut wb = Workbook::new();
    let half = "x".repeat(20_000);
    let error = wb
        .set_cell_rich_text("Sheet1", "A1", vec![run(&half), run(&half)])
        .unwrap_err();
    assert!(
        matches!(
            error,
            Error::CellValueTooLong {
                length: 40_000,
                max: 32_767
            }
        ),
        "{error:?}"
    );
    let error = wb
        .set_cell_values(
            "Sheet1",
            vec![(
                "A2".to_string(),
                CellValue::RichString(vec![run(&half), run(&half)]),
            )],
        )
        .unwrap_err();
    assert!(matches!(error, Error::CellValueTooLong { .. }), "{error:?}");
    wb.set_cell_rich_text("Sheet1", "A3", vec![run(&half), run(&"y".repeat(12_767))])
        .unwrap();
}

#[test]
fn error_values_must_be_excel_error_tokens() {
    let mut wb = Workbook::new();
    for value in ["#N/A", "#DIV/0!", "#VALUE!", "#SPILL!"] {
        wb.set_cell_value("Sheet1", "A1", CellValue::Error(value.to_string()))
            .unwrap();
    }
    let bogus = || CellValue::Error("x\u{1}<not an error>".to_string());
    let is_rejected = |result: sheetkit_core::error::Result<()>| matches!(result, Err(Error::InvalidArgument(message)) if message.contains("error token"));
    assert!(is_rejected(wb.set_cell_value("Sheet1", "A2", bogus())));
    assert!(is_rejected(wb.set_cell_value(
        "Sheet1",
        "A3",
        CellValue::Formula {
            expr: "1/0".to_string(),
            result: Some(Box::new(bogus())),
        },
    )));
    assert!(is_rejected(
        wb.set_cell_values("Sheet1", vec![("A4".to_string(), bogus())])
    ));
    assert!(is_rejected(wb.set_sheet_data(
        "Sheet1",
        vec![vec![bogus()]],
        5,
        1
    )));
    let buffer =
        sheetkit_core::raw_transfer_write::cells_to_raw_buffer(&[(1, vec![(1, bogus())])]).unwrap();
    assert!(matches!(
        sheetkit_core::raw_transfer_write::raw_buffer_to_validated_cell_transfer(&buffer, 6, 1),
        Err(Error::InvalidArgument(message)) if message.contains("error token")
    ));
    let mut sw = wb.new_stream_writer("Streamed").unwrap();
    assert!(is_rejected(sw.write_row(1, &[bogus()])));
    assert_eq!(wb.get_cell_value("Sheet1", "A2").unwrap(), CellValue::Empty);
}
