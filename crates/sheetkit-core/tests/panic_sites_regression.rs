//! Regression tests for file-reachable panics in form-control VML parsing,
//! theme tint resolution, and drawing attachment on lazily opened sheets.

use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};

use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::error::Error;
use sheetkit_core::image::{ImageConfig, ImageFormat};
use sheetkit_core::shape::{ShapeConfig, ShapeType};
use sheetkit_core::slicer::SlicerConfig;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::workbook::Workbook;
use zip::write::SimpleFileOptions;

const VML_HEADER: &str = concat!(
    r##"<xml xmlns:v="urn:schemas-microsoft-com:vml""##,
    r##" xmlns:o="urn:schemas-microsoft-com:office:office""##,
    r##" xmlns:x="urn:schemas-microsoft-com:office:excel">"##,
);

fn parts(buffer: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let mut archive = zip::ZipArchive::new(Cursor::new(buffer)).unwrap();
    let mut output = BTreeMap::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        output.insert(entry.name().to_string(), bytes);
    }
    output
}

fn rezip(parts: &BTreeMap<String, Vec<u8>>) -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in parts {
        writer
            .start_file(name.as_str(), SimpleFileOptions::default())
            .unwrap();
        writer.write_all(bytes).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// Replace the text of the first part whose name contains `name_fragment`.
fn rewrite_part(buffer: &[u8], name_fragment: &str, rewrite: impl Fn(&str) -> String) -> Vec<u8> {
    let mut parts = parts(buffer);
    let (_, bytes) = parts
        .iter_mut()
        .find(|(name, _)| name.contains(name_fragment))
        .unwrap();
    *bytes = rewrite(std::str::from_utf8(bytes).unwrap()).into_bytes();
    rezip(&parts)
}

/// A workbook whose Sheet1 owns a legacy VML part replaced by `shapes`.
fn workbook_with_vml_shapes(shapes: &str) -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook
        .add_comment(
            "Sheet1",
            &CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Note".to_string(),
            },
        )
        .unwrap();
    let buffer = workbook.save_to_buffer().unwrap();
    rewrite_part(&buffer, "vmlDrawing", |_| {
        format!("{VML_HEADER}{shapes}</xml>")
    })
}

fn button_shape(client_data_body: &str) -> String {
    format!(
        r##"<v:shape id="_x0000_s1025" type="#_x0000_t201"><x:ClientData ObjectType="Button">{client_data_body}</x:ClientData></v:shape>"##
    )
}

fn comment(cell: &str) -> CommentConfig {
    CommentConfig {
        cell: cell.to_string(),
        author: "Author".to_string(),
        text: "Text".to_string(),
    }
}

#[test]
fn client_data_close_tag_before_open_tag_does_not_panic() {
    let buffer = workbook_with_vml_shapes(
        r##"<v:shape id="s1" type="#_x0000_t201"></x:ClientData> <x:ClientData ObjectType="Button"></v:shape>"##,
    );

    let mut workbook = Workbook::open_from_buffer(&buffer).unwrap();
    assert!(workbook.get_form_controls("Sheet1").unwrap().is_empty());

    let mut workbook = Workbook::open_from_buffer(&buffer).unwrap();
    workbook.add_comment("Sheet1", &comment("B5")).unwrap();
    workbook.save_to_buffer().unwrap();
}

#[test]
fn textbox_close_tag_before_open_tag_does_not_panic() {
    let buffer = workbook_with_vml_shapes(concat!(
        r##"<v:shape id="s1" type="#_x0000_t201"></v:textbox><v:textbox>x"##,
        r##"<x:ClientData ObjectType="Button"><x:Anchor>1,0,1,0,3,0,3,0</x:Anchor>"##,
        r##"</x:ClientData></v:shape>"##,
    ));

    let mut workbook = Workbook::open_from_buffer(&buffer).unwrap();
    let controls = workbook.get_form_controls("Sheet1").unwrap();
    assert_eq!(controls.len(), 1);
    assert_eq!(controls[0].cell, "B2");
    assert_eq!(controls[0].text, None);

    let mut workbook = Workbook::open_from_buffer(&buffer).unwrap();
    workbook.add_comment("Sheet1", &comment("B5")).unwrap();
}

#[test]
fn well_formed_control_text_and_anchor_still_parse() {
    let buffer = workbook_with_vml_shapes(concat!(
        r##"<v:shape id="_x0000_s1025" type="#_x0000_t201"><v:textbox><div>Run</div></v:textbox>"##,
        r##"<x:ClientData ObjectType="Button"><x:Anchor>1, 0, 1, 0, 3, 0, 3, 0</x:Anchor>"##,
        r##"</x:ClientData></v:shape>"##,
    ));

    let mut workbook = Workbook::open_from_buffer(&buffer).unwrap();
    let controls = workbook.get_form_controls("Sheet1").unwrap();
    assert_eq!(controls.len(), 1);
    assert_eq!(controls[0].cell, "B2");
    assert_eq!(controls[0].text.as_deref(), Some("Run"));
}

#[test]
fn overflowing_anchor_values_do_not_panic() {
    // An anchor at u32::MAX has no valid cell, so the control is dropped; the
    // i64 extremes overflow only the size computation, so the control stays.
    for (anchor, expected_controls) in [
        ("4294967295, 0, 4294967295, 0, 3, 0, 3, 0", 0),
        ("0, 0, 0, 0, 9223372036854775807, 0, 1, 0", 1),
        ("0, 0, 0, 0, 1, 0, 9223372036854775807, 0", 1),
        (
            "0, -9223372036854775808, 0, 0, 0, 9223372036854775807, 1, 0",
            1,
        ),
    ] {
        let buffer =
            workbook_with_vml_shapes(&button_shape(&format!("<x:Anchor>{anchor}</x:Anchor>")));

        let mut workbook = Workbook::open_from_buffer(&buffer).unwrap();
        let controls = workbook.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), expected_controls, "anchor {anchor}");

        let mut workbook = Workbook::open_from_buffer(&buffer).unwrap();
        workbook.add_comment("Sheet1", &comment("B5")).unwrap();
        workbook.save_to_buffer().unwrap();
    }
}

fn workbook_with_theme_colors(dk1_last_color: &str, accent1: &str) -> Workbook {
    let buffer = Workbook::new().save_to_buffer().unwrap();
    let buffer = rewrite_part(&buffer, "theme/theme1.xml", |xml| {
        xml.replace(
            r##"lastClr="000000""##,
            &format!(r##"lastClr="{dk1_last_color}""##),
        )
        .replace(r##"val="4472C4""##, &format!(r##"val="{accent1}""##))
    });
    Workbook::open_from_buffer(&buffer).unwrap()
}

#[test]
fn non_ascii_theme_colors_with_tint_do_not_panic() {
    let workbook = workbook_with_theme_colors("a\u{e9}aaa", "a\u{e9}bcd");

    assert_eq!(workbook.get_theme_color(1, Some(0.5)), None);
    assert_eq!(workbook.get_theme_color(4, Some(0.5)), None);
    assert_eq!(workbook.get_theme_color(4, Some(-0.5)), None);
    assert_eq!(workbook.get_theme_color(4, None), None);
    assert_eq!(
        workbook.get_theme_color(5, None),
        Some("FFED7D31".to_string())
    );
}

#[test]
fn malformed_ascii_theme_colors_are_dropped_and_valid_ones_kept() {
    let workbook = workbook_with_theme_colors("00000", "4472c4");

    assert_eq!(workbook.get_theme_color(1, None), None);
    assert_eq!(
        workbook.get_theme_color(4, None),
        Some("FF4472c4".to_string())
    );
    assert!(workbook.get_theme_color(4, Some(0.5)).is_some());
}

/// A workbook with a table on Sheet1 whose worksheet part no longer
/// deserializes, so lazy open succeeds and hydration fails later.
fn workbook_with_unparseable_sheet() -> Vec<u8> {
    let mut workbook = Workbook::new();
    for (cell, value) in [("A1", "Name"), ("B1", "Value"), ("A2", "x"), ("B2", "1")] {
        workbook.set_cell_value("Sheet1", cell, value).unwrap();
    }
    workbook
        .add_table(
            "Sheet1",
            &TableConfig {
                name: "Metrics".to_string(),
                display_name: "Metrics".to_string(),
                range: "A1:B2".to_string(),
                columns: ["Name", "Value"]
                    .into_iter()
                    .map(|name| TableColumn {
                        name: name.to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    })
                    .collect(),
                ..TableConfig::default()
            },
        )
        .unwrap();
    let buffer = workbook.save_to_buffer().unwrap();
    rewrite_part(&buffer, "worksheets/sheet1.xml", |xml| {
        let start = xml.find("<sheetData").unwrap();
        let end = xml.find("</sheetData>").unwrap() + "</sheetData>".len();
        format!("{}{}", &xml[..start], &xml[end..])
    })
}

fn assert_attach_fails_without_mutation(operation: impl Fn(&mut Workbook) -> Result<(), Error>) {
    let buffer = workbook_with_unparseable_sheet();
    let mut workbook = Workbook::open_from_buffer(&buffer).unwrap();
    let before = parts(&workbook.save_to_buffer().unwrap());

    let error = operation(&mut workbook).unwrap_err();
    assert!(matches!(error, Error::XmlDeserialize(_)), "{error:?}");

    let after = parts(&workbook.save_to_buffer().unwrap());
    assert_eq!(before, after);
}

#[test]
fn add_chart_on_unparseable_lazy_sheet_returns_error() {
    assert_attach_fails_without_mutation(|workbook| {
        workbook.add_chart(
            "Sheet1",
            "D2",
            "K12",
            &ChartConfig {
                chart_type: ChartType::Bar,
                title: None,
                series: vec![ChartSeries {
                    name: "Series".to_string(),
                    categories: "Sheet1!$A$2:$A$2".to_string(),
                    values: "Sheet1!$B$2:$B$2".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
    });
}

#[test]
fn add_image_on_unparseable_lazy_sheet_returns_error() {
    assert_attach_fails_without_mutation(|workbook| {
        workbook.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4e, 0x47],
                format: ImageFormat::Png,
                from_cell: "D2".to_string(),
                width_px: 20,
                height_px: 20,
            },
        )
    });
}

#[test]
fn add_shape_on_unparseable_lazy_sheet_returns_error() {
    assert_attach_fails_without_mutation(|workbook| {
        workbook.add_shape(
            "Sheet1",
            &ShapeConfig {
                shape_type: ShapeType::Rect,
                from_cell: "D2".to_string(),
                to_cell: "F5".to_string(),
                text: Some("Shape".to_string()),
                fill_color: None,
                line_color: None,
                line_width: None,
            },
        )
    });
}

#[test]
fn add_slicer_on_unparseable_lazy_sheet_returns_error() {
    let buffer = workbook_with_unparseable_sheet();
    let mut workbook = Workbook::open_from_buffer(&buffer).unwrap();
    let defined_names_before = workbook.get_all_defined_names().len();

    let error = workbook
        .add_slicer(
            "Sheet1",
            &SlicerConfig {
                name: "ValueSlicer".to_string(),
                cell: "F1".to_string(),
                table_name: "Metrics".to_string(),
                column_name: "Value".to_string(),
                caption: None,
                style: None,
                width: None,
                height: None,
                show_caption: None,
                column_count: None,
            },
        )
        .unwrap_err();
    assert!(matches!(error, Error::XmlDeserialize(_)), "{error:?}");

    // The anchor is validated before any slicer state is committed.
    assert!(workbook.get_slicers("Sheet1").unwrap().is_empty());
    assert_eq!(workbook.get_all_defined_names().len(), defined_names_before);
}
