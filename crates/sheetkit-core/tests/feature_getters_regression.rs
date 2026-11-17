//! Regression tests for feature getters: they must not copy shared payloads
//! without a budget, and hydration, comment lookup, picture getters and style
//! interning must not rescan file-sized tables per item or per call.

use std::io::{Cursor, Read, Write};
use std::time::{Duration, Instant};

use sheetkit_core::comment::CommentConfig;
use sheetkit_core::conditional::{ConditionalFormatRule, ConditionalFormatType, ConditionalStyle};
use sheetkit_core::error::Error;
use sheetkit_core::image::{ImageConfig, ImageFormat};
use sheetkit_core::style::{FontStyle, NumFmtStyle, Style};
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use sheetkit_core::{ResourceCategory, ResourceDimension};
use sheetkit_xml::styles::StyleSheet;
use sheetkit_xml::worksheet::WorksheetXml;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

/// Size of one shared payload. 66 references copy it 65 extra times, which
/// is 260 MiB of repeated output, above the 256 MiB getter budget.
const PAYLOAD_BYTES: usize = 4 * 1024 * 1024;
const OVER_BUDGET_REFERENCES: usize = 66;

fn read_parts(package: &[u8]) -> Vec<(String, Vec<u8>)> {
    let mut archive = ZipArchive::new(Cursor::new(package)).unwrap();
    (0..archive.len())
        .map(|i| {
            let mut entry = archive.by_index(i).unwrap();
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).unwrap();
            (entry.name().to_string(), bytes)
        })
        .collect()
}

fn write_parts(parts: &[(String, Vec<u8>)]) -> Vec<u8> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for (name, bytes) in parts {
        writer.start_file(name.as_str(), options).unwrap();
        writer.write_all(bytes).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// Rewrite the parts whose name satisfies `select` with `edit`, and append
/// `extra` parts.
fn edit_package(
    package: &[u8],
    select: impl Fn(&str) -> bool,
    edit: impl Fn(&str) -> String,
    extra: Vec<(String, Vec<u8>)>,
) -> Vec<u8> {
    let mut parts = read_parts(package);
    for (name, bytes) in &mut parts {
        if select(name) {
            *bytes = edit(&String::from_utf8(bytes.clone()).unwrap()).into_bytes();
        }
    }
    parts.extend(extra);
    write_parts(&parts)
}

fn eager_options() -> OpenOptions {
    OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad)
}

fn assert_output_budget_error(error: Error) {
    let metadata = error.resource_metadata().expect("resource limit error");
    assert_eq!(metadata.category(), ResourceCategory::Output);
    assert_eq!(metadata.dimension(), ResourceDimension::OutputBytes);
    assert_eq!(error.code(), "resource_limit_exceeded");
}

/// Repeat the first picture anchor of drawing1.xml `copies` times.
fn repeat_first_anchor(xml: &str, copies: usize) -> String {
    let (open, close) = if xml.contains("<xdr:oneCellAnchor") {
        ("<xdr:oneCellAnchor", "</xdr:oneCellAnchor>")
    } else {
        ("<xdr:twoCellAnchor", "</xdr:twoCellAnchor>")
    };
    let start = xml.find(open).unwrap();
    let end = xml[start..].find(close).unwrap() + start + close.len();
    let anchor = &xml[start..end];
    format!("{}{}{}", &xml[..start], anchor.repeat(copies), &xml[end..])
}

/// A package whose one image is referenced by `copies` anchors at A1.
fn shared_picture_package(image_bytes: usize, copies: usize) -> Vec<u8> {
    let mut wb = Workbook::new();
    let mut data = vec![0u8; image_bytes];
    data[..8].copy_from_slice(&[0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
    wb.add_image(
        "Sheet1",
        &ImageConfig {
            data,
            format: ImageFormat::Png,
            from_cell: "A1".to_string(),
            width_px: 10,
            height_px: 10,
        },
    )
    .unwrap();
    edit_package(
        &wb.save_to_buffer().unwrap(),
        |name| name == "xl/drawings/drawing1.xml",
        |xml| repeat_first_anchor(xml, copies),
        Vec::new(),
    )
}

#[test]
fn get_pictures_rejects_repeated_shared_media_in_both_modes() {
    let package = shared_picture_package(PAYLOAD_BYTES, OVER_BUDGET_REFERENCES);
    let lazy = Workbook::open_from_buffer(&package).unwrap();
    assert_eq!(
        lazy.get_picture_cells("Sheet1").unwrap().len(),
        OVER_BUDGET_REFERENCES
    );
    assert_output_budget_error(lazy.get_pictures("Sheet1", "A1").unwrap_err());
    let eager = Workbook::open_from_buffer_with_options(&package, &eager_options()).unwrap();
    assert_output_budget_error(eager.get_pictures("Sheet1", "A1").unwrap_err());
}

#[test]
fn get_pictures_keeps_shared_media_within_budget() {
    let package = shared_picture_package(PAYLOAD_BYTES, 3);
    for wb in [
        Workbook::open_from_buffer(&package).unwrap(),
        Workbook::open_from_buffer_with_options(&package, &eager_options()).unwrap(),
    ] {
        let pictures = wb.get_pictures("Sheet1", "A1").unwrap();
        assert_eq!(pictures.len(), 3);
        assert!(pictures.iter().all(|p| p.data.len() == PAYLOAD_BYTES));
    }
}

#[test]
fn get_comments_rejects_one_long_author_shared_by_many_comments() {
    let author = "A".repeat(PAYLOAD_BYTES);
    let mut wb = Workbook::new();
    for row in 1..=OVER_BUDGET_REFERENCES {
        wb.add_comment(
            "Sheet1",
            &CommentConfig {
                cell: format!("A{row}"),
                author: author.clone(),
                text: "x".to_string(),
            },
        )
        .unwrap();
    }
    let package = wb.save_to_buffer().unwrap();
    for options in [OpenOptions::new(), eager_options()] {
        let mut reopened = Workbook::open_from_buffer_with_options(&package, &options).unwrap();
        assert_output_budget_error(reopened.get_comments("Sheet1").unwrap_err());
    }

    let mut small = Workbook::new();
    for row in 1..=3 {
        small
            .add_comment(
                "Sheet1",
                &CommentConfig {
                    cell: format!("A{row}"),
                    author: author.clone(),
                    text: "x".to_string(),
                },
            )
            .unwrap();
    }
    let comments = small.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 3);
    assert!(comments.iter().all(|c| c.author == author));
}

#[test]
fn get_threaded_comments_rejects_one_long_person_name_shared_by_many() {
    let author = "P".repeat(PAYLOAD_BYTES);
    let mut wb = Workbook::new();
    for row in 1..=OVER_BUDGET_REFERENCES {
        wb.add_threaded_comment(
            "Sheet1",
            &format!("A{row}"),
            &ThreadedCommentInput {
                author: author.clone(),
                text: "x".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
    }
    // A new workbook is trusted, so its getters have no repeated-output
    // budget; the untrusted copy opened below enforces it.
    assert_eq!(wb.trust(), sheetkit_core::Trust::Trusted);
    // One cell copies the name once and stays within the budget.
    let one = wb.get_threaded_comments_by_cell("Sheet1", "A1").unwrap();
    assert_eq!(one.len(), 1);
    assert_eq!(one[0].author, author);
    let package = wb.save_to_buffer().unwrap();
    let reopened = Workbook::open_from_buffer(&package).unwrap();
    assert_output_budget_error(reopened.get_threaded_comments("Sheet1").unwrap_err());
}

#[test]
fn get_conditional_formats_rejects_one_large_dxf_shared_by_many_rules() {
    let marker = "SharedFontMarker";
    let rule = ConditionalFormatRule {
        rule_type: ConditionalFormatType::Expression {
            formula: "TRUE".to_string(),
        },
        format: Some(ConditionalStyle {
            font: Some(FontStyle {
                name: Some(marker.to_string()),
                ..FontStyle::default()
            }),
            ..ConditionalStyle::default()
        }),
        priority: None,
        stop_if_true: false,
    };
    let mut wb = Workbook::new();
    wb.set_conditional_format("Sheet1", "A1", &vec![rule; OVER_BUDGET_REFERENCES])
        .unwrap();
    let package = wb.save_to_buffer().unwrap();
    // Point every rule at dxf 0 and make that dxf's font name 4 MiB.
    let long_name = "F".repeat(PAYLOAD_BYTES);
    let package = edit_package(
        &package,
        |name| name == "xl/worksheets/sheet1.xml",
        |xml| {
            let mut out = xml.to_string();
            for id in 1..OVER_BUDGET_REFERENCES {
                out = out.replace(&format!("dxfId=\"{id}\""), "dxfId=\"0\"");
            }
            out
        },
        Vec::new(),
    );
    let package = edit_package(
        &package,
        |name| name == "xl/styles.xml",
        |xml| xml.replacen(marker, &long_name, 1),
        Vec::new(),
    );
    let reopened = Workbook::open_from_buffer(&package).unwrap();
    assert_output_budget_error(reopened.get_conditional_formats("Sheet1").unwrap_err());
}

/// A package with `drawings` tiny deferred drawing parts and a Sheet1 rels
/// part holding `relationships` drawing relationships, all but the first to
/// a part that does not exist.
fn many_drawings_many_rels_package(drawings: usize, relationships: usize) -> Vec<u8> {
    let package = Workbook::new().save_to_buffer().unwrap();
    let mut rels = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>"#,
    );
    for i in 1..relationships {
        rels.push_str(&format!(
            r#"<Relationship Id="r{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/missing.xml"/>"#
        ));
    }
    rels.push_str("</Relationships>");
    let drawing = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"></xdr:wsDr>"#;
    let mut extra = vec![(
        "xl/worksheets/_rels/sheet1.xml.rels".to_string(),
        rels.into_bytes(),
    )];
    for i in 1..=drawings {
        extra.push((format!("xl/drawings/drawing{i}.xml"), drawing.to_vec()));
    }
    edit_package(
        &package,
        |name| name == "[Content_Types].xml",
        |xml| {
            xml.replacen(
                "</Types>",
                r#"<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>"#,
                1,
            )
        },
        extra,
    )
}

#[test]
fn hydrating_drawings_is_linear_in_relationships() {
    let package = many_drawings_many_rels_package(500, 50_000);
    let mut wb = Workbook::open_from_buffer(&package).unwrap();
    let started = Instant::now();
    wb.insert_rows("Sheet1", 1, 1).unwrap();
    let elapsed = started.elapsed();
    // About 25 million relationship resolutions before the fix (tens of
    // seconds); one pass over 50,000 relationships after it.
    assert!(
        elapsed < Duration::from_secs(10),
        "insert_rows took {elapsed:?}"
    );
    let saved = wb.save_to_buffer().unwrap();
    let names: Vec<String> = read_parts(&saved).into_iter().map(|(n, _)| n).collect();
    assert!(names.iter().any(|n| n == "xl/drawings/drawing1.xml"));
}

#[test]
fn hydration_links_each_sheet_to_its_own_drawing() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    for (sheet, cell) in [("Sheet1", "B2"), ("Sheet2", "C3")] {
        wb.add_image(
            sheet,
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A],
                format: ImageFormat::Png,
                from_cell: cell.to_string(),
                width_px: 5,
                height_px: 5,
            },
        )
        .unwrap();
    }
    let package = wb.save_to_buffer().unwrap();
    let mut lazy = Workbook::open_from_buffer(&package).unwrap();
    // A structural edit hydrates the deferred drawings.
    lazy.insert_rows("Sheet1", 100, 1).unwrap();
    assert_eq!(lazy.get_picture_cells("Sheet1").unwrap(), vec!["B2"]);
    assert_eq!(lazy.get_picture_cells("Sheet2").unwrap(), vec!["C3"]);
    assert_eq!(lazy.get_pictures("Sheet2", "C3").unwrap().len(), 1);
}

/// A package with `comments` threaded comments whose person ID matches none
/// of `persons` equal-length person IDs.
fn unmatched_threaded_comments_package(comments: usize, persons: usize) -> Vec<u8> {
    let mut wb = Workbook::new();
    wb.add_threaded_comment(
        "Sheet1",
        "A1",
        &ThreadedCommentInput {
            author: "Seed".to_string(),
            text: "x".to_string(),
            parent_id: None,
        },
    )
    .unwrap();
    let package = wb.save_to_buffer().unwrap();
    let ns = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
    let mut person_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><personList xmlns="{ns}">"#
    );
    for i in 0..persons {
        person_xml.push_str(&format!(
            r#"<person displayName="p" id="{{00000000-0000-0000-0000-{i:012}}}"/>"#
        ));
    }
    person_xml.push_str("</personList>");
    let mut tc_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><ThreadedComments xmlns="{ns}">"#
    );
    for i in 0..comments {
        tc_xml.push_str(&format!(
            r#"<threadedComment ref="A1" dT="2020-01-01T00:00:00.00" personId="{{00000000-0000-0000-0000-999999999999}}" id="{{10000000-0000-0000-0000-{i:012}}}"><text>x</text></threadedComment>"#
        ));
    }
    tc_xml.push_str("</ThreadedComments>");
    let package = edit_package(
        &package,
        |name| name.starts_with("xl/persons/"),
        |_| person_xml.clone(),
        Vec::new(),
    );
    edit_package(
        &package,
        |name| name.starts_with("xl/threadedComments/"),
        |_| tc_xml.clone(),
        Vec::new(),
    )
}

#[test]
fn get_threaded_comments_is_linear_in_comments_and_persons() {
    let package = unmatched_threaded_comments_package(40_000, 40_000);
    let wb = Workbook::open_from_buffer(&package).unwrap();
    let started = Instant::now();
    let comments = wb.get_threaded_comments("Sheet1").unwrap();
    let by_cell = wb.get_threaded_comments_by_cell("Sheet1", "A1").unwrap();
    let elapsed = started.elapsed();
    assert_eq!(comments.len(), 40_000);
    assert_eq!(by_cell.len(), 40_000);
    assert!(comments.iter().all(|c| c.author.is_empty()));
    // 1.6 billion person ID comparisons per call before the fix.
    assert!(elapsed < Duration::from_secs(5), "getters took {elapsed:?}");
}

#[test]
fn first_person_with_an_id_names_the_author() {
    let mut wb = Workbook::new();
    wb.add_threaded_comment(
        "Sheet1",
        "B2",
        &ThreadedCommentInput {
            author: "First".to_string(),
            text: "x".to_string(),
            parent_id: None,
        },
    )
    .unwrap();
    let package = wb.save_to_buffer().unwrap();
    let package = edit_package(
        &package,
        |name| name.starts_with("xl/persons/"),
        |xml| {
            let start = xml.find("<person ").unwrap();
            let end = xml[start..].find("/>").unwrap() + start + 2;
            let duplicate = xml[start..end].replace("First", "Second");
            format!("{}{}{}", &xml[..end], duplicate, &xml[end..])
        },
        Vec::new(),
    );
    let reopened = Workbook::open_from_buffer(&package).unwrap();
    let comments = reopened.get_threaded_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].author, "First");
}

/// A package with `anchors` picture anchors in one column, one per row.
fn many_picture_cells_package(anchors: usize) -> Vec<u8> {
    let mut wb = Workbook::new();
    wb.add_image(
        "Sheet1",
        &ImageConfig {
            data: vec![0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A],
            format: ImageFormat::Png,
            from_cell: "A1".to_string(),
            width_px: 5,
            height_px: 5,
        },
    )
    .unwrap();
    edit_package(
        &wb.save_to_buffer().unwrap(),
        |name| name == "xl/drawings/drawing1.xml",
        |xml| {
            let repeated = repeat_first_anchor(xml, 1);
            let start = repeated.find("<xdr:from>").unwrap();
            let (open, close) = if repeated.contains("<xdr:oneCellAnchor") {
                ("<xdr:oneCellAnchor", "</xdr:oneCellAnchor>")
            } else {
                ("<xdr:twoCellAnchor", "</xdr:twoCellAnchor>")
            };
            let a = repeated.find(open).unwrap();
            let b = repeated.find(close).unwrap() + close.len();
            assert!(a < start && start < b);
            let anchor = &repeated[a..b];
            let mut body = String::new();
            for row in 0..anchors {
                body.push_str(&anchor.replacen(
                    "<xdr:row>0</xdr:row>",
                    &format!("<xdr:row>{row}</xdr:row>"),
                    1,
                ));
            }
            format!("{}{}{}", &repeated[..a], body, &repeated[b..])
        },
        Vec::new(),
    )
}

#[test]
fn lazy_picture_getters_do_not_reparse_the_drawing_per_call() {
    let package = many_picture_cells_package(4_000);
    let wb = Workbook::open_from_buffer(&package).unwrap();
    let cells = wb.get_picture_cells("Sheet1").unwrap();
    assert_eq!(cells.len(), 4_000);
    let started = Instant::now();
    for cell in cells.iter().take(1_000) {
        assert_eq!(wb.get_pictures("Sheet1", cell).unwrap().len(), 1);
    }
    let elapsed = started.elapsed();
    // Each call parsed the whole 4,000-anchor drawing before the fix.
    assert!(
        elapsed < Duration::from_secs(10),
        "1,000 getPictures calls took {elapsed:?}"
    );
}

#[test]
fn cached_lazy_drawing_view_follows_later_mutations() {
    let package = many_picture_cells_package(2);
    let mut lazy = Workbook::open_from_buffer(&package).unwrap();
    let mut eager = Workbook::open_from_buffer_with_options(&package, &eager_options()).unwrap();
    assert_eq!(lazy.get_picture_cells("Sheet1").unwrap(), vec!["A1", "A2"]);
    assert_eq!(lazy.get_pictures("Sheet1", "A2").unwrap().len(), 1);
    // A structural edit hydrates the deferred drawing; afterwards the lazy
    // workbook must answer like an eagerly loaded one, not from its earlier
    // parse.
    for wb in [&mut lazy, &mut eager] {
        wb.insert_rows("Sheet1", 1, 2).unwrap();
    }
    let cells = eager.get_picture_cells("Sheet1").unwrap();
    assert_eq!(lazy.get_picture_cells("Sheet1").unwrap(), cells);
    for cell in ["A1", "A2", "A3", "A4"] {
        assert_eq!(
            lazy.get_pictures("Sheet1", cell).unwrap().len(),
            eager.get_pictures("Sheet1", cell).unwrap().len(),
            "{cell}"
        );
    }
}

/// Style table size just above the bound `add_style` scans
/// (twice the 65,430 cell format limit).
const OVERSIZED_STYLE_TABLE: usize = 2 * 65_430 + 1;

#[test]
fn add_style_refuses_to_scan_an_oversized_font_table() {
    let mut ss = StyleSheet::default();
    let font = ss.fonts.fonts[0].clone();
    ss.fonts.fonts = vec![font; OVERSIZED_STYLE_TABLE];
    let before_xfs = ss.cell_xfs.xfs.len();
    let with_font = Style {
        font: Some(FontStyle {
            name: Some("Arial".to_string()),
            ..FontStyle::default()
        }),
        ..Style::default()
    };
    match sheetkit_core::style::add_style(&mut ss, &with_font) {
        Err(Error::CellStylesExceeded { max }) => assert_eq!(max, OVERSIZED_STYLE_TABLE - 1),
        other => panic!("expected CellStylesExceeded, got {other:?}"),
    }
    assert_eq!(ss.fonts.fonts.len(), OVERSIZED_STYLE_TABLE);
    assert_eq!(ss.cell_xfs.xfs.len(), before_xfs);
    // A style that does not touch the font table is unaffected.
    let with_num_fmt = Style {
        num_fmt: Some(NumFmtStyle::Builtin(2)),
        ..Style::default()
    };
    assert!(sheetkit_core::style::add_style(&mut ss, &with_num_fmt).is_ok());
}

#[test]
fn custom_number_formats_refuse_to_scan_an_oversized_dxf_table() {
    let mut ss = StyleSheet {
        dxfs: Some(sheetkit_xml::styles::Dxfs {
            count: None,
            dxfs: vec![
                sheetkit_xml::styles::Dxf {
                    font: None,
                    num_fmt: None,
                    fill: None,
                    border: None,
                };
                OVERSIZED_STYLE_TABLE
            ],
        }),
        ..StyleSheet::default()
    };
    let custom = Style {
        num_fmt: Some(NumFmtStyle::Custom("0.000".to_string())),
        ..Style::default()
    };
    assert!(matches!(
        sheetkit_core::style::add_style(&mut ss, &custom),
        Err(Error::CellStylesExceeded { .. })
    ));
    assert!(ss.num_fmts.is_none());

    let mut ws = WorksheetXml::default();
    let rule = ConditionalFormatRule {
        rule_type: ConditionalFormatType::Expression {
            formula: "TRUE".to_string(),
        },
        format: Some(ConditionalStyle {
            num_fmt: Some(NumFmtStyle::Custom("0.000".to_string())),
            ..ConditionalStyle::default()
        }),
        priority: None,
        stop_if_true: false,
    };
    assert!(matches!(
        sheetkit_core::conditional::set_conditional_format(&mut ws, &mut ss, "A1", &[rule]),
        Err(Error::CellStylesExceeded { .. })
    ));
    assert!(ws.conditional_formatting.is_empty());
    assert_eq!(ss.dxfs.as_ref().unwrap().dxfs.len(), OVERSIZED_STYLE_TABLE);
}
