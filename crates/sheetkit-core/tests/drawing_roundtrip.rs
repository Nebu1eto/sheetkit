//! Drawings that were read from a file: every edit keeps what it does not
//! change, in every read mode.

use std::collections::{BTreeMap, BTreeSet};
use std::time::{Duration, Instant};

use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};
use sheetkit_core::error::Error;
use sheetkit_core::image::{ImageConfig, ImageFormat};
use sheetkit_core::shape::{ShapeConfig, ShapeType};
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};

mod support;

use support::package::{
    assert_package_consistent, part_text, parts, relationships, rezip, with_part,
};
use support::rich_fixture::{rich_workbook, DRAWING_SHEET};
use support::xml_inventory::losses;

const DRAWING: &str = "xl/drawings/drawing1.xml";
const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// Open `bytes` in every mode and hand the workbook to `check`.
fn in_every_mode(bytes: &[u8], mut check: impl FnMut(&str, Workbook)) {
    for (name, read_mode, aux_parts) in [
        ("lazy", ReadMode::Lazy, AuxParts::Deferred),
        ("eager", ReadMode::Eager, AuxParts::Deferred),
        ("eager-aux", ReadMode::Eager, AuxParts::EagerLoad),
    ] {
        let options = OpenOptions::new().read_mode(read_mode).aux_parts(aux_parts);
        let workbook = Workbook::open_from_buffer_with_options(bytes, &options)
            .unwrap_or_else(|error| panic!("{name}: {error}"));
        check(name, workbook);
    }
}

fn save(workbook: &Workbook) -> Vec<u8> {
    let bytes = workbook.save_to_buffer().unwrap();
    assert_package_consistent(&bytes);
    bytes
}

fn image(cell: &str, data: &[u8]) -> ImageConfig {
    ImageConfig {
        data: data.to_vec(),
        format: ImageFormat::Png,
        from_cell: cell.to_string(),
        width_px: 20,
        height_px: 10,
    }
}

fn shape(from: &str, to: &str) -> ShapeConfig {
    ShapeConfig {
        shape_type: ShapeType::Rect,
        from_cell: from.to_string(),
        to_cell: to.to_string(),
        text: Some("Status".to_string()),
        fill_color: None,
        line_color: None,
        line_width: None,
    }
}

fn chart() -> ChartConfig {
    ChartConfig {
        chart_type: ChartType::Col,
        title: None,
        series: vec![ChartSeries {
            name: "Sales".to_string(),
            categories: "Sheet1!$A$2:$A$4".to_string(),
            values: "Sheet1!$B$2:$B$4".to_string(),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: false,
        view_3d: None,
    }
}

/// A saved workbook with a chart at E2 and pictures at B2 and H20.
fn chart_and_two_images() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.add_chart("Sheet1", "E2", "L15", &chart()).unwrap();
    workbook.add_image("Sheet1", &image("B2", b"one")).unwrap();
    workbook.add_image("Sheet1", &image("H20", b"two")).unwrap();
    save(&workbook)
}

fn anchor_count(drawing: &str) -> usize {
    ["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"]
        .iter()
        .map(|name| drawing.matches(&format!("</xdr:{name}>")).count())
        .sum()
}

/// The `id` of every `cNvPr` element.
fn object_ids(drawing: &str) -> Vec<String> {
    drawing
        .split("cNvPr id=\"")
        .skip(1)
        .map(|rest| rest[..rest.find('"').unwrap()].to_string())
        .collect()
}

/// `col,row` of every `from` and `to` marker, in document order.
fn markers(drawing: &str) -> Vec<(u32, u32)> {
    let numbers = |name: &str| -> Vec<u32> {
        drawing
            .split(&format!("<xdr:{name}>"))
            .skip(1)
            .map(|rest| rest[..rest.find('<').unwrap()].parse().unwrap())
            .collect()
    };
    numbers("col").into_iter().zip(numbers("row")).collect()
}

fn marker(name: &str, (col, row): (u32, u32)) -> String {
    format!("<xdr:{name}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{name}>")
}

fn picture_anchor(attributes: &str, from: (u32, u32), id: u32, blip: &str) -> String {
    format!(
        "<xdr:twoCellAnchor{attributes}>{}{}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"{id}\" name=\"Picture {id}\"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip {blip}/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"190500\" cy=\"95250\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>",
        marker("from", from),
        marker("to", (from.0 + 2, from.1 + 2)),
    )
}

/// A workbook with one image part whose drawing holds `anchors`. The image has
/// the relationship `rId1`; `rId8` and `rId9` are external.
fn drawing_with(anchors: &str) -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.add_image("Sheet1", &image("A1", b"png")).unwrap();
    let bytes = save(&workbook);
    let drawing = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<xdr:wsDr xmlns:xdr=\"{XDR}\" xmlns:a=\"{A}\" xmlns:r=\"{R}\">{anchors}</xdr:wsDr>"
    );
    let rels = part_text(&bytes, "xl/drawings/_rels/drawing1.xml.rels").replace(
        "</Relationships>",
        &format!(
            "<Relationship Id=\"rId8\" Type=\"{R}/image\" Target=\"file:///C:/logo.png\" TargetMode=\"External\"/><Relationship Id=\"rId9\" Type=\"{R}/hyperlink\" Target=\"https://example.com/\" TargetMode=\"External\"/></Relationships>"
        ),
    );
    let bytes = with_part(&bytes, DRAWING, drawing);
    with_part(&bytes, "xl/drawings/_rels/drawing1.xml.rels", rels)
}

/// The fixture sheet with nothing but its drawing: `copy_sheet` refuses the
/// slicer part and the notes. The frame of the slicer stays in the drawing.
fn rich_drawing_alone() -> Vec<u8> {
    let bytes = rich_workbook();
    let sheet = part_text(&bytes, "xl/worksheets/sheet3.xml");
    let end = sheet.find("<legacyDrawing").unwrap();
    let bytes = with_part(
        &bytes,
        "xl/worksheets/sheet3.xml",
        format!("{}</worksheet>", &sheet[..end]),
    );
    let rels_path = "xl/worksheets/_rels/sheet3.xml.rels";
    let mut rels = part_text(&bytes, rels_path);
    for target in ["slicer1.xml", "vmlDrawing4.vml", "comments2.xml"] {
        let at = rels.find(target).unwrap();
        let start = rels[..at].rfind("<Relationship ").unwrap();
        let end = at + rels[at..].find("/>").unwrap() + 2;
        rels.replace_range(start..end, "");
    }
    with_part(&bytes, rels_path, rels)
}

/// What `output` lacks of the first drawing of `input`.
fn drawing_losses(input: &[u8], output: &[u8]) -> Vec<String> {
    losses(&parts(input), &parts(output), true)
        .into_iter()
        .filter(|((part, _), _)| part == DRAWING)
        .map(|((_, location), detail)| format!("{location}: {detail}"))
        .collect()
}

#[test]
fn objects_added_after_reopening_join_the_existing_ones() {
    in_every_mode(&chart_and_two_images(), |mode, mut workbook| {
        workbook
            .add_image("Sheet1", &image("B20", b"three"))
            .unwrap();
        workbook.add_shape("Sheet1", &shape("N1", "P4")).unwrap();
        workbook
            .add_chart("Sheet1", "E30", "L40", &chart())
            .unwrap();
        let bytes = save(&workbook);

        let drawing = part_text(&bytes, DRAWING);
        assert_eq!(anchor_count(&drawing), 6, "{mode}");
        let ids = object_ids(&drawing);
        assert_eq!(ids.len(), 6);
        assert_eq!(ids.iter().collect::<BTreeSet<_>>().len(), 6, "{ids:?}");
        in_every_mode(&bytes, |_, reopened| {
            assert_eq!(
                reopened.get_picture_cells("Sheet1").unwrap(),
                ["B2", "H20", "B20"]
            );
            for (cell, data) in [("B2", &b"one"[..]), ("H20", b"two"), ("B20", b"three")] {
                let pictures = reopened.get_pictures("Sheet1", cell).unwrap();
                assert_eq!(pictures.len(), 1);
                assert_eq!(pictures[0].data, data);
                assert_eq!((pictures[0].width_px, pictures[0].height_px), (20, 10));
            }
        });
        let mut reopened = Workbook::open_from_buffer(&bytes).unwrap();
        reopened.delete_chart("Sheet1", "E2").unwrap();
        reopened.delete_chart("Sheet1", "E30").unwrap();
    });
}

#[test]
fn objects_can_be_deleted_after_reopening() {
    in_every_mode(&chart_and_two_images(), |mode, mut workbook| {
        workbook.delete_picture("Sheet1", "B2").unwrap();
        assert!(matches!(
            workbook.delete_picture("Sheet1", "B2"),
            Err(Error::PictureNotFound { .. })
        ));
        assert!(matches!(
            workbook.delete_chart("Sheet1", "H20"),
            Err(Error::ChartNotFound { .. })
        ));
        workbook.delete_chart("Sheet1", "E2").unwrap();
        assert_eq!(workbook.get_picture_cells("Sheet1").unwrap(), ["H20"]);
        let names: BTreeSet<String> = parts(&save(&workbook)).into_keys().collect();
        assert!(names.contains("xl/media/image2.png"), "{mode}: {names:?}");
        assert!(!names.contains("xl/media/image1.png"), "{mode}");
        assert!(!names.contains("xl/charts/chart1.xml"), "{mode}");

        // The last object takes the drawing with it.
        workbook.delete_picture("Sheet1", "H20").unwrap();
        let bytes = save(&workbook);
        let names: BTreeSet<String> = parts(&bytes).into_keys().collect();
        assert!(!names.iter().any(|name| name.contains("drawing")), "{mode}");
        assert!(!part_text(&bytes, "xl/worksheets/sheet1.xml").contains("<drawing"));
        assert!(!part_text(&bytes, "[Content_Types].xml").contains("drawing"));

        workbook.add_image("Sheet1", &image("C3", b"new")).unwrap();
        assert_eq!(anchor_count(&part_text(&save(&workbook), DRAWING)), 1);
    });
}

#[test]
fn copy_sheet_copies_the_drawing_text() {
    let source = rich_drawing_alone();
    let original = part_text(&source, DRAWING);
    in_every_mode(&source, |mode, mut workbook| {
        workbook.copy_sheet(DRAWING_SHEET, "Copy").unwrap();
        let bytes = workbook.save_to_buffer().unwrap();
        let saved = parts(&bytes);
        assert_eq!(part_text(&bytes, DRAWING), original, "{mode}");
        assert_eq!(part_text(&bytes, "xl/drawings/drawing2.xml"), original);
        let copied = relationships(&saved, "xl/drawings/drawing2.xml");
        assert_eq!(copied.len(), 2);
        for relationship in copied {
            assert!(saved.contains_key(&relationship.target), "{relationship:?}");
        }
        let reopened = Workbook::open_from_buffer(&bytes).unwrap();
        assert_eq!(reopened.get_picture_cells("Copy").unwrap(), ["B2"]);
    });
}

#[test]
fn a_drawing_without_parts_can_be_copied() {
    let mut workbook = Workbook::new();
    workbook.add_shape("Sheet1", &shape("B2", "C4")).unwrap();
    in_every_mode(&save(&workbook), |mode, mut workbook| {
        workbook.copy_sheet("Sheet1", "Copy").unwrap();
        let bytes = save(&workbook);
        assert_eq!(
            part_text(&bytes, "xl/drawings/drawing2.xml"),
            part_text(&bytes, DRAWING),
            "{mode}"
        );
    });
}

#[test]
fn every_edit_keeps_what_excel_wrote() {
    let input = rich_workbook();
    let original = part_text(&input, DRAWING);
    in_every_mode(&input, |mode, mut workbook| {
        workbook
            .add_shape(DRAWING_SHEET, &shape("A20", "B22"))
            .unwrap();
        workbook
            .add_image(DRAWING_SHEET, &image("K20", b"new"))
            .unwrap();
        let output = save(&workbook);
        assert_eq!(drawing_losses(&input, &output), [""; 0], "{mode}");
        let drawing = part_text(&output, DRAWING);
        assert_eq!(anchor_count(&drawing), anchor_count(&original) + 2);
        // The ids of the source end at 9.
        assert!(drawing.contains("cNvPr id=\"10\"") && drawing.contains("cNvPr id=\"11\""));

        // Everything but the deleted anchor stays byte for byte.
        workbook.delete_picture(DRAWING_SHEET, "K20").unwrap();
        workbook.delete_picture(DRAWING_SHEET, "B2").unwrap();
        let start = original.find("<xdr:twoCellAnchor").unwrap();
        let end = original.find("</xdr:twoCellAnchor>").unwrap() + "</xdr:twoCellAnchor>".len();
        let rest = original[end..].replace("</xdr:wsDr>", "");
        let drawing = part_text(&save(&workbook), DRAWING);
        assert!(drawing.starts_with(&original[..start]), "{mode}");
        assert!(drawing.contains(&rest), "{mode}");
        assert_eq!(anchor_count(&drawing), anchor_count(&original));
        assert!(matches!(
            workbook.delete_picture(DRAWING_SHEET, "B2"),
            Err(Error::PictureNotFound { .. })
        ));
    });
}

#[test]
fn deleting_a_slicer_removes_only_its_frame() {
    let input = rich_workbook();
    let original = part_text(&input, DRAWING);
    let start = original.find("<mc:AlternateContent").unwrap();
    let end = original.find("</mc:AlternateContent>").unwrap() + "</mc:AlternateContent>".len();
    let expected = format!("{}{}", &original[..start], &original[end..]);
    in_every_mode(&input, |mode, mut workbook| {
        workbook.delete_slicer(DRAWING_SHEET, "Region").unwrap();
        assert_eq!(part_text(&save(&workbook), DRAWING), expected, "{mode}");
    });

    // The frame inside the anchor, as Excel writes it for tables, and a drawing
    // without relationships.
    let slicer = "http://schemas.microsoft.com/office/drawing/2010/slicer";
    let frame = format!(
        "<xdr:twoCellAnchor editAs=\"oneCell\">{}{}<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:sle15=\"http://schemas.microsoft.com/office/drawing/2012/slicer\" Requires=\"sle15\"><xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"5\" name=\"Region\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"{slicer}\"><sle:slicer xmlns:sle=\"{slicer}\" name=\"Region\"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback/></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>",
        marker("from", (1, 1)),
        marker("to", (3, 9)),
    );
    let mut shapes = Workbook::new();
    shapes.add_shape("Sheet1", &shape("H1", "I3")).unwrap();
    let shapes = part_text(&save(&shapes), DRAWING);
    let mut package = parts(&input);
    package.insert(
        DRAWING.to_string(),
        shapes
            .replace("</xdr:wsDr>", &format!("{frame}</xdr:wsDr>"))
            .into_bytes(),
    );
    package.remove("xl/drawings/_rels/drawing1.xml.rels");
    in_every_mode(&rezip(&package), |mode, mut workbook| {
        workbook.delete_slicer(DRAWING_SHEET, "Region").unwrap();
        let bytes = workbook.save_to_buffer().unwrap();
        assert_eq!(part_text(&bytes, DRAWING), shapes, "{mode}");
    });
}

#[test]
fn a_shared_relationship_stays_until_its_last_user_goes() {
    let anchors = picture_anchor("", (1, 1), 2, "r:embed=\"rId1\"")
        + &picture_anchor("", (6, 1), 3, "r:embed=\"rId1\" cstate=\"print\"")
        + &picture_anchor("", (1, 9), 4, "r:link=\"rId8\"");
    let input = drawing_with(&anchors);
    in_every_mode(&input, |mode, mut workbook| {
        assert_eq!(workbook.get_picture_cells("Sheet1").unwrap(), ["B2", "G2"]);
        workbook.delete_picture("Sheet1", "B2").unwrap();
        let bytes = save(&workbook);
        let pictures = Workbook::open_from_buffer(&bytes)
            .unwrap()
            .get_pictures("Sheet1", "G2")
            .unwrap();
        assert_eq!(pictures.len(), 1, "{mode}");
        assert_eq!(pictures[0].data, b"png");

        workbook.delete_picture("Sheet1", "G2").unwrap();
        // A linked picture has no data to list but can be deleted.
        workbook.delete_picture("Sheet1", "B10").unwrap();
        let saved = parts(&save(&workbook));
        assert!(!saved.contains_key("xl/media/image1.png"), "{mode}");
        assert!(!saved.contains_key(DRAWING), "{mode}");
    });
}

#[test]
fn pictures_in_a_group_belong_to_the_group() {
    let picture = picture_anchor("", (1, 1), 3, "r:embed=\"rId1\"");
    let start = picture.find("<xdr:pic>").unwrap();
    let end = picture.find("</xdr:pic>").unwrap();
    let grouped = format!(
        "{}<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"2\" name=\"Group 1\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>{}</xdr:pic></xdr:grpSp>{}",
        &picture[..start],
        &picture[start..end],
        &picture[end + "</xdr:pic>".len()..]
    );
    in_every_mode(&drawing_with(&grouped), |mode, mut workbook| {
        assert!(workbook.get_picture_cells("Sheet1").unwrap().is_empty());
        assert!(
            matches!(
                workbook.delete_picture("Sheet1", "B2"),
                Err(Error::PictureNotFound { .. })
            ),
            "{mode}"
        );
        assert!(part_text(&save(&workbook), DRAWING).contains(&grouped));
    });
}

#[test]
fn an_invalid_object_leaves_no_drawing() {
    let blank = save(&Workbook::new());
    in_every_mode(&blank, |mode, mut workbook| {
        assert!(workbook
            .add_shape("Sheet1", &shape("A1", "nowhere"))
            .is_err());
        let mut wide = shape("A1", "B2");
        wide.line_width = Some(f64::NAN);
        assert!(workbook.add_shape("Sheet1", &wide).is_err());
        assert!(workbook
            .add_chart("Sheet1", "A1", "nowhere", &chart())
            .is_err());
        assert!(workbook
            .add_image("Sheet1", &image("nowhere", b"x"))
            .is_err());
        assert_eq!(workbook.save_to_buffer().unwrap(), blank, "{mode}");
    });
}

/// Two sheets with a chart each. The first chart has a style, colors and an
/// embedded workbook, and the second one shares its colors.
fn charts_with_companions() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Other").unwrap();
    for sheet in ["Sheet1", "Other"] {
        workbook.add_chart(sheet, "D2", "K12", &chart()).unwrap();
    }
    let mut package = parts(&save(&workbook));
    let ms = "http://schemas.microsoft.com/office/2011/relationships";
    let rels = |entries: &[(&str, &str)]| {
        let entries: String = entries
            .iter()
            .enumerate()
            .map(|(index, (kind, target))| {
                format!("<Relationship Id=\"rId{index}\" Type=\"{kind}\" Target=\"{target}\"/>")
            })
            .collect();
        format!("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{entries}</Relationships>").into_bytes()
    };
    let style = format!("{ms}/chartStyle");
    let colors = format!("{ms}/chartColorStyle");
    let embedded = format!("{R}/package");
    package.insert(
        "xl/charts/_rels/chart1.xml.rels".to_string(),
        rels(&[
            (&style, "style1.xml"),
            (&colors, "colors1.xml"),
            (&embedded, "../embeddings/Book1.xlsx"),
        ]),
    );
    package.insert(
        "xl/charts/_rels/chart2.xml.rels".to_string(),
        rels(&[(&colors, "/xl/charts/colors1.xml")]),
    );
    let cs = "http://schemas.microsoft.com/office/drawing/2012/chartStyle";
    for (path, root) in [("style1", "chartStyle"), ("colors1", "colorStyle")] {
        package.insert(
            format!("xl/charts/{path}.xml"),
            format!("<cs:{root} xmlns:cs=\"{cs}\" id=\"1\"/>").into_bytes(),
        );
    }
    package.insert("xl/embeddings/Book1.xlsx".to_string(), b"book".to_vec());
    let types = String::from_utf8(package.remove("[Content_Types].xml").unwrap()).unwrap();
    let types = types.replace(
        "</Types>",
        "<Default Extension=\"xlsx\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\"/><Override PartName=\"/xl/charts/style1.xml\" ContentType=\"application/vnd.ms-office.chartstyle+xml\"/><Override PartName=\"/xl/charts/colors1.xml\" ContentType=\"application/vnd.ms-office.chartcolorstyle+xml\"/></Types>",
    );
    package.insert("[Content_Types].xml".to_string(), types.into_bytes());
    let bytes = rezip(&package);
    assert_package_consistent(&bytes);
    bytes
}

#[test]
fn a_removed_chart_takes_its_own_parts_with_it() {
    type Remove = fn(&mut Workbook);
    let ways: [(&str, Remove); 2] = [
        ("delete_chart", |workbook| {
            workbook.delete_chart("Sheet1", "D2").unwrap();
        }),
        ("delete_sheet", |workbook| {
            workbook.delete_sheet("Sheet1").unwrap();
        }),
    ];
    for (way, remove) in ways {
        in_every_mode(&charts_with_companions(), |mode, mut workbook| {
            remove(&mut workbook);
            let bytes = save(&workbook);
            let charts: Vec<String> = parts(&bytes)
                .into_keys()
                .filter(|name| name.contains("charts/") || name.contains("embeddings/"))
                .collect();
            assert_eq!(
                charts,
                [
                    "xl/charts/_rels/chart2.xml.rels",
                    "xl/charts/chart2.xml",
                    "xl/charts/colors1.xml"
                ],
                "{way} {mode}"
            );
            assert!(!part_text(&bytes, "[Content_Types].xml").contains("style1.xml"));

            // The free name starts without relationships.
            workbook.add_chart("Other", "D20", "K30", &chart()).unwrap();
            let saved = parts(&save(&workbook));
            assert!(saved.contains_key("xl/charts/chart1.xml"), "{way} {mode}");
            assert!(!saved.contains_key("xl/charts/_rels/chart1.xml.rels"));
        });
    }
}

#[test]
fn an_orphaned_relationship_part_blocks_the_name_of_its_owner() {
    // Files saved by earlier releases hold the relationships of deleted charts.
    let mut package = parts(&charts_with_companions());
    for path in [
        DRAWING,
        "xl/drawings/_rels/drawing1.xml.rels",
        "xl/charts/chart1.xml",
        "xl/worksheets/_rels/sheet1.xml.rels",
    ] {
        package.remove(path).unwrap();
    }
    let types = String::from_utf8(package["[Content_Types].xml"].clone()).unwrap();
    let types: Vec<&str> = types
        .split_inclusive("/>")
        .filter(|entry| !entry.contains("/chart1.xml") && !entry.contains("/drawing1.xml"))
        .collect();
    package.insert(
        "[Content_Types].xml".to_string(),
        types.concat().into_bytes(),
    );
    let sheet = String::from_utf8(package["xl/worksheets/sheet1.xml"].clone()).unwrap();
    let start = sheet.find("<drawing ").unwrap();
    let end = start + sheet[start..].find('>').unwrap() + 1;
    let sheet = format!("{}{}", &sheet[..start], &sheet[end..]);
    package.insert("xl/worksheets/sheet1.xml".to_string(), sheet.into_bytes());
    in_every_mode(&rezip(&package), |mode, mut workbook| {
        workbook.add_chart("Sheet1", "D2", "K12", &chart()).unwrap();
        let saved = parts(&workbook.save_to_buffer().unwrap());
        assert!(!saved.contains_key("xl/charts/chart1.xml"), "{mode}");
        assert!(saved.contains_key("xl/charts/chart3.xml"), "{mode}");
    });
}

#[test]
fn structural_edits_shift_chart_formulas_and_leave_the_companions() {
    let input = charts_with_companions();
    let chart = part_text(&input, "xl/charts/chart1.xml");
    in_every_mode(&input, |mode, mut workbook| {
        workbook.insert_rows("Sheet1", 1, 2).unwrap();
        let output = save(&workbook);
        let expected = chart
            .replace("$A$2:$A$4", "$A$4:$A$6")
            .replace("$B$2:$B$4", "$B$4:$B$6");
        assert_eq!(
            part_text(&output, "xl/charts/chart1.xml"),
            expected,
            "{mode}"
        );
        for path in [
            "xl/charts/style1.xml",
            "xl/charts/colors1.xml",
            "xl/charts/_rels/chart1.xml.rels",
        ] {
            assert_eq!(part_text(&output, path), part_text(&input, path));
        }
        let drawing = part_text(&output, DRAWING);
        assert_eq!(markers(&drawing), [(3, 3), (10, 13)], "{mode}");
        // The other sheet was not edited.
        let other = "xl/drawings/drawing2.xml";
        assert_eq!(part_text(&output, other), part_text(&input, other));
    });
}

type Edit = fn(&mut Workbook) -> sheetkit_core::error::Result<()>;

/// An edit of `Sheet1` that an anchor from 4 to 8 (zero-based) follows.
struct AnchorCase {
    edit: &'static str,
    rows: Edit,
    cols: Edit,
    /// Where the anchor starts and ends afterwards when it resizes with the
    /// cells.
    two_cell: (u32, u32),
    /// The same for `editAs="oneCell"`.
    one_cell: (u32, u32),
}

const CASES: [AnchorCase; 6] = [
    AnchorCase {
        edit: "insert before",
        rows: |workbook| workbook.insert_rows("Sheet1", 3, 2),
        cols: |workbook| workbook.insert_cols("Sheet1", "C", 2),
        two_cell: (6, 10),
        one_cell: (6, 10),
    },
    AnchorCase {
        edit: "insert inside",
        rows: |workbook| workbook.insert_rows("Sheet1", 7, 2),
        cols: |workbook| workbook.insert_cols("Sheet1", "G", 2),
        two_cell: (4, 10),
        one_cell: (4, 8),
    },
    AnchorCase {
        edit: "delete before",
        rows: |workbook| workbook.remove_row("Sheet1", 2),
        cols: |workbook| workbook.remove_col("Sheet1", "B"),
        two_cell: (3, 7),
        one_cell: (3, 7),
    },
    AnchorCase {
        edit: "delete the first cell",
        rows: |workbook| workbook.remove_row("Sheet1", 5),
        cols: |workbook| workbook.remove_col("Sheet1", "E"),
        two_cell: (4, 7),
        one_cell: (4, 8),
    },
    AnchorCase {
        edit: "delete the last cell",
        rows: |workbook| workbook.remove_row("Sheet1", 9),
        cols: |workbook| workbook.remove_col("Sheet1", "I"),
        two_cell: (4, 8),
        one_cell: (4, 8),
    },
    AnchorCase {
        edit: "delete inside",
        rows: |workbook| workbook.remove_row("Sheet1", 7),
        cols: |workbook| workbook.remove_col("Sheet1", "G"),
        two_cell: (4, 7),
        one_cell: (4, 8),
    },
];

#[test]
fn anchors_follow_structural_edits_as_edit_as_says() {
    for case in CASES {
        let AnchorCase { edit, two_cell, .. } = case;
        for (attributes, expected) in [
            ("", two_cell),
            (" editAs=\"twoCell\"", two_cell),
            (" editAs=\"oneCell\"", case.one_cell),
            (" editAs=\"absolute\"", (4, 8)),
        ] {
            let anchor = picture_anchor(attributes, (4, 4), 2, "r:embed=\"rId1\"")
                .replace(&marker("to", (6, 6)), &marker("to", (8, 8)));
            let input = drawing_with(&anchor);
            for (run, is_row) in [(case.rows, true), (case.cols, false)] {
                in_every_mode(&input, |mode, mut workbook| {
                    run(&mut workbook).unwrap();
                    let position = |index| if is_row { (4, index) } else { (index, 4) };
                    let end = |index| if is_row { (8, index) } else { (index, 8) };
                    let drawing = part_text(&save(&workbook), DRAWING);
                    assert_eq!(
                        markers(&drawing),
                        [position(expected.0), end(expected.1)],
                        "{edit}, rows: {is_row}, {mode},{attributes}"
                    );
                });
            }
        }
    }
}

#[test]
fn drawings_of_this_session_move_as_before() {
    for case in CASES {
        let AnchorCase { edit, two_cell, .. } = case;
        for (run, is_row) in [(case.rows, true), (case.cols, false)] {
            let mut workbook = Workbook::new();
            workbook.add_shape("Sheet1", &shape("E5", "I9")).unwrap();
            workbook.add_image("Sheet1", &image("E5", b"x")).unwrap();
            let fresh = save(&workbook);
            let mut results = Vec::new();
            run(&mut workbook).unwrap();
            results.push(part_text(&save(&workbook), DRAWING));
            // A reopened copy gives the same drawing.
            in_every_mode(&fresh, |_, mut reopened| {
                run(&mut reopened).unwrap();
                results.push(part_text(&save(&reopened), DRAWING));
            });
            let position = |index| if is_row { (4, index) } else { (index, 4) };
            let end = |index| if is_row { (8, index) } else { (index, 8) };
            for drawing in results {
                assert_eq!(
                    markers(&drawing),
                    [position(two_cell.0), end(two_cell.1), position(two_cell.0)],
                    "{edit}, rows: {is_row}"
                );
            }
        }
    }
}

#[test]
fn an_anchor_at_the_grid_edge_does_not_block_an_insertion() {
    let mut workbook = Workbook::new();
    workbook
        .add_shape("Sheet1", &shape("B1048570", "C1048575"))
        .unwrap();
    in_every_mode(&save(&workbook), |mode, mut workbook| {
        workbook.insert_rows("Sheet1", 1, 3).unwrap();
        let drawing = part_text(&save(&workbook), DRAWING);
        assert_eq!(
            markers(&drawing),
            [(1, 1_048_572), (2, 1_048_575)],
            "{mode}"
        );
    });
}

#[test]
fn an_unreadable_drawing_is_kept_and_refuses_edits() {
    let input = drawing_with("");
    let mut undecodable = part_text(&input, DRAWING).into_bytes();
    undecodable.push(0xff);
    for content in [undecodable, b"<xdr:wsDr><broken></xdr:wsDr>".to_vec()] {
        let input = with_part(&input, DRAWING, content.clone());
        in_every_mode(&input, |mode, mut workbook| {
            assert!(workbook.get_picture_cells("Sheet1").unwrap().is_empty());
            let error = workbook
                .add_shape("Sheet1", &shape("A1", "B2"))
                .unwrap_err();
            assert!(
                matches!(&error, Error::InvalidArgument(message) if message.contains(DRAWING)),
                "{mode}: {error:?}"
            );
            workbook.set_cell_value("Sheet1", "A1", 1.0).unwrap();
            let saved = parts(&workbook.save_to_buffer().unwrap());
            assert_eq!(saved[DRAWING], content, "{mode}");
        });
    }
}

#[test]
fn text_that_xml_cannot_carry_is_filtered_from_new_objects() {
    let mut config = shape("A1", "B2");
    config.text = Some("a\u{1}<b> & \u{ffff}c".to_string());
    let mut workbook = Workbook::new();
    workbook.add_shape("Sheet1", &config).unwrap();
    let drawing = part_text(&save(&workbook), DRAWING);
    assert!(
        drawing.contains("<a:t>a&lt;b&gt; &amp; c</a:t>"),
        "{drawing}"
    );
}

fn time_to_add_images(count: usize) -> Duration {
    // The fastest of three runs, because the machine may be busy.
    (0..3)
        .map(|_| {
            let mut workbook = Workbook::new();
            let start = Instant::now();
            for index in 0..count {
                let cell = format!("A{}", index + 1);
                workbook.add_image("Sheet1", &image(&cell, b"x")).unwrap();
            }
            start.elapsed()
        })
        .min()
        .unwrap()
}

#[test]
fn adding_images_costs_the_same_for_each_one() {
    let few = time_to_add_images(500);
    let many = time_to_add_images(2_000);
    let ratio = many.as_secs_f64() / few.as_secs_f64();
    // 4 when linear, 16 when every call visits all earlier images.
    assert!(ratio < 8.0, "500: {few:?}, 2000: {many:?}, ratio {ratio}");
}

#[test]
fn part_numbers_fill_gaps_and_follow_removals() {
    let mut package: BTreeMap<String, Vec<u8>> = parts(&chart_and_two_images());
    let image2 = package.remove("xl/media/image2.png").unwrap();
    package.insert("xl/media/IMAGE4.png".to_string(), image2);
    let rels_path = "xl/drawings/_rels/drawing1.xml.rels";
    let rels = String::from_utf8(package[rels_path].clone()).unwrap();
    let rels = rels.replace("image2.png", "IMAGE4.png");
    package.insert(rels_path.to_string(), rels.into_bytes());
    in_every_mode(&rezip(&package), |mode, mut workbook| {
        for cell in ["A1", "A2", "A3"] {
            workbook.add_image("Sheet1", &image(cell, b"new")).unwrap();
        }
        let media = |workbook: &Workbook| -> Vec<String> {
            parts(&save(workbook))
                .into_keys()
                .filter(|name| name.starts_with("xl/media/"))
                .map(|name| name["xl/media/".len()..].to_string())
                .collect()
        };
        assert_eq!(
            media(&workbook),
            [
                "IMAGE4.png",
                "image1.png",
                "image2.png",
                "image3.png",
                "image5.png"
            ],
            "{mode}"
        );
        workbook.delete_picture("Sheet1", "A1").unwrap();
        assert!(!media(&workbook).contains(&"image2.png".to_string()));
        workbook.add_image("Sheet1", &image("A9", b"new")).unwrap();
        assert!(media(&workbook).contains(&"image2.png".to_string()));
        // A copy names its images without the allocator.
        workbook.copy_sheet("Sheet1", "Copy").unwrap();
        workbook.add_image("Sheet1", &image("A10", b"new")).unwrap();
        assert_eq!(media(&workbook).len(), 11, "{mode}");
    });
}
