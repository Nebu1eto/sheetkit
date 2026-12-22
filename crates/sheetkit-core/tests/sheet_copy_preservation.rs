//! Sheets whose parts name other parts: what a copy takes along, what a deletion
//! removes, and how the formulas of extended charts follow a sheet.

mod support;

use std::collections::{BTreeMap, BTreeSet};

use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::control::FormControlConfig;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use support::package::{
    assert_package_consistent, content_type, edit_part, part_text, parts, relationships, replaced,
    rezip, with_part, CONTENT_TYPES,
};
use support::rich_fixture::rich_workbook;

type Parts = BTreeMap<String, Vec<u8>>;

const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MS_2007: &str = "http://schemas.microsoft.com/office/2007/relationships";
const MS_2011: &str = "http://schemas.microsoft.com/office/2011/relationships";
const MS_2014: &str = "http://schemas.microsoft.com/office/2014/relationships";
const THREADED: &str = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
const CHART: &str = "xl/charts/chart1.xml";
const EXTENDED: &str = "xl/charts/chartEx1.xml";
const NOTE_VML: &str = "xl/drawings/vmlDrawing1.vml";
const HEADER_VML: &str = "xl/drawings/vmlDrawing7.vml";
const HEADER_IMAGE: &str = "xl/media/image7.png";
const PIXEL: &[u8] = b"\x89PNG\r\n\x1a\npixel";

fn modes() -> [(&'static str, OpenOptions); 4] {
    let options = |mode, parts| OpenOptions::new().read_mode(mode).aux_parts(parts);
    [
        ("lazy", options(ReadMode::Lazy, AuxParts::Deferred)),
        ("lazy-aux", options(ReadMode::Lazy, AuxParts::EagerLoad)),
        ("eager", options(ReadMode::Eager, AuxParts::Deferred)),
        ("eager-aux", options(ReadMode::Eager, AuxParts::EagerLoad)),
    ]
}

/// `bytes` opened in every read mode.
fn opened(bytes: &[u8]) -> impl Iterator<Item = (&'static str, Workbook)> + '_ {
    modes().into_iter().map(move |(mode, options)| {
        let wb = Workbook::open_from_buffer_with_options(bytes, &options)
            .unwrap_or_else(|error| panic!("{mode}: {error}"));
        (mode, wb)
    })
}

/// The package of `wb`. It must be consistent, which includes that a chain of
/// relationships reaches every part.
fn saved(wb: &Workbook) -> Vec<u8> {
    let bytes = wb.save_to_buffer().unwrap();
    assert_package_consistent(&bytes);
    bytes
}

fn reopen(bytes: &[u8]) -> Workbook {
    Workbook::open_from_buffer(bytes).unwrap()
}

/// Adds the part `path`, declared by its name unless `kind` is empty.
fn add(package: &mut Parts, path: &str, kind: &str, content: &[u8]) {
    package.insert(path.to_string(), content.to_vec());
    if !kind.is_empty() {
        declare(
            package,
            &format!("<Override PartName=\"/{path}\" ContentType=\"{kind}\"/>"),
        );
    }
}

fn declare(package: &mut Parts, entry: &str) {
    let types = String::from_utf8(package.remove(CONTENT_TYPES).unwrap()).unwrap();
    let types = types.replace("</Types>", &format!("{entry}</Types>"));
    package.insert(CONTENT_TYPES.to_string(), types.into_bytes());
}

/// Appends relationships `(id, type, target)` of `owner`. A target with a scheme
/// is external.
fn relate(package: &mut Parts, owner: &str, entries: &[(&str, &str, &str)]) {
    let (directory, name) = owner.rsplit_once('/').unwrap();
    let path = format!("{directory}/_rels/{name}.rels");
    let known = package
        .remove(&path)
        .map(|xml| String::from_utf8(xml).unwrap());
    let empty = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>";
    let mut xml = known.unwrap_or_else(|| empty.to_string());
    for (id, kind, target) in entries {
        let mode = match target.contains("://") {
            true => " TargetMode=\"External\"",
            false => "",
        };
        let entry =
            format!("<Relationship Id=\"{id}\" Type=\"{kind}\" Target=\"{target}\"{mode}/>");
        xml = xml.replace("</Relationships>", &format!("{entry}</Relationships>"));
    }
    package.insert(path, xml.into_bytes());
}

fn edit(package: &mut Parts, path: &str, from: &str, to: &str) {
    let text = String::from_utf8(package.remove(path).unwrap()).unwrap();
    assert!(text.contains(from), "{from} in {path}: {text}");
    package.insert(path.to_string(), text.replacen(from, to, 1).into_bytes());
}

fn office(kind: &str) -> String {
    format!("{OFFICE}/{kind}")
}

fn column_chart(sheet: &str) -> ChartConfig {
    ChartConfig {
        chart_type: ChartType::Col,
        title: None,
        series: vec![ChartSeries {
            name: format!("{sheet}!$B$1"),
            categories: format!("{sheet}!$A$2:$A$4"),
            values: format!("{sheet}!$B$2:$B$4"),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: false,
        view_3d: None,
    }
}

fn note(cell: &str) -> CommentConfig {
    CommentConfig {
        cell: cell.to_string(),
        author: "Ann".to_string(),
        text: "Check".to_string(),
    }
}

fn table(name: &str) -> TableConfig {
    TableConfig {
        name: name.to_string(),
        display_name: name.to_string(),
        range: "A1:B4".to_string(),
        columns: ["Item", "Amount"]
            .map(|name| TableColumn {
                name: name.to_string(),
                totals_row_function: None,
                totals_row_label: None,
            })
            .to_vec(),
        ..TableConfig::default()
    }
}

/// The sheets "Main" and "Other". Main has a chart with every part that a chart
/// can name, a treemap, a picture with effects, a note with a picture, a thread,
/// a table filled by a query and printer settings.
fn main_sheet_with_everything() -> Vec<u8> {
    let mut wb = Workbook::new();
    wb.set_sheet_name("Sheet1", "Main").unwrap();
    wb.new_sheet("Other").unwrap();
    for (row, (item, amount)) in [("Item", 0.0), ("a", 1.0), ("b", 2.0), ("c", 3.0)]
        .into_iter()
        .enumerate()
    {
        let row = row + 1;
        wb.set_cell_value("Main", &format!("A{row}"), item).unwrap();
        wb.set_cell_value("Main", &format!("B{row}"), amount)
            .unwrap();
    }
    wb.set_cell_value("Main", "B1", "Amount").unwrap();
    wb.add_chart("Main", "D2", "K12", &column_chart("Main"))
        .unwrap();
    wb.add_table("Main", &table("Sales")).unwrap();
    wb.add_comment("Main", &note("F20")).unwrap();
    let mut thread = ThreadedCommentInput {
        author: "Bob".to_string(),
        text: "Why?".to_string(),
        parent_id: None,
    };
    let root = wb.add_threaded_comment("Main", "F22", &thread).unwrap();
    thread.parent_id = Some(root);
    wb.add_threaded_comment("Main", "F22", &thread).unwrap();
    let mut package = parts(&saved(&wb));

    for (extension, kind) in [
        ("png", "image/png"),
        ("wdp", "image/vnd.ms-photo"),
        (
            "xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ),
        (
            "bin",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings",
        ),
    ] {
        declare(
            &mut package,
            &format!("<Default Extension=\"{extension}\" ContentType=\"{kind}\"/>"),
        );
    }
    let p = &mut package;

    // The parts that a chart names, two of which have relationships themselves.
    relate(
        p,
        CHART,
        &[
            ("rId1", &format!("{MS_2011}/chartStyle"), "style1.xml"),
            ("rId2", &format!("{MS_2011}/chartColorStyle"), "colors1.xml"),
            (
                "rId3",
                &office("package"),
                "../embeddings/Microsoft_Excel_Worksheet.xlsx",
            ),
            (
                "rId4",
                &office("chartUserShapes"),
                "../drawings/drawing2.xml",
            ),
            (
                "rId5",
                &office("themeOverride"),
                "../theme/themeOverride1.xml",
            ),
            ("rId6", &office("image"), "../media/image1.png"),
            ("rId7", &office("oleObject"), "file:///C:/linked.xlsx"),
        ],
    );
    let main = "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
    let reference = format!("xmlns:r=\"{OFFICE}\"");
    let close = "</c:chartSpace>";
    let chart = String::from_utf8(p[CHART].clone()).unwrap();
    let (prefix, close) = match chart.contains(close) {
        true => ("c:", close),
        false => ("", "</chartSpace>"),
    };
    let named = format!(
        "<{prefix}spPr><a:blipFill {main}><a:blip {reference} r:embed=\"rId6\"/></a:blipFill></{prefix}spPr>\
         <{prefix}externalData {reference} r:id=\"rId3\"><{prefix}autoUpdate val=\"0\"/></{prefix}externalData>\
         <{prefix}userShapes {reference} r:id=\"rId4\"/>{close}"
    );
    edit(p, CHART, close, &named);
    let chart_style = "xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\"";
    for number in 1..=2 {
        add(
            p,
            &format!("xl/charts/style{number}.xml"),
            "application/vnd.ms-office.chartstyle+xml",
            format!("<cs:chartStyle {chart_style} id=\"20{number}\"/>").as_bytes(),
        );
        add(
            p,
            &format!("xl/charts/colors{number}.xml"),
            "application/vnd.ms-office.chartcolorstyle+xml",
            format!("<cs:colorStyle {chart_style} meth=\"cycle\" id=\"1{number}\"/>").as_bytes(),
        );
    }
    add(
        p,
        "xl/embeddings/Microsoft_Excel_Worksheet.xlsx",
        "",
        b"embedded",
    );
    add(
        p,
        "xl/drawings/drawing2.xml",
        "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml",
        format!("<c:userShapes xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" {main} {reference}><a:blip r:embed=\"rId1\"/></c:userShapes>").as_bytes(),
    );
    relate(
        p,
        "xl/drawings/drawing2.xml",
        &[("rId1", &office("image"), "../media/image2.png")],
    );
    add(
        p,
        "xl/theme/themeOverride1.xml",
        "application/vnd.openxmlformats-officedocument.themeOverride+xml",
        format!("<a:themeOverride {main}/>").as_bytes(),
    );

    // A treemap, as Excel stores it, and a picture with effects.
    add(
        p,
        EXTENDED,
        "application/vnd.ms-office.chartex+xml",
        concat!(
            "<cx:chartSpace xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\">",
            "<cx:chartData><cx:data id=\"0\"><cx:strDim type=\"cat\"><cx:f dir=\"row\">Main!$A$2:$A$4</cx:f>",
            "<cx:nf>Main!$A$1</cx:nf><cx:lvl ptCount=\"1\"><cx:pt idx=\"0\">a</cx:pt></cx:lvl></cx:strDim>",
            "<cx:numDim type=\"size\"><cx:f>_xlchart.v1.2</cx:f></cx:numDim></cx:data></cx:chartData>",
            "<cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId=\"treemap\"><cx:tx><cx:txData>",
            "<cx:f>Main!$B$1</cx:f><cx:v>Amount</cx:v></cx:txData></cx:tx><cx:dataId val=\"0\"/></cx:series>",
            "</cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>"
        )
        .as_bytes(),
    );
    relate(
        p,
        EXTENDED,
        &[
            ("rId1", &format!("{MS_2011}/chartStyle"), "style2.xml"),
            ("rId2", &format!("{MS_2011}/chartColorStyle"), "colors2.xml"),
        ],
    );
    let anchor = |row: u32, object: &str| {
        format!(
            "<xdr:twoCellAnchor xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" {main} {reference}>\
             <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>\
             <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>\
             {object}<xdr:clientData/></xdr:twoCellAnchor>",
            row + 4
        )
    };
    let treemap = concat!(
        "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">",
        "<mc:Choice xmlns:cx1=\"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex\" Requires=\"cx1\">",
        "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"20\" name=\"Treemap\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>",
        "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic>",
        "<a:graphicData uri=\"http://schemas.microsoft.com/office/drawing/2014/chartex\">",
        "<cx:chart xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\" r:id=\"rId20\"/>",
        "</a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro=\"\" textlink=\"\">",
        "<xdr:nvSpPr><xdr:cNvPr id=\"0\" name=\"\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp></mc:Fallback></mc:AlternateContent>"
    );
    let picture = concat!(
        "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"21\" name=\"Picture\"><a:hlinkClick r:id=\"rId24\"/></xdr:cNvPr><xdr:cNvPicPr/></xdr:nvPicPr>",
        "<xdr:blipFill><a:blip r:embed=\"rId21\" r:link=\"rId23\"><a:extLst><a:ext uri=\"{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}\">",
        "<a14:imgProps xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\"><a14:imgLayer r:embed=\"rId22\"/></a14:imgProps>",
        "</a:ext></a:extLst></a:blip></xdr:blipFill><xdr:spPr/></xdr:pic>"
    );
    let drawing = "xl/drawings/drawing1.xml";
    let anchors = format!("{}{}</xdr:wsDr>", anchor(20, treemap), anchor(30, picture));
    edit(p, drawing, "</xdr:wsDr>", &anchors);
    relate(
        p,
        drawing,
        &[
            (
                "rId20",
                &format!("{MS_2014}/chartEx"),
                "../charts/chartEx1.xml",
            ),
            ("rId21", &office("image"), "../media/image1.png"),
            (
                "rId22",
                &format!("{MS_2007}/hdphoto"),
                "../media/hdphoto1.wdp",
            ),
            ("rId23", &office("image"), "https://example.com/picture.png"),
            ("rId24", &office("hyperlink"), "https://example.com/"),
        ],
    );
    for (name, content) in [
        ("image1.png", b"1"),
        ("image2.png", b"2"),
        ("image3.png", b"3"),
    ] {
        add(
            p,
            &format!("xl/media/{name}"),
            "",
            &[PIXEL, content].concat(),
        );
    }
    add(p, "xl/media/hdphoto1.wdp", "", b"photo");
    let name = "<definedNames><definedName name=\"_xlchart.v1.2\" hidden=\"1\">Main!$B$2:$B$4</definedName></definedNames>";
    edit(
        p,
        "xl/workbook.xml",
        "</sheets>",
        &format!("</sheets>{name}"),
    );

    // The picture in the background of a note, the query of the table and the
    // printer settings.
    let vml = String::from_utf8(p[NOTE_VML].clone()).unwrap();
    let fill = vml.find("<v:fill").unwrap();
    let vml = format!(
        "{}<v:fill type=\"frame\" o:relid=\"rId1\"{}",
        &vml[..fill],
        &vml[fill + vml[fill..].find('/').unwrap()..]
    );
    add(p, NOTE_VML, "", vml.as_bytes());
    relate(
        p,
        NOTE_VML,
        &[("rId1", &office("image"), "../media/image3.png")],
    );
    add(
        p,
        "xl/queryTables/queryTable1.xml",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml",
        b"<queryTable xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" name=\"ExternalData_1\" connectionId=\"1\"/>",
    );
    relate(
        p,
        "xl/tables/table1.xml",
        &[(
            "rId1",
            &office("queryTable"),
            "../queryTables/queryTable1.xml",
        )],
    );
    add(
        p,
        "xl/printerSettings/printerSettings1.bin",
        "",
        b"\0printer",
    );
    let sheet = "xl/worksheets/sheet1.xml";
    let setup =
        format!("<pageSetup {reference} orientation=\"landscape\" r:id=\"rId30\"/><drawing ");
    edit(p, sheet, "<drawing ", &setup);
    relate(
        p,
        sheet,
        &[(
            "rId30",
            &office("printerSettings"),
            "../printerSettings/printerSettings1.bin",
        )],
    );
    let bytes = rezip(p);
    assert_package_consistent(&bytes);
    bytes
}

/// Every part that `root` reaches, with `root`.
fn closure(package: &Parts, root: &str) -> BTreeSet<String> {
    let mut found = BTreeSet::from([root.to_string()]);
    let mut pending = vec![root.to_string()];
    while let Some(owner) = pending.pop() {
        for relationship in relationships(package, &owner) {
            if !relationship.external && found.insert(relationship.target.clone()) {
                pending.push(relationship.target);
            }
        }
    }
    found
}

/// Checks that `copy` names the same things as `original`: the same IDs, types and
/// external targets, and at every ID a part of its own with the same content.
fn assert_same_relationships(label: &str, package: &Parts, original: &str, copy: &str) {
    let ids = |owner: &str| {
        let list = relationships(package, owner).into_iter();
        list.map(|entry| (entry.id.clone(), entry))
            .collect::<BTreeMap<_, _>>()
    };
    let (left, right) = (ids(original), ids(copy));
    let names = |ids: &BTreeMap<String, _>| ids.keys().cloned().collect::<Vec<_>>();
    assert_eq!(
        names(&left),
        names(&right),
        "{label}: {original} and {copy}"
    );
    for (id, left) in &left {
        let right = &right[id];
        assert_eq!(left.rel_type, right.rel_type, "{label}: {copy} {id}");
        assert_eq!(left.external, right.external, "{label}: {copy} {id}");
        if left.external {
            assert_eq!(left.target, right.target, "{label}: {copy} {id}");
            continue;
        }
        assert_ne!(left.target, right.target, "{label}: {copy} {id}");
        let content = |path: &str| String::from_utf8_lossy(&package[path]).into_owned();
        assert_eq!(
            content(&left.target),
            content(&right.target),
            "{label}: {copy} {id}"
        );
        assert_eq!(
            content_type(package, &left.target),
            content_type(package, &right.target),
            "{label}: {copy} {id}"
        );
        assert_same_relationships(label, package, &left.target, &right.target);
    }
}

/// The target of the relationship of `owner` whose type ends with `kind`.
fn target(package: &Parts, owner: &str, kind: &str) -> String {
    let list = relationships(package, owner).into_iter();
    let mut matching = list.filter(|entry| entry.rel_type.ends_with(kind));
    let found = matching
        .next()
        .unwrap_or_else(|| panic!("{owner} names no {kind}"));
    assert!(matching.next().is_none(), "{owner} names several {kind}");
    found.target
}

#[test]
fn a_copy_gets_its_own_copy_of_every_named_part() {
    let input = main_sheet_with_everything();
    for (mode, mut wb) in opened(&input) {
        wb.copy_sheet("Main", "Copy").unwrap();
        let output = parts(&saved(&wb));
        let (original, copy) = ("xl/worksheets/sheet1.xml", "xl/worksheets/sheet3.xml");
        for kind in ["/drawing", "/printerSettings", "/vmlDrawing", "/table"] {
            let left = target(&output, original, kind);
            let right = target(&output, copy, kind);
            assert_ne!(left, right, "{mode}");
            assert_same_relationships(mode, &output, &left, &right);
        }
        let shared: Vec<String> = closure(&output, original)
            .intersection(&closure(&output, copy))
            .cloned()
            .collect();
        assert!(shared.is_empty(), "{mode}: {shared:?}");
        // The original is as before.
        for path in closure(&parts(&input), original) {
            assert_eq!(output[&path], parts(&input)[&path], "{mode}: {path}");
        }
        assert_eq!(wb.get_pictures("Copy", "B31").unwrap().len(), 1, "{mode}");
        // The copy can be opened and copied again.
        let mut again = reopen(&rezip(&output));
        again.copy_sheet("Copy", "Copy 2").unwrap();
        let output = parts(&saved(&again));
        let left = target(&output, original, "/drawing");
        let right = target(&output, "xl/worksheets/sheet4.xml", "/drawing");
        assert_same_relationships(mode, &output, &left, &right);
    }
}

#[test]
fn deleting_the_original_or_the_copy_leaves_the_other_complete() {
    let input = main_sheet_with_everything();
    let original = parts(&input);
    for (mode, mut wb) in opened(&input) {
        wb.copy_sheet("Main", "Copy").unwrap();
        let both = saved(&wb);
        for (reopened, mut wb) in [(false, wb), (true, reopen(&both))] {
            let label = format!("{mode} reopened {reopened}");
            let mut kept = reopen(&both);
            kept.delete_sheet("Copy").unwrap();
            let kept = parts(&saved(&kept));
            assert_eq!(
                kept.keys().collect::<Vec<_>>(),
                original.keys().collect::<Vec<_>>(),
                "{label}"
            );

            wb.delete_sheet("Main").unwrap();
            let output = parts(&saved(&wb));
            let copied = closure(&parts(&both), "xl/worksheets/sheet3.xml");
            assert_eq!(
                closure(&output, "xl/worksheets/sheet3.xml").len(),
                copied.len()
            );
            assert_eq!(output.len(), original.len(), "{label}");
        }
    }
}

#[test]
fn a_part_that_cannot_be_copied_refuses_the_copy() {
    let input = main_sheet_with_everything();
    // The chart uses the drawn shapes; nothing uses the ID of its style.
    for (path, is_used) in [
        ("xl/drawings/drawing2.xml", true),
        ("xl/embeddings/Microsoft_Excel_Worksheet.xlsx", true),
        ("xl/media/image2.png", true),
        ("xl/media/image3.png", true),
        ("xl/media/hdphoto1.wdp", true),
        ("xl/charts/style1.xml", false),
        ("xl/queryTables/queryTable1.xml", false),
    ] {
        let mut package = parts(&input);
        package.remove(path).unwrap();
        for (mode, mut wb) in opened(&rezip(&package)) {
            let before = wb.save_to_buffer().unwrap();
            let result = wb.copy_sheet("Main", "Copy");
            let after = wb.save_to_buffer().unwrap();
            if is_used {
                assert!(
                    matches!(&result, Err(Error::InvalidArgument(text)) if text.contains(path)),
                    "{mode} {path}: {result:?}"
                );
                assert_eq!(parts(&before), parts(&after), "{mode} {path}");
                assert_eq!(wb.sheet_names(), ["Main", "Other"]);
            } else {
                result.unwrap_or_else(|error| panic!("{mode} {path}: {error}"));
                let after = parts(&after);
                for owner in closure(&after, "xl/worksheets/sheet3.xml") {
                    for entry in relationships(&after, &owner) {
                        let exists = entry.external || after.contains_key(&entry.target);
                        assert!(exists, "{mode} {path}: {owner} {entry:?}");
                    }
                }
            }
        }
    }
}

#[test]
fn a_copied_thread_and_its_note_have_the_same_new_id() {
    for (mode, mut wb) in opened(&main_sheet_with_everything()) {
        wb.copy_sheet("Main", "Copy").unwrap();
        let output = parts(&saved(&wb));
        let text = |path: &str| String::from_utf8(output[path].clone()).unwrap();
        let mut ids = Vec::new();
        for sheet in ["xl/worksheets/sheet1.xml", "xl/worksheets/sheet3.xml"] {
            let threads = text(&target(&output, sheet, THREADED));
            let values = |name: &str| -> Vec<String> {
                let attribute = format!(" {name}=\"");
                let rest = threads.split(attribute.as_str()).skip(1);
                rest.map(|rest| rest.split_once('"').unwrap().0.to_string())
                    .collect()
            };
            let [root, reply] = values("id").try_into().unwrap();
            assert_eq!(values("parentId"), [root.as_str()], "{mode} {sheet}");
            let notes = text(&target(&output, sheet, "/comments"));
            let authors: Vec<&str> = notes.split("<author>tc=").skip(1).collect();
            assert_eq!(authors.len(), 1, "{mode} {sheet}");
            assert!(
                authors[0].starts_with(&format!("{root}<")),
                "{mode} {sheet}: {notes}"
            );
            ids.extend([root, reply]);
        }
        assert_eq!(ids.iter().collect::<BTreeSet<_>>().len(), 4, "{mode}");

        // Deleting the copied thread removes its note.
        let copied = wb.get_threaded_comments("Copy").unwrap();
        wb.delete_threaded_comment("Copy", &copied[0].id).unwrap();
        assert!(wb.get_threaded_comments("Copy").unwrap().is_empty());
        let output = parts(&saved(&wb));
        let notes = target(&output, "xl/worksheets/sheet3.xml", "/comments");
        let notes = String::from_utf8(output[&notes].clone()).unwrap();
        assert!(!notes.contains("[Threaded comment]"), "{mode}: {notes}");
    }
}

/// `main_sheet_with_everything` with a picture in the header of Main.
fn with_header_image(bytes: &[u8]) -> Vec<u8> {
    let mut package = parts(bytes);
    let p = &mut package;
    let vml = concat!(
        "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\">",
        "<v:shape id=\"LH\" type=\"#_x0000_t75\"><v:imagedata o:relid=\"rId1\" o:title=\"logo\"/></v:shape></xml>"
    );
    add(p, HEADER_VML, "", vml.as_bytes());
    relate(
        p,
        HEADER_VML,
        &[("rId1", &office("image"), "../media/image7.png")],
    );
    add(p, HEADER_IMAGE, "", b"secret");
    let sheet = "xl/worksheets/sheet1.xml";
    let element = format!("<legacyDrawingHF xmlns:r=\"{OFFICE}\" r:id=\"rId31\"/><tableParts");
    edit(p, sheet, "<tableParts", &element);
    relate(
        p,
        sheet,
        &[(
            "rId31",
            &office("vmlDrawing"),
            "../drawings/vmlDrawing7.vml",
        )],
    );
    let bytes = rezip(p);
    assert_package_consistent(&bytes);
    bytes
}

/// Put one of everything on `sheet`, which takes the lowest free part names.
fn fill(wb: &mut Workbook, sheet: &str) {
    for (cell, value) in [("A1", "Item"), ("B1", "Amount"), ("A2", "a"), ("B2", "b")] {
        wb.set_cell_value(sheet, cell, value).unwrap();
    }
    wb.add_comment(sheet, &note("H1")).unwrap();
    let thread = ThreadedCommentInput {
        author: "Bob".to_string(),
        text: "New".to_string(),
        parent_id: None,
    };
    wb.add_threaded_comment(sheet, "H3", &thread).unwrap();
    wb.add_form_control(sheet, FormControlConfig::button("H5", "Run"))
        .unwrap();
    wb.add_table(sheet, &table("Fresh")).unwrap();
    wb.add_chart(sheet, "J2", "P12", &column_chart(sheet))
        .unwrap();
}

#[test]
fn a_deleted_sheet_leaves_no_part_behind() {
    let input = with_header_image(&main_sheet_with_everything());
    let empty = {
        let mut package = parts(&input);
        for path in closure(&package.clone(), "xl/worksheets/sheet1.xml") {
            package.remove(&path);
            let (directory, name) = path.rsplit_once('/').unwrap();
            package.remove(&format!("{directory}/_rels/{name}.rels"));
        }
        package.into_keys().collect::<Vec<_>>()
    };
    for (mode, mut wb) in opened(&input) {
        wb.delete_sheet("Main").unwrap();
        let output = parts(&saved(&wb));
        assert_eq!(output.keys().cloned().collect::<Vec<_>>(), empty, "{mode}");

        // New parts take the free names without any inheritance.
        fill(&mut wb, "Other");
        let output = parts(&saved(&wb));
        assert!(!output.values().any(|part| part == b"secret"), "{mode}");
        let owners: Vec<&String> = output
            .keys()
            .filter(|path| path.contains("_rels/"))
            .collect();
        assert_eq!(
            owners,
            [
                "_rels/.rels",
                "xl/_rels/workbook.xml.rels",
                "xl/drawings/_rels/drawing1.xml.rels",
                "xl/worksheets/_rels/sheet2.xml.rels"
            ],
            "{mode}"
        );
    }
}

/// A picture that two headers show stays until the second sheet goes.
#[test]
fn a_part_shared_with_another_sheet_stays() {
    let mut package = parts(&with_header_image(&main_sheet_with_everything()));
    let second = "xl/drawings/vmlDrawing8.vml";
    let vml = package[HEADER_VML].clone();
    add(&mut package, second, "", &vml);
    relate(
        &mut package,
        second,
        &[("rId1", &office("image"), "/xl/media/image7.png")],
    );
    let sheet = "xl/worksheets/sheet2.xml";
    let element = format!("<legacyDrawingHF xmlns:r=\"{OFFICE}\" r:id=\"rId31\"/></worksheet>");
    edit(&mut package, sheet, "</worksheet>", &element);
    relate(
        &mut package,
        sheet,
        &[(
            "rId31",
            &office("vmlDrawing"),
            "../drawings/vmlDrawing8.vml",
        )],
    );
    let input = rezip(&package);
    assert_package_consistent(&input);
    for (mode, mut wb) in opened(&input) {
        wb.new_sheet("Last").unwrap();
        wb.delete_sheet("Main").unwrap();
        let output = parts(&saved(&wb));
        assert!(!output.contains_key(HEADER_VML), "{mode}");
        assert_eq!(output[second], vml, "{mode}");
        assert_eq!(output[HEADER_IMAGE], b"secret", "{mode}");
        wb.delete_sheet("Other").unwrap();
        let output = parts(&saved(&wb));
        assert!(!output.contains_key(HEADER_IMAGE), "{mode}");
    }
}

#[test]
fn every_sheet_of_a_rich_workbook_leaves_nothing_behind() {
    let input = rich_workbook();
    for sheet in reopen(&input).sheet_names() {
        for (mode, mut wb) in opened(&input) {
            // A sheet with a pivot table or a slicer cannot be deleted.
            if wb.delete_sheet(sheet).is_ok() {
                saved(&wb);
                let other = wb.sheet_names()[0].to_string();
                wb.add_comment(&other, &note("Z50")).unwrap();
                wb.add_form_control(&other, FormControlConfig::button("Z60", "Run"))
                    .unwrap();
                saved(&wb);
            } else {
                assert!(["Drawing", "Pivot"].contains(&sheet), "{mode}: {sheet}");
            }
        }
    }
}

/// A file of an earlier release keeps the relationships of a header drawing that
/// it deleted. A new note must not show the picture.
#[test]
fn a_note_drawing_does_not_inherit_relationships() {
    let mut package = parts(&main_sheet_with_everything());
    let orphan = "xl/drawings/vmlDrawing2.vml";
    relate(
        &mut package,
        orphan,
        &[("rId1", &office("image"), "../media/image7.png")],
    );
    add(&mut package, HEADER_IMAGE, "", b"secret");
    for (mode, mut wb) in opened(&rezip(&package)) {
        wb.add_comment("Other", &note("A1")).unwrap();
        wb.copy_sheet("Main", "Copy").unwrap();
        let output = parts(&wb.save_to_buffer().unwrap());
        assert!(!output.contains_key(orphan), "{mode}: {:?}", output.keys());
        let owners = output.keys().filter(|path| path.ends_with(".vml"));
        assert_eq!(owners.count(), 3, "{mode}");
    }
}

/// The drawing of a loaded note is in no list of parts when, as in files of Excel,
/// only its extension types it. Its name is taken all the same.
#[test]
fn a_copied_note_drawing_leaves_the_loaded_ones_alone() {
    let mut wb = reopen(&main_sheet_with_everything());
    wb.add_comment("Other", &note("A1")).unwrap();
    let input = edit_part(&saved(&wb), CONTENT_TYPES, |types| {
        let entries = types.split_inclusive("/>");
        entries
            .filter(|entry| !entry.contains("PartName=\"/xl/drawings/vmlDrawing"))
            .collect()
    });
    for (mode, mut wb) in opened(&input) {
        for sheet in ["Main", "Other"] {
            assert_eq!(wb.get_comments(sheet).unwrap().len(), 1, "{mode}");
        }
        wb.copy_sheet("Main", "Copy").unwrap();
        let output = parts(&saved(&wb));
        let drawing = |number: u32| {
            let sheet = format!("xl/worksheets/sheet{number}.xml");
            target(&output, &sheet, "/vmlDrawing")
        };
        assert_same_relationships(mode, &output, &drawing(1), &drawing(3));
        assert!(relationships(&output, &drawing(2)).is_empty(), "{mode}");
    }
}

/// The picture of a note goes with the last note of the sheet, and the query of a
/// table with the table.
#[test]
fn removed_notes_and_tables_take_their_parts_along() {
    for (mode, mut wb) in opened(&main_sheet_with_everything()) {
        let thread = wb.get_threaded_comments("Main").unwrap();
        wb.delete_threaded_comment("Main", &thread[0].id).unwrap();
        assert!(parts(&saved(&wb)).contains_key("xl/media/image3.png"));
        wb.remove_comment("Main", "F20").unwrap();
        wb.delete_table("Main", "Sales").unwrap();
        let output = parts(&saved(&wb));
        assert!(!output.contains_key("xl/media/image3.png"), "{mode}");
        let query = "xl/queryTables/queryTable1.xml";
        assert!(!output.contains_key(query), "{mode}");
        wb.add_comment("Main", &note("F20")).unwrap();
        saved(&wb);
    }
}

/// The types of the relationships of the sheet `name` and of all that they lead to.
fn named_types(package: &Parts, name: &str) -> Vec<String> {
    let workbook = String::from_utf8(package["xl/workbook.xml"].clone()).unwrap();
    let entry = workbook.split("<sheet ").find(|entry| {
        let name = format!("name=\"{name}\"");
        entry.contains(&name)
    });
    let id = entry.unwrap().split("r:id=\"").nth(1).unwrap();
    let id = id.split('"').next().unwrap();
    let mut sheets = relationships(package, "xl/workbook.xml").into_iter();
    let sheet = sheets.find(|entry| entry.id == id).unwrap().target;
    let mut types: Vec<String> = closure(package, &sheet)
        .iter()
        .flat_map(|owner| relationships(package, owner))
        .map(|entry| entry.rel_type)
        .collect();
    types.sort();
    types
}

/// What a session has added to a sheet or removed from it does not stop a copy,
/// nor does it matter that the sheet is a copy itself.
#[test]
fn a_copy_takes_the_sheet_as_the_session_left_it() {
    type Edit = fn(&mut Workbook);
    let add_table: Edit = |wb| {
        let range = "AA1:AB4".to_string();
        let table = TableConfig {
            range,
            ..table("Fresh")
        };
        wb.add_table("Main", &table).unwrap();
    };
    let delete_table: Edit = |wb| wb.delete_table("Main", "Sales").unwrap();
    let delete_thread: Edit = |wb| {
        let thread = wb.get_threaded_comments("Main").unwrap();
        wb.delete_threaded_comment("Main", &thread[0].id).unwrap();
    };
    let delete_note: Edit = |wb| wb.remove_comment("Main", "F20").unwrap();
    let add_note: Edit = |wb| wb.add_comment("Main", &note("G2")).unwrap();
    let delete_rows: Edit = |wb| {
        for _ in 0..30 {
            wb.remove_row("Main", 5).unwrap();
        }
    };
    let input = main_sheet_with_everything();
    // Tables, notes and threads that remain.
    let cases: [(&str, &[Edit], [usize; 3]); 9] = [
        ("unchanged", &[], [1, 1, 2]),
        ("table added", &[add_table], [2, 1, 2]),
        ("table deleted", &[delete_table], [0, 1, 2]),
        ("table replaced", &[delete_table, add_table], [1, 1, 2]),
        ("thread deleted", &[delete_thread], [1, 1, 0]),
        ("note deleted", &[delete_note], [1, 0, 2]),
        ("no comment", &[delete_thread, delete_note], [1, 0, 0]),
        (
            "note replaced",
            &[delete_thread, delete_note, add_note],
            [1, 1, 0],
        ),
        ("rows deleted", &[delete_rows], [1, 0, 0]),
    ];
    for (label, edits, counts) in cases {
        for (mode, mut wb) in opened(&input) {
            let label = format!("{mode} {label}");
            for edit in edits {
                edit(&mut wb);
            }
            wb.copy_sheet("Main", "Copy")
                .unwrap_or_else(|error| panic!("{label}: {error}"));
            wb.copy_sheet("Copy", "Copy 2")
                .unwrap_or_else(|error| panic!("{label}, second copy: {error}"));
            let bytes = saved(&wb);
            let output = parts(&bytes);
            for (state, mut wb) in [("in memory", wb), ("saved", reopen(&bytes))] {
                for sheet in ["Main", "Copy", "Copy 2"] {
                    let found = [
                        wb.get_tables(sheet).unwrap().len(),
                        wb.get_comments(sheet).unwrap().len(),
                        wb.get_threaded_comments(sheet).unwrap().len(),
                    ];
                    assert_eq!(found, counts, "{label}: {sheet} {state}");
                }
            }
            let types = named_types(&output, "Main");
            for copy in ["Copy", "Copy 2"] {
                assert_eq!(named_types(&output, copy), types, "{label}: {copy}");
            }
        }
    }

    // The picture in the header still cannot be copied, with or without notes.
    for (mode, mut wb) in opened(&with_header_image(&input)) {
        for _ in 0..2 {
            let before = parts(&saved(&wb));
            let result = wb.copy_sheet("Main", "Copy");
            assert!(
                matches!(&result, Err(Error::InvalidArgument(_))),
                "{mode}: {result:?}"
            );
            assert!(parts(&saved(&wb)) == before, "{mode}");
            delete_note(&mut wb);
            let threads = wb.get_threaded_comments("Main").unwrap();
            if !threads.is_empty() {
                delete_thread(&mut wb);
            }
        }
    }
}

#[test]
fn a_picture_goes_with_the_last_control() {
    let mut wb = Workbook::new();
    wb.add_form_control("Sheet1", FormControlConfig::button("C3", "Run"))
        .unwrap();
    let mut package = parts(&saved(&wb));
    relate(
        &mut package,
        NOTE_VML,
        &[("rId1", &office("image"), "../media/image1.png")],
    );
    add(&mut package, "xl/media/image1.png", "image/png", PIXEL);
    for (mode, mut wb) in opened(&rezip(&package)) {
        assert_eq!(wb.get_form_controls("Sheet1").unwrap().len(), 1, "{mode}");
        wb.delete_form_control("Sheet1", 0).unwrap();
        let output = parts(&saved(&wb));
        assert!(!output.contains_key("xl/media/image1.png"), "{mode}");
    }
}

/// The formulas of the treemap and the name that one of them uses.
fn extended_formulas(bytes: &[u8]) -> Vec<String> {
    let chart = part_text(bytes, EXTENDED);
    let mut formulas = Vec::new();
    for open in ["<cx:f>", "<cx:f dir=\"row\">", "<cx:nf>"] {
        let found = chart.split(open).skip(1);
        formulas.extend(found.map(|rest| rest.split_once("</cx:").unwrap().0.to_string()));
    }
    let workbook = part_text(bytes, "xl/workbook.xml");
    let (_, name) = workbook.split_once("_xlchart.v1.2").unwrap();
    let (_, value) = name.split_once('>').unwrap();
    formulas.push(value.split_once('<').unwrap().0.to_string());
    formulas
}

type SheetEdit = fn(&mut Workbook) -> Result<()>;

#[test]
fn formulas_of_extended_charts_follow_every_edit_of_the_sheet() {
    let edits: [(&str, SheetEdit, [&str; 5]); 6] = [
        (
            "rename",
            |wb| wb.set_sheet_name("Main", "New Name"),
            [
                "_xlchart.v1.2",
                "'New Name'!$B$1",
                "'New Name'!$A$2:$A$4",
                "'New Name'!$A$1",
                "'New Name'!$B$2:$B$4",
            ],
        ),
        (
            "insert rows",
            |wb| wb.insert_rows("Main", 2, 3),
            [
                "_xlchart.v1.2",
                "Main!$B$1",
                "Main!$A$5:$A$7",
                "Main!$A$1",
                "Main!$B$5:$B$7",
            ],
        ),
        (
            "remove row",
            |wb| wb.remove_row("Main", 3),
            [
                "_xlchart.v1.2",
                "Main!$B$1",
                "Main!$A$2:$A$3",
                "Main!$A$1",
                "Main!$B$2:$B$3",
            ],
        ),
        (
            "insert columns",
            |wb| wb.insert_cols("Main", "A", 1),
            [
                "_xlchart.v1.2",
                "Main!$C$1",
                "Main!$B$2:$B$4",
                "Main!$B$1",
                "Main!$C$2:$C$4",
            ],
        ),
        (
            "edit of the other sheet",
            |wb| wb.insert_rows("Other", 1, 3),
            [
                "_xlchart.v1.2",
                "Main!$B$1",
                "Main!$A$2:$A$4",
                "Main!$A$1",
                "Main!$B$2:$B$4",
            ],
        ),
        (
            "copy",
            |wb| wb.copy_sheet("Main", "Copy").map(drop),
            [
                "_xlchart.v1.2",
                "Main!$B$1",
                "Main!$A$2:$A$4",
                "Main!$A$1",
                "Main!$B$2:$B$4",
            ],
        ),
    ];
    let input = main_sheet_with_everything();
    for (label, edit, expected) in edits {
        for (mode, mut wb) in opened(&input) {
            edit(&mut wb).unwrap_or_else(|error| panic!("{label} {mode}: {error}"));
            let output = saved(&wb);
            assert_eq!(extended_formulas(&output), expected, "{label} {mode}");
            // Only the text of the formulas changes.
            let mut chart = part_text(&output, EXTENDED);
            for (new, old) in expected.iter().zip(extended_formulas(&input)) {
                chart = chart.replacen(&format!(">{new}<"), &format!(">{old}<"), 1);
            }
            assert_eq!(chart, part_text(&input, EXTENDED), "{label} {mode}");
        }
    }
}

/// The treemap stands on another sheet than its data.
#[test]
fn an_extended_chart_of_a_deleted_sheet_shows_errors() {
    let mut package = parts(&main_sheet_with_everything());
    let text = String::from_utf8(package[EXTENDED].clone()).unwrap();
    let text = text.replace("Main!", "Other!");
    package.insert(EXTENDED.to_string(), text.into_bytes());
    for (mode, mut wb) in opened(&rezip(&package)) {
        wb.delete_sheet("Other").unwrap();
        let formulas = extended_formulas(&saved(&wb));
        assert_eq!(
            formulas,
            ["_xlchart.v1.2", "#REF!", "#REF!", "#REF!", "Main!$B$2:$B$4"],
            "{mode}"
        );
    }
}

#[test]
fn an_unreadable_extended_chart_refuses_structural_edits_in_every_mode() {
    let input = main_sheet_with_everything();
    // An element in a formula is well-formed XML, but no formula.
    let input = replaced(&input, EXTENDED, "Main!$B$1</cx:f>", "<cx:x/></cx:f>");
    for (mode, mut wb) in opened(&input) {
        let before = wb.save_to_buffer().unwrap();
        let error = wb.insert_rows("Main", 1, 1).unwrap_err();
        assert!(error.to_string().contains(EXTENDED), "{mode}: {error}");
        assert_eq!(
            parts(&wb.save_to_buffer().unwrap()),
            parts(&before),
            "{mode}"
        );
        // As with other charts, a rename goes on without it.
        wb.set_sheet_name("Main", "Renamed").unwrap();
        assert_eq!(
            part_text(&saved(&wb), EXTENDED),
            part_text(&input, EXTENDED)
        );
    }
}

/// A part of any name is an extended chart when a drawing or the content types
/// say so.
#[test]
fn an_extended_chart_is_found_under_any_name() {
    const OTHER_NAME: &str = "xl/graphs/tree.xml";
    let mut package = parts(&main_sheet_with_everything());
    let chart = package.remove(EXTENDED).unwrap();
    package.insert(OTHER_NAME.to_string(), chart);
    package.remove("xl/charts/_rels/chartEx1.xml.rels").unwrap();
    let rels = "xl/drawings/_rels/drawing1.xml.rels";
    for (path, from, to) in [
        (
            CONTENT_TYPES,
            "/xl/graphs/tree.xml",
            "/xl/charts/chartEx1.xml",
        ),
        (rels, "../graphs/tree.xml", "../charts/chartEx1.xml"),
    ] {
        edit(&mut package, path, to, from);
        let mut input = package.clone();
        // Take the other declaration away.
        match path {
            CONTENT_TYPES => {}
            _ => edit(
                &mut input,
                CONTENT_TYPES,
                "/xl/graphs/tree.xml",
                "/xl/none.xml",
            ),
        }
        for (mode, mut wb) in opened(&rezip(&input)) {
            wb.set_sheet_name("Main", "New").unwrap();
            wb.insert_rows("New", 1, 1).unwrap();
            let output = wb.save_to_buffer().unwrap();
            let chart = part_text(&output, OTHER_NAME);
            assert!(chart.contains(">New!$A$3:$A$5<"), "{mode} {path}: {chart}");
        }
    }
}

/// Earlier releases replaced a drawing by a new one and left its treemap in the
/// file. Its formulas name their sheet, so it needs no owner.
#[test]
fn an_extended_chart_that_no_drawing_shows_does_not_stop_an_edit() {
    let mut package = parts(&main_sheet_with_everything());
    let rels = "xl/drawings/_rels/drawing1.xml.rels";
    let text = String::from_utf8(package[rels].clone()).unwrap();
    let entry = text
        .split_inclusive("/>")
        .find(|entry| entry.contains("chartEx1.xml"))
        .unwrap();
    let text = text.replace(entry, "");
    let input = with_part(&rezip(&package), rels, text);
    package.clear();
    for (mode, mut wb) in opened(&input) {
        wb.insert_rows("Main", 1, 2).unwrap();
        let output = wb.save_to_buffer().unwrap();
        assert_eq!(extended_formulas(&output)[2], "Main!$A$4:$A$6", "{mode}");
    }
}
