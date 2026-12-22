//! Opens a feature-rich package, applies an edit, saves it, and fails when
//! anything in the input is missing from the output.
//!
//! The fixture is `support/rich_fixture.rs`; `support/xml_inventory.rs`
//! defines what is compared and holds `ALLOWED`, the permanent exceptions.
//! Every scenario runs in every open mode, and the edit itself must be visible
//! after reopening the output. The output must also be a consistent package.
//!
//! Losses that still exist are listed in `support/known_losses/`. The test
//! fails on a loss that is not listed and also on an entry whose loss no longer
//! occurs, so a fix has to delete its entries. To print the current losses as
//! the source of those files, each after a `// ==> known_losses/<file>` line:
//!
//! ```text
//! SHEETKIT_PRINT_LOSSES=1 cargo test -p sheetkit-core --features encryption \
//!     --test package_fidelity package_content_survives -- --nocapture
//! ```
//!
//! That run ends with the losses that the checked-in lists do not cover, after
//! a `// ==> new losses` line, instead of failing. There must be none: a fix
//! can split a `/**` entry into narrower ones, but it must not lose anything
//! that was kept before.

use std::collections::{BTreeMap, BTreeSet};

use sheetkit_core::comment::CommentConfig;
use sheetkit_core::doc_props::CustomPropertyValue;
use sheetkit_core::error::Result;
use sheetkit_core::image::{ImageConfig, ImageFormat};
use sheetkit_core::style::{FontStyle, Style};
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};

mod support;

use support::known_losses::{Loss, Universe};
use support::package::{
    assert_package_consistent, package_problems, part_text, parts, rezip, with_part, Problem,
};
use support::rich_fixture::{
    chart_sheet_workbook, rich_workbook, DATA_SHEET, DRAWING_SHEET, NOTES_SHEET, PIVOT_SHEET,
};
use support::xml_inventory::{locations, losses};
use support::xml_tree::parse_xml;

const SHEETS: [&str; 4] = [DATA_SHEET, NOTES_SHEET, DRAWING_SHEET, PIVOT_SHEET];
const NEW_CELL: &str = "Z50";
const NOTE_CELL: &str = "D9";
const THREAD_CELL: &str = "F9";
const IMAGE_CELL: &str = "K20";

const MODES: [(&str, ReadMode, AuxParts); 3] = [
    ("lazy", ReadMode::Lazy, AuxParts::Deferred),
    ("eager", ReadMode::Eager, AuxParts::Deferred),
    ("eager-aux", ReadMode::Eager, AuxParts::EagerLoad),
];

/// One edit between open and save.
struct Scenario {
    name: &'static str,
    /// Whether the edit changes a worksheet, which makes the calculation chain
    /// stale.
    changes_sheet: bool,
    edit: fn(&mut Workbook) -> Result<()>,
    /// Whether the edit is visible in the reopened output.
    applied: fn(&mut Workbook) -> Result<bool>,
}

const SCENARIOS: [Scenario; 11] = [
    Scenario {
        name: "noop",
        changes_sheet: false,
        edit: |_| Ok(()),
        applied: |_| Ok(true),
    },
    Scenario {
        name: "read",
        changes_sheet: false,
        edit: read_everything,
        applied: |_| Ok(true),
    },
    Scenario {
        name: "cells",
        changes_sheet: true,
        edit: set_cells,
        applied: cells_are_set,
    },
    Scenario {
        name: "style",
        changes_sheet: false,
        edit: add_style,
        applied: |_| Ok(true),
    },
    Scenario {
        name: "sheet",
        changes_sheet: true,
        edit: |workbook| workbook.new_sheet("Added").map(drop),
        applied: |workbook| Ok(workbook.sheet_names().contains(&"Added")),
    },
    Scenario {
        name: "note",
        changes_sheet: true,
        edit: |workbook| add_note(workbook, NOTES_SHEET),
        applied: |workbook| has_note(workbook, NOTES_SHEET),
    },
    Scenario {
        name: "note-on-data",
        changes_sheet: true,
        edit: |workbook| add_note(workbook, DATA_SHEET),
        applied: |workbook| has_note(workbook, DATA_SHEET),
    },
    Scenario {
        name: "thread",
        changes_sheet: true,
        edit: add_thread,
        applied: has_thread,
    },
    Scenario {
        name: "image",
        changes_sheet: false,
        edit: add_image,
        applied: has_image,
    },
    Scenario {
        name: "property",
        changes_sheet: false,
        edit: set_property,
        applied: has_property,
    },
    Scenario {
        name: "all",
        changes_sheet: true,
        edit: |workbook| {
            set_cells(workbook)?;
            add_style(workbook)?;
            workbook.new_sheet("Added")?;
            add_note(workbook, NOTES_SHEET)?;
            add_note(workbook, DATA_SHEET)?;
            add_thread(workbook)?;
            add_image(workbook)?;
            set_property(workbook)
        },
        applied: |workbook| {
            Ok(cells_are_set(workbook)?
                && workbook.sheet_names().contains(&"Added")
                && has_note(workbook, NOTES_SHEET)?
                && has_note(workbook, DATA_SHEET)?
                && has_thread(workbook)?
                && has_image(workbook)?
                && has_property(workbook)?)
        },
    },
];

/// Calls getters only. Reading must not change what a save writes.
fn read_everything(workbook: &mut Workbook) -> Result<()> {
    for sheet in SHEETS {
        workbook.get_rows(sheet)?;
        workbook.get_sparklines(sheet)?;
        workbook.get_picture_cells(sheet)?;
    }
    // One sheet only: its note part has the name that a guess from the sheet
    // index would give to the part of the next sheet.
    workbook.get_comments(NOTES_SHEET)?;
    workbook.get_pivot_tables();
    workbook.get_doc_props();
    workbook.get_custom_property("Total");
    Ok(())
}

fn set_cells(workbook: &mut Workbook) -> Result<()> {
    for sheet in SHEETS {
        workbook.set_cell_value(sheet, NEW_CELL, format!("new text on {sheet}"))?;
    }
    Ok(())
}

fn cells_are_set(workbook: &mut Workbook) -> Result<bool> {
    for sheet in SHEETS {
        let value = workbook.get_cell_value(sheet, NEW_CELL)?;
        if value.to_string() != format!("new text on {sheet}") {
            return Ok(false);
        }
    }
    Ok(true)
}

fn add_style(workbook: &mut Workbook) -> Result<()> {
    let font = FontStyle {
        name: Some("Courier New".to_string()),
        bold: true,
        ..FontStyle::default()
    };
    let style = Style {
        font: Some(font),
        ..Style::default()
    };
    workbook.add_style(&style).map(drop)
}

fn add_note(workbook: &mut Workbook, sheet: &str) -> Result<()> {
    let note = CommentConfig {
        cell: NOTE_CELL.to_string(),
        author: "Carol".to_string(),
        text: "new note".to_string(),
    };
    workbook.add_comment(sheet, &note)
}

fn has_note(workbook: &mut Workbook, sheet: &str) -> Result<bool> {
    let notes = workbook.get_comments(sheet)?;
    Ok(notes
        .iter()
        .any(|note| note.cell == NOTE_CELL && note.text == "new note"))
}

fn add_thread(workbook: &mut Workbook) -> Result<()> {
    let thread = ThreadedCommentInput {
        author: "Ann".to_string(),
        text: "new thread".to_string(),
        parent_id: None,
    };
    workbook
        .add_threaded_comment(NOTES_SHEET, THREAD_CELL, &thread)
        .map(drop)
}

fn has_thread(workbook: &mut Workbook) -> Result<bool> {
    let threads = workbook.get_threaded_comments(NOTES_SHEET)?;
    Ok(threads
        .iter()
        .any(|thread| thread.cell_ref == THREAD_CELL && thread.text == "new thread"))
}

fn add_image(workbook: &mut Workbook) -> Result<()> {
    let image = ImageConfig {
        data: b"new image".to_vec(),
        format: ImageFormat::Png,
        from_cell: IMAGE_CELL.to_string(),
        width_px: 64,
        height_px: 64,
    };
    workbook.add_image(DRAWING_SHEET, &image)
}

fn has_image(workbook: &mut Workbook) -> Result<bool> {
    let cells = workbook.get_picture_cells(DRAWING_SHEET)?;
    Ok(cells.iter().any(|cell| cell == IMAGE_CELL))
}

fn set_property(workbook: &mut Workbook) -> Result<()> {
    workbook.set_custom_property("Added", CustomPropertyValue::Int(5));
    Ok(())
}

fn has_property(workbook: &mut Workbook) -> Result<bool> {
    let value = workbook.get_custom_property("Added");
    Ok(matches!(value, Some(CustomPropertyValue::Int(5))))
}

/// Opens `input`, applies the edit, saves, and checks the reopened output.
fn save(input: &[u8], scenario: &Scenario, options: &OpenOptions) -> Result<Vec<u8>> {
    let mut workbook = Workbook::open_from_buffer_with_options(input, options)?;
    (scenario.edit)(&mut workbook)?;
    let output = workbook.save_to_buffer()?;
    let mut reopened = Workbook::open_from_buffer_with_options(&output, options)?;
    assert!(
        (scenario.applied)(&mut reopened)?,
        "{}: the edit is missing from the saved file",
        scenario.name
    );
    for sheet in reopened
        .sheet_names()
        .into_iter()
        .map(str::to_string)
        .collect::<Vec<_>>()
    {
        reopened.get_rows(&sheet)?;
        reopened.get_comments(&sheet)?;
    }
    Ok(output)
}

#[test]
fn package_content_survives_every_edit_in_every_mode() {
    let input = rich_workbook();
    let input_parts = parts(&input);
    let mut current: BTreeMap<Loss, String> = BTreeMap::new();
    for scenario in &SCENARIOS {
        for (mode, read_mode, aux_parts) in MODES {
            let options = OpenOptions::new().read_mode(read_mode).aux_parts(aux_parts);
            let mut record = |part: String, path: String, detail: String| {
                let loss = (scenario.name.to_string(), mode.to_string(), part, path);
                current.insert(loss, detail);
            };
            let output = match save(&input, scenario, &options) {
                Ok(output) => parts(&output),
                Err(error) => {
                    record("*".to_string(), "*".to_string(), error.to_string());
                    continue;
                }
            };
            for ((part, path), detail) in losses(&input_parts, &output, scenario.changes_sheet) {
                record(part, path, detail);
            }
            for Problem { part, what } in package_problems(&output) {
                record(part, format!("(package) {what}"), String::new());
            }
        }
    }

    let scenarios = SCENARIOS.map(|scenario| scenario.name);
    let modes = MODES.map(|(mode, _, _)| mode);
    let found: BTreeSet<Loss> = current.keys().cloned().collect();
    let universe = Universe {
        scenarios: &scenarios,
        modes: &modes,
        locations: &locations(&input_parts),
    };
    let known = universe.known_losses();
    let new: Vec<String> = current
        .iter()
        .filter(|(loss, _)| !known.contains(*loss))
        .map(|(loss, detail)| format!("{loss:?}: {detail}"))
        .collect();
    if std::env::var("SHEETKIT_PRINT_LOSSES").as_deref() == Ok("1") {
        for (file, source) in universe.render(&found) {
            print!("// ==> known_losses/{file}\n{source}");
        }
        println!("// ==> new losses\n{}", shorten(&new));
        return;
    }
    let fixed: Vec<String> = known
        .difference(&found)
        .map(|loss| format!("{loss:?}"))
        .collect();
    assert!(
        new.is_empty() && fixed.is_empty(),
        "{} content losses that are not listed in support/known_losses:\n{}\n\
         {} listed losses that no longer occur; delete their entries:\n{}",
        new.len(),
        shorten(&new),
        fixed.len(),
        shorten(&fixed),
    );
}

/// The first lines of a report, one per loss.
fn shorten(lines: &[String]) -> String {
    const LIMIT: usize = 200;
    let mut text = lines[..lines.len().min(LIMIT)].join("\n");
    if lines.len() > LIMIT {
        text.push_str(&format!("\n... and {} more", lines.len() - LIMIT));
    }
    text
}

#[test]
fn fixtures_are_consistent_packages() {
    for fixture in [rich_workbook(), chart_sheet_workbook()] {
        assert_package_consistent(&fixture);
        for (part, content) in parts(&fixture) {
            if !part.ends_with(".png") && !part.ends_with(".bin") {
                parse_xml(&content).unwrap_or_else(|error| panic!("{part}: {error}"));
            }
        }
    }
}

/// The rich package with one replacement in one part.
fn changed(part: &str, from: &str, to: &str) -> BTreeMap<String, Vec<u8>> {
    let input = rich_workbook();
    let text = part_text(&input, part);
    assert_eq!(text.matches(from).count(), 1, "{from} in {part}");
    parts(&with_part(&input, part, text.replace(from, to)))
}

/// The locations that the package `output` lost.
fn lost(output: &BTreeMap<String, Vec<u8>>, sheet_changed: bool) -> Vec<String> {
    losses(&parts(&rich_workbook()), output, sheet_changed)
        .into_keys()
        .map(|(part, path)| format!("{part}: {path}"))
        .collect()
}

#[test]
fn oracle_detects_every_kind_of_loss() {
    const STYLES: &str = "xl/styles.xml";
    const SHEET: &str = "xl/worksheets/sheet1.xml";
    let cell = "worksheet/sheetData/row[3]/c[B3]";
    let cases = [
        (
            "attribute removed",
            changed(STYLES, " relativeIndent=\"1\"", ""),
            vec!["xl/styles.xml: styleSheet/cellXfs/xf[1]/alignment@relativeIndent".to_string()],
        ),
        (
            "attribute changed",
            changed(STYLES, "readingOrder=\"2\"", "readingOrder=\"1\""),
            vec!["xl/styles.xml: styleSheet/cellXfs/xf[1]/alignment@readingOrder".to_string()],
        ),
        (
            "element removed",
            changed(STYLES, "<vertAlign val=\"superscript\"/>", ""),
            vec![
                "xl/styles.xml: styleSheet/fonts/font[1]/vertAlign".to_string(),
                "xl/styles.xml: styleSheet/fonts/font[1]/vertAlign@val".to_string(),
            ],
        ),
        (
            "text changed",
            changed(SHEET, "even header", "header"),
            vec![format!("{SHEET}: worksheet/headerFooter/evenHeader/text()")],
        ),
        (
            "content moved to another cell",
            changed(
                SHEET,
                "<c r=\"B3\"><v>20</v></c><c r=\"D3\"><v>30</v></c>",
                "<c r=\"B3\"><v>30</v></c><c r=\"D3\"><v>20</v></c>",
            ),
            vec![
                format!("{SHEET}: {cell}/v/text()"),
                format!("{SHEET}: worksheet/sheetData/row[3]/c[D3]/v/text()"),
            ],
        ),
        (
            "one of several equal items removed",
            changed(SHEET, "<cfvo type=\"num\" val=\"25\"/>", ""),
            ["", "@type", "@val"]
                .map(|suffix| {
                    let list = "worksheet/conditionalFormatting[B2:B4]/cfRule[3]/iconSet";
                    format!("{SHEET}: {list}/cfvo[2]{suffix}")
                })
                .to_vec(),
        ),
        (
            "children in another order",
            changed(
                SHEET,
                "<legacyDrawing r:id=\"rId2\"/><legacyDrawingHF r:id=\"rId3\"/>",
                "<legacyDrawingHF r:id=\"rId3\"/><legacyDrawing r:id=\"rId2\"/>",
            ),
            vec![format!("{SHEET}: worksheet/(child order)")],
        ),
        (
            "reference to another part",
            changed(
                SHEET,
                "<picture r:id=\"rId4\"/>",
                "<picture r:id=\"rId6\"/>",
            ),
            vec![format!("{SHEET}: worksheet/picture@r:id")],
        ),
        (
            "binary part changed",
            changed_bytes("xl/printerSettings/printerSettings1.bin"),
            vec!["xl/printerSettings/printerSettings1.bin: (bytes)".to_string()],
        ),
    ];
    for (case, output, expected) in cases {
        assert_eq!(lost(&output, false), expected, "{case}");
    }
}

fn changed_bytes(part: &str) -> BTreeMap<String, Vec<u8>> {
    parts(&with_part(&rich_workbook(), part, b"other".as_slice()))
}

#[test]
fn oracle_detects_broken_packages() {
    let without = |part: &str| {
        let mut output = parts(&rich_workbook());
        output.remove(part).expect("part of the fixture");
        output
    };
    let problems = |output: &BTreeMap<String, Vec<u8>>| -> Vec<String> {
        package_problems(output)
            .into_iter()
            .map(|Problem { part, what }| format!("{part}: {what}"))
            .collect()
    };

    let output = without("xl/comments2.xml");
    assert!(lost(&output, true).contains(&"xl/comments2.xml: (part)".to_string()));
    assert_eq!(
        problems(&output),
        [
            "[Content_Types].xml: override for absent part xl/comments2.xml",
            "xl/worksheets/_rels/sheet3.xml.rels: dangling target xl/comments2.xml",
        ]
    );

    let output = without("xl/drawings/_rels/vmlDrawing2.vml.rels");
    assert_eq!(
        lost(&output, false),
        [
            "xl/drawings/_rels/vmlDrawing2.vml.rels: Relationship[image -> xl/media/image1.png]",
            "xl/drawings/vmlDrawing2.vml: {}xml/v:shape[LH]/v:imagedata@o:relid",
        ]
    );
    assert_eq!(
        problems(&output),
        [
            "xl/drawings/vmlDrawing2.vml: imagedata@relid names no relationship",
            "xl/media/image1.png: unreachable from the package root",
        ]
    );

    let comments = concat!(
        "<Override PartName=\"/xl/comments2.xml\" ContentType=\"application/",
        "vnd.openxmlformats-officedocument.spreadsheetml.comments+xml\"/>"
    );
    let output = changed("[Content_Types].xml", comments, "");
    assert_eq!(
        problems(&output),
        ["xl/comments2.xml: only the generic XML content type"]
    );
    assert_eq!(lost(&output, false), ["xl/comments2.xml: (content type)"]);

    let output = changed(
        "xl/worksheets/sheet4.xml",
        " xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"",
        "",
    );
    let part = "xl/worksheets/sheet4.xml: (well-formed)".to_string();
    assert!(lost(&output, false).contains(&part));
}

#[test]
fn oracle_ignores_what_does_not_matter() {
    // Other prefixes for the same namespaces, other relationship ids, the other
    // spelling of a boolean, another attribute order, and another ZIP layout.
    let mut output = parts(&rich_workbook());
    let mut edit = |part: &str, replacements: &[(&str, &str)]| {
        let content = output.get_mut(part).expect("part of the fixture");
        let mut text = String::from_utf8(content.clone()).expect("UTF-8 part");
        for (from, to) in replacements {
            assert!(text.contains(from), "{from} in {part}");
            text = text.replace(from, to);
        }
        *content = text.into_bytes();
    };
    edit(
        "xl/drawings/drawing1.xml",
        &[
            ("xmlns:xdr=", "xmlns:draw="),
            ("<xdr:", "<draw:"),
            ("</xdr:", "</draw:"),
            ("xmlns:sle15=", "xmlns:s15="),
            ("Requires=\"sle15\"", "Requires=\"s15\""),
            ("r:embed=\"rId1\"", "r:embed=\"image\""),
        ],
    );
    edit(
        "xl/drawings/_rels/drawing1.xml.rels",
        &[("Id=\"rId1\"", "Id=\"image\"")],
    );
    edit(
        "xl/worksheets/sheet1.xml",
        &[
            ("collapsed=\"1\"", "collapsed=\"true\""),
            ("fitToPage=\"1\"", "fitToPage=\"true\""),
            (" spans=\"1:10\"", ""),
            (" operator=\"between\"", ""),
        ],
    );
    edit(
        "xl/tables/table1.xml",
        &[(
            "name=\"Sales\" displayName=\"Sales\"",
            "displayName=\"Sales\" name=\"Sales\"",
        )],
    );
    let output = parts(&rezip(&output));
    assert_eq!(lost(&output, false), Vec::<String>::new());
    assert_eq!(package_problems(&output), []);

    // The calculation chain may go only when a sheet changed.
    let mut output = output;
    output.remove("xl/calcChain.xml");
    assert_eq!(lost(&output, true), Vec::<String>::new());
    assert!(lost(&output, false).contains(&"xl/calcChain.xml: (part)".to_string()));
}
