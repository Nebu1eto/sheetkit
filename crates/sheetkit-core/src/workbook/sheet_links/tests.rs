use sheetkit_xml::relationships::{rel_types, Relationship};
use sheetkit_xml::worksheet::{Hyperlink, Hyperlinks};

use super::*;
use crate::hyperlink::{
    delete_cell_hyperlink, validate_hyperlinks, write_hyperlinks, CellHyperlink, HyperlinkType,
    VISITED,
};
use crate::test_random::{case_count, Rng};
use crate::workbook::{OpenOptions, ReadMode, Workbook};

const CELLS: [&str; 14] = [
    "A1", "$a$1", "B2", "b2", "C3", "D4", "E5", "A1:B2", "$A$1:b2", "B2:A1", "Z9", "A01",
    "no cell", "",
];

fn link_type(rng: &mut Rng) -> HyperlinkType {
    let number = rng.below(4);
    match rng.below(4) {
        0 => HyperlinkType::Internal(format!("Sheet1!A{}", number + 1)),
        1 => HyperlinkType::Email(format!("mailto:{number}@example.com")),
        _ => HyperlinkType::External(format!("https://example.com/{number}")),
    }
}

/// Give the only sheet of a new workbook links and relationships that SheetKit
/// does not write: repeated references and IDs, unused and missing ones.
fn store_odd_links(workbook: &mut Workbook, rng: &mut Rng) {
    let ids = [
        "rId1", "rId2", "rId02", "rId3", "rId9", "rId", "link", "rId+4",
    ];
    let links = (0..rng.below(9)).map(|_| Hyperlink {
        reference: rng.pick(&CELLS).to_string(),
        r_id: rng.one_in(3).then(|| rng.pick(&ids).to_string()),
        location: rng.one_in(3).then(|| "Sheet1!B2".to_string()),
        display: None,
        tooltip: None,
    });
    let hyperlinks = links.collect();
    let worksheet = workbook.worksheets[0].1.get_mut().unwrap();
    worksheet.hyperlinks = Some(Hyperlinks { hyperlinks });
    let relationships = (0..rng.below(9)).map(|number| Relationship {
        id: rng.pick(&ids).to_string(),
        rel_type: match rng.below(5) {
            0 => rel_types::PRINTER_SETTINGS.to_string(),
            _ => rel_types::HYPERLINK.to_string(),
        },
        target: format!("https://example.com/stored/{number}"),
        target_mode: Some("External".to_string()),
    });
    let relationships = Relationships {
        relationships: relationships.collect(),
        ..default_relationships()
    };
    workbook.worksheet_rels.insert(0, relationships);
}

/// The worksheet at `idx` and its relationships.
fn stored_links(workbook: &Workbook, idx: usize) -> (WorksheetXml, Relationships) {
    let worksheet = workbook.worksheet_ref_by_index(idx).unwrap().clone();
    let relationships = workbook.worksheet_rels.get(&idx).cloned();
    (
        worksheet,
        relationships.unwrap_or_else(default_relationships),
    )
}

/// Every kept index says what a new one says.
fn assert_indexes_fit(workbook: &Workbook, context: &str) {
    let indexes = workbook.worksheet_rels.links.lock().unwrap();
    for (idx, index) in indexes.iter() {
        let (worksheet, relationships) = stored_links(workbook, *idx);
        assert!(
            index.agrees_with(&worksheet, &relationships),
            "{context}: stale index of sheet {idx}"
        );
    }
}

/// Read or change links of a random sheet and compare with the scans.
fn use_links(workbook: &mut Workbook, rng: &mut Rng, context: &str) {
    let idx = rng.below(workbook.worksheets.len());
    let kind = rng.below(6);
    let sheet = workbook.worksheets[idx].0.clone();
    let (mut worksheet, mut relationships) = stored_links(workbook, idx);
    let unchanged = worksheet.hyperlinks.clone();
    if kind > 1 {
        // A write loads the sheet that an open left out or read in part.
        let complete = workbook.unread_sheet(idx).unwrap();
        worksheet = complete.unwrap_or(worksheet);
    }
    let shown = |result: crate::error::Result<_>| format!("{result:?}");
    match kind {
        0 | 1 => {
            for cell in CELLS {
                let expected =
                    crate::hyperlink::get_cell_hyperlink(&worksheet, &relationships, cell);
                let actual = workbook.get_cell_hyperlink(&sheet, cell);
                assert_eq!(shown(actual), shown(expected), "{context}, {cell}");
            }
            return;
        }
        _ if workbook.streamed_sheets.contains_key(&idx) => return,
        2 => {
            let cell = rng.pick(&CELLS);
            delete_cell_hyperlink(&mut worksheet, &mut relationships, cell).unwrap();
            workbook.delete_cell_hyperlink(&sheet, cell).unwrap();
        }
        kind => {
            let count = if kind == 3 { rng.below(6) } else { 1 };
            // The last ones are invalid, and rarely wanted.
            let valid = if rng.one_in(10) { CELLS.len() } else { 9 };
            let links: Vec<CellHyperlink<'_>> = (0..count)
                .map(|_| {
                    (
                        rng.pick(&CELLS[..valid]),
                        link_type(rng),
                        Some("shown"),
                        None,
                    )
                })
                .collect();
            let expected = validate_hyperlinks(&links)
                .map(|links| write_hyperlinks(&mut worksheet, &mut relationships, links));
            let actual = match links.as_slice() {
                [(cell, link, display, tooltip)] => {
                    workbook.set_cell_hyperlink(&sheet, cell, link.clone(), *display, *tooltip)
                }
                links => workbook.set_cell_hyperlinks(&sheet, links),
            };
            assert_eq!(format!("{actual:?}"), format!("{expected:?}"), "{context}");
            if expected.is_err() {
                worksheet.hyperlinks = unchanged;
            }
        }
    }
    let (actual, actual_relationships) = stored_links(workbook, idx);
    assert_eq!(actual.hyperlinks, worksheet.hyperlinks, "{context}");
    assert_eq!(actual_relationships, relationships, "{context}");
}

/// Save the workbook and open it again. Odd links may prevent either.
fn reopen(workbook: &mut Workbook, rng: &mut Rng) {
    let mode = rng.pick(&[ReadMode::Eager, ReadMode::Lazy, ReadMode::Stream]);
    let mut options = OpenOptions::new().read_mode(mode);
    if rng.one_in(3) {
        options = options.sheet_rows(2);
    }
    if rng.one_in(3) {
        options = options.sheets(vec!["Sheet1".to_string()]);
    }
    let reopened = workbook
        .save_to_buffer()
        .and_then(|bytes| Workbook::open_from_buffer_with_options(&bytes, &options));
    let is_readable = |workbook: &Workbook| {
        (0..workbook.worksheets.len()).all(|idx| workbook.worksheet_ref_by_index(idx).is_ok())
    };
    if let Some(reopened) = reopened.ok().filter(is_readable) {
        *workbook = reopened;
    }
}

const EDITS: usize = 20;

/// Edit something other than links. An edit that the workbook refuses is fine.
fn edit(workbook: &mut Workbook, kind: usize, rng: &mut Rng) {
    use crate::comment::CommentConfig;
    use crate::control::FormControlConfig;
    use crate::shape::{ShapeConfig, ShapeType};
    use crate::table::{TableColumn, TableConfig};

    let sheets: Vec<String> = workbook
        .worksheets
        .iter()
        .map(|(name, _)| name.clone())
        .collect();
    let sheet = rng.pick(&sheets);
    let cell = rng.pick(&["A1", "B2", "C3", "D7"]);
    let at = 1 + rng.below(4) as u32;
    let number = rng.below(1000);
    let column = rng.pick(&["A", "B", "C"]);
    let outcome = match kind {
        0 => workbook.insert_rows(&sheet, at, 1 + rng.below(2) as u32),
        1 => workbook.remove_row(&sheet, at),
        2 => workbook.insert_cols(&sheet, column, 1),
        3 => workbook.remove_col(&sheet, column),
        4 => workbook.duplicate_row(&sheet, at),
        5 => workbook.set_cell_value(&sheet, cell, 1.0),
        6 => workbook.set_cell_style(&sheet, cell, 0),
        7 => workbook.set_cell_formula(&sheet, cell, "Sheet1!A1+1"),
        8 => workbook.add_comment(
            &sheet,
            &CommentConfig {
                cell: cell.to_string(),
                author: "a".to_string(),
                text: "t".to_string(),
            },
        ),
        9 => workbook.remove_comment(&sheet, cell),
        10 => workbook.add_shape(
            &sheet,
            &ShapeConfig {
                shape_type: ShapeType::Rect,
                from_cell: "B2".to_string(),
                to_cell: "C3".to_string(),
                text: None,
                fill_color: None,
                line_color: None,
                line_width: None,
            },
        ),
        11 => workbook.add_table(
            &sheet,
            &TableConfig {
                name: format!("Table_{number}"),
                display_name: format!("Table_{number}"),
                range: "F10:F12".to_string(),
                columns: vec![TableColumn {
                    name: "c".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                }],
                ..Default::default()
            },
        ),
        12 => workbook.add_form_control(&sheet, FormControlConfig::button("E8", "b")),
        13 => workbook.copy_sheet(&sheet, &format!("C{number}")).map(drop),
        14 => workbook.delete_sheet(&sheet),
        15 => workbook.new_sheet(&format!("N{number}")).map(drop),
        16 => workbook.set_sheet_name(&sheet, &format!("R{number}")),
        17 => workbook.set_cell_values(&sheet, vec![("B9".to_string(), "x".into())]),
        18 => {
            let writer = workbook.new_stream_writer(&format!("W{number}"));
            writer.and_then(|mut writer| {
                writer.write_row(1, &["x".into()])?;
                workbook.apply_stream_writer(writer).map(drop)
            })
        }
        _ => {
            reopen(workbook, rng);
            Ok(())
        }
    };
    drop(outcome);
}

#[test]
fn indexed_links_agree_with_scans_on_random_edits() {
    for seed in 0..case_count(100) {
        let rng = &mut Rng::new(seed);
        let mut workbook = Workbook::new();
        workbook.new_sheet("Other").unwrap();
        if !seed.is_multiple_of(3) {
            store_odd_links(&mut workbook, rng);
        }
        for step in 0..40 {
            let context = format!("seed {seed}, step {step}");
            if rng.one_in(4) {
                let kind = rng.below(EDITS);
                edit(&mut workbook, kind, rng);
                assert_indexes_fit(&workbook, &format!("{context}, edit {kind}"));
            } else {
                use_links(&mut workbook, rng, &context);
            }
        }
    }
}

/// Every way to change the links or the relationships behind an index that
/// exists.
#[test]
fn no_edit_leaves_a_stale_index() {
    for kind in 0..EDITS {
        for seed in 0..12 {
            let rng = &mut Rng::new(seed);
            let mut workbook = Workbook::new();
            workbook.new_sheet("Other").unwrap();
            for sheet in ["Sheet1", "Other"] {
                for cell in ["A1", "B2", "C3", "A1:B2"] {
                    let link = HyperlinkType::External("https://example.com".into());
                    workbook
                        .set_cell_hyperlink(sheet, cell, link, None, None)
                        .unwrap();
                }
            }
            assert_eq!(workbook.worksheet_rels.links.lock().unwrap().len(), 2);
            edit(&mut workbook, kind, rng);
            assert_indexes_fit(&workbook, &format!("edit {kind}, seed {seed}"));
            for step in 0..6 {
                use_links(
                    &mut workbook,
                    rng,
                    &format!("edit {kind}, seed {seed}, step {step}"),
                );
            }
        }
    }
}

/// Cell edits between link edits keep the index, and neither reads the links
/// that are there already.
#[test]
fn the_work_for_a_link_does_not_grow_with_the_links() {
    let count = 1_000;
    let mut workbook = Workbook::new();
    let url = |row: usize| HyperlinkType::External(format!("https://example.com/{row}"));
    let cell = |row: usize| format!("A{row}");
    let mut visited = |what: &str, change: &mut dyn FnMut(&mut Workbook, usize)| {
        VISITED.set(0);
        (1..=count).for_each(|row| change(&mut workbook, row));
        let visits = VISITED.get();
        assert!(visits < count * 12, "{what}: {visits}");
    };
    visited("set", &mut |workbook, row| {
        workbook.set_cell_value("Sheet1", &cell(row), "x").unwrap();
        workbook.set_cell_style("Sheet1", &cell(row), 0).unwrap();
        workbook
            .set_cell_hyperlink("Sheet1", &cell(row), url(row), None, None)
            .unwrap();
    });
    visited("get", &mut |workbook, row| {
        assert!(workbook
            .get_cell_hyperlink("Sheet1", &cell(row))
            .unwrap()
            .is_some());
        assert!(workbook
            .get_cell_hyperlink("Sheet1", &format!("B{row}"))
            .unwrap()
            .is_none());
    });
    visited("replace", &mut |workbook, row| {
        workbook
            .set_cell_hyperlink("Sheet1", &cell(row), url(row + count), None, None)
            .unwrap();
    });
    visited("delete", &mut |workbook, row| {
        workbook
            .delete_cell_hyperlink("Sheet1", &cell(row))
            .unwrap();
    });
    assert!(workbook
        .worksheet_ref("Sheet1")
        .unwrap()
        .hyperlinks
        .is_none());
}

/// A list that changed behind the index is noticed by its length or by the entry
/// that is looked up.
#[test]
fn an_index_that_does_not_fit_is_built_again() {
    let mut workbook = Workbook::new();
    for cell in ["A1", "B2"] {
        let link = HyperlinkType::Internal(format!("Sheet1!{cell}"));
        workbook
            .set_cell_hyperlink("Sheet1", cell, link, None, None)
            .unwrap();
    }
    let (mut worksheet, relationships) = stored_links(&workbook, 0);
    let index = HyperlinkIndex::build(&worksheet, &relationships);
    let key = crate::hyperlink::hyperlink_ref_key("A1").ok();
    let is_current = |worksheet: &WorksheetXml| {
        index.is_current(worksheet, &relationships, std::iter::once(key))
    };
    assert!(is_current(&worksheet));
    worksheet.hyperlinks.as_mut().unwrap().hyperlinks[0].reference = "C1".into();
    assert!(!is_current(&worksheet));
    worksheet.hyperlinks.as_mut().unwrap().hyperlinks.pop();
    assert!(!is_current(&worksheet));
}
