//! The kept shared-formula index against one that is built after every edit.

use super::*;
use crate::formula::shared::build_index;
use crate::test_random::{case_count, Rng};

const COLUMNS: [&str; 5] = ["A", "B", "C", "D", "E"];
const ROWS: usize = 7;

/// A cell with the formula `text`; a member of `group`, if there is one.
fn formula_cell(col: u32, row: u32, text: Option<&str>, group: Option<u32>) -> Cell {
    Cell {
        r: crate::utils::cell_ref::compact_cell_ref(col, row).unwrap(),
        col,
        f: Some(Box::new(CellFormula {
            t: group.map(|_| "shared".to_string()),
            si: group,
            value: text.map(str::to_string),
            ..Default::default()
        })),
        ..Default::default()
    }
}

/// Fill the sheet with groups: whole ones, some with several texts, some
/// without any.
fn store_groups(worksheet: &mut WorksheetXml, rng: &mut Rng, names_a_sheet: bool) {
    let texts = ["A1*2", "SUM(A1:B2)", "$A$1+B1"];
    for row in 1..=ROWS as u32 {
        let mut cells = Vec::new();
        for col in 1..=COLUMNS.len() as u32 {
            let group = Some(rng.below(4) as u32);
            let text = rng.pick(&texts);
            let text = if names_a_sheet && rng.one_in(5) {
                "Other!A1"
            } else {
                text
            };
            match rng.below(6) {
                0 => cells.push(formula_cell(col, row, Some(text), group)),
                1 => cells.push(formula_cell(col, row, Some(text), None)),
                2 | 3 => cells.push(formula_cell(col, row, None, group)),
                4 => cells.push(formula_cell(col, row, Some(""), group)),
                _ => {}
            }
        }
        worksheet.sheet_data.rows.push(Row {
            r: row,
            cells,
            ..Default::default()
        });
    }
}

fn cell_name(rng: &mut Rng) -> String {
    format!("{}{}", rng.pick(&COLUMNS), 1 + rng.below(ROWS))
}

fn value(rng: &mut Rng) -> CellValue {
    let formula = |expr: &str| CellValue::Formula {
        expr: expr.to_string(),
        result: None,
    };
    rng.pick(&[
        CellValue::Empty,
        CellValue::Number(1.0),
        CellValue::Date(45_000.0),
        "text".into(),
        formula("B1+1"),
        formula("Other!B1"),
    ])
}

fn edit(workbook: &mut Workbook, rng: &mut Rng) {
    let names: Vec<String> = workbook
        .worksheets
        .iter()
        .map(|(name, _)| name.clone())
        .collect();
    let sheet = rng.pick(&names);
    let cell = cell_name(rng);
    let row = 1 + rng.below(ROWS) as u32;
    let outcome = match rng.below(24) {
        0..=7 => workbook.set_cell_value(&sheet, &cell, value(rng)),
        8..=10 => {
            let count = 1 + rng.below(3);
            let writes = (0..count).map(|_| (cell_name(rng), value(rng))).collect();
            workbook.set_cell_values(&sheet, writes)
        }
        11 => workbook.set_sheet_data(&sheet, vec![vec![value(rng), value(rng)]], row, 2),
        12 => workbook.fill_formula(&sheet, "C2:C4", "A1+1"),
        13 => workbook.fill_formula(&sheet, "C2:C4", "Other!A1+1"),
        14 => workbook.set_cell_style(&sheet, &cell, 0),
        15 => {
            let link = crate::hyperlink::HyperlinkType::Internal("Sheet1!A1".into());
            workbook.set_cell_hyperlink(&sheet, &cell, link, None, None)
        }
        16 => workbook.insert_rows(&sheet, row, 1),
        17 => workbook.remove_row(&sheet, row),
        18 => workbook.duplicate_row(&sheet, row),
        19 => workbook.set_sheet_name("Other", "Another"),
        20 => workbook
            .copy_sheet(&sheet, &format!("Copy{}", rng.below(1000)))
            .map(drop),
        21 if names.len() > 2 => workbook.delete_sheet(&sheet),
        22 => workbook.calculate_all(),
        _ => {
            let options = match rng.below(3) {
                0 => OpenOptions::new().sheet_rows(3),
                1 => OpenOptions::new().read_mode(ReadMode::Lazy),
                _ => OpenOptions::new(),
            };
            let bytes = workbook.save_to_buffer().unwrap();
            *workbook = Workbook::open_from_buffer_with_options(&bytes, &options).unwrap();
            Ok(())
        }
    };
    drop(outcome);
}

#[test]
fn the_kept_index_agrees_with_a_new_one_on_random_edits() {
    let mut survived = 0;
    let cases = case_count(100);
    for seed in 0..cases {
        let rng = &mut Rng::new(seed);
        let mut workbook = Workbook::new();
        workbook.new_sheet("Other").unwrap();
        for (_, worksheet) in &mut workbook.worksheets {
            let worksheet = worksheet.get_mut().unwrap();
            store_groups(worksheet, rng, seed % 2 == 0);
        }
        for step in 0..30 {
            for idx in 0..workbook.worksheets.len() {
                workbook.shared_formula_index(idx).unwrap();
            }
            edit(&mut workbook, rng);
            let kept = workbook.shared_formulas.get_mut().unwrap().clone();
            survived += kept.len();
            for (idx, index) in kept {
                let new = build_index(workbook.worksheet_ref_by_index(idx).unwrap());
                assert!(
                    index.agrees_with(&new),
                    "seed {seed}, step {step}: stale index of sheet {idx}: {index:?}, not {new:?}"
                );
            }
        }
    }
    assert!(survived > cases as usize * 20, "too few kept: {survived}");
}

/// Writes that change no shared formula keep the index, so reads between them
/// do not collect it again.
#[test]
fn reads_between_writes_use_one_index() {
    let mut workbook = Workbook::new();
    let rows = (1..=200).map(|row| Row {
        r: row,
        cells: vec![formula_cell(2, row, (row == 1).then_some("A1*2"), Some(0))],
        ..Default::default()
    });
    let worksheet = workbook.worksheets[0].1.get_mut().unwrap();
    worksheet.sheet_data.rows = rows.collect();
    let index = workbook.shared_formula_index(0).unwrap();
    for row in 2..=200 {
        let formula = workbook
            .get_cell_value("Sheet1", &format!("B{row}"))
            .unwrap();
        let expected = format!("A{row}*2");
        assert!(matches!(formula, CellValue::Formula { expr, .. } if expr == expected));
        let cell = format!("D{row}");
        workbook.set_cell_value("Sheet1", &cell, 1.0).unwrap();
        workbook.set_cell_formula("Sheet1", &cell, "A1+1").unwrap();
        workbook
            .set_cell_values("Sheet1", vec![(cell.clone(), "x".into())])
            .unwrap();
        workbook.set_cell_style("Sheet1", &cell, 0).unwrap();
        // A follower holds no text that another cell needs.
        workbook
            .set_cell_value("Sheet1", &format!("B{row}"), 1.0)
            .unwrap();
    }
    assert!(Arc::ptr_eq(
        &index,
        &workbook.shared_formula_index(0).unwrap()
    ));

    workbook
        .set_cell_formula("Sheet1", "D1", "Other!A1")
        .unwrap();
    assert!(!Arc::ptr_eq(
        &index,
        &workbook.shared_formula_index(0).unwrap()
    ));
}

/// Code that gets the whole worksheet to change may change any formula.
#[test]
fn mutable_access_to_a_worksheet_drops_its_index() {
    let mut workbook = Workbook::new();
    let edits: [fn(&mut Workbook); 3] = [
        |workbook| assert!(workbook.worksheet_mut("Sheet1").is_ok()),
        |workbook| assert!(workbook.worksheet_mut_by_index(0).is_ok()),
        |workbook| workbook.mark_sheet_dirty(0),
    ];
    for edit in edits {
        workbook.shared_formula_index(0).unwrap();
        edit(&mut workbook);
        assert!(workbook.shared_formulas.get_mut().unwrap().is_empty());
    }
}
