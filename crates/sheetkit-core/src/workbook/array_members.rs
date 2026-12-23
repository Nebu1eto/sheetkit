//! The cells of array formulas over several cells, whose values only the formula sets.
//!
//! As in Excel, a write must not change a part of such a range. It may write the first
//! cell, which holds the formula and replaces it, alone or together with other cells.

use crate::formula::eval::CellArea;
use crate::formula::filled_cells::{array_range, FilledCells};
use crate::utils::cell_ref::coordinates_to_cell_name;

use super::cell_ops::{find_cell, CellTargets};
use super::*;

/// The ranges of the array formulas over several cells, by sheet index. The first write
/// to a sheet collects them.
///
/// An entry is dropped when an array formula of its sheet moves or appears. It may still
/// hold the range of a formula that is gone; a search looks at the first cell.
#[derive(Default)]
pub(super) struct ArrayRanges {
    sheets: Vec<Option<FilledCells<()>>>,
}

impl ArrayRanges {
    /// Drops the ranges of the sheet at `idx`, because its array formulas change.
    pub(super) fn forget(&mut self, idx: usize) {
        if let Some(ranges) = self.sheets.get_mut(idx) {
            *ranges = None;
        }
    }

    /// Drops the ranges of all sheets, because sheets have other indexes.
    pub(super) fn clear(&mut self) {
        self.sheets.clear();
    }

    /// The ranges of `ws`, the complete sheet at `idx`.
    fn of_sheet(&mut self, idx: usize, ws: &WorksheetXml) -> &FilledCells<()> {
        if self.sheets.len() <= idx {
            self.sheets.resize_with(idx + 1, || None);
        }
        self.sheets[idx].get_or_insert_with(|| collect_ranges(ws))
    }

    /// Refuses a write to the cell `(col, row)` of `ws`, the complete sheet at `idx`,
    /// when an array formula in another cell fills it.
    pub(super) fn check_write(
        &mut self,
        idx: usize,
        ws: &WorksheetXml,
        col: u32,
        row: u32,
    ) -> Result<()> {
        match range_around(self.of_sheet(idx, ws), ws, col, row) {
            Some(range) if (range.min_col, range.min_row) != (col, row) => {
                Err(member_error(range, col, row))
            }
            _ => Ok(()),
        }
    }

    /// Refuses writes to `targets` in `ws`, the complete sheet at `idx`, when one of
    /// them is a cell that an array formula fills and none is the first cell of its
    /// range. The error names the first such cell by row and column.
    ///
    /// The cells of `targets` are sorted.
    pub(super) fn check_writes(
        &mut self,
        idx: usize,
        ws: &WorksheetXml,
        targets: &CellTargets,
    ) -> Result<()> {
        let ranges = self.of_sheet(idx, ws);
        if ranges.is_empty() {
            return Ok(());
        }
        let is_target = |cell: &(u32, u32)| {
            targets.filled.binary_search(cell).is_ok()
                || targets.cleared.binary_search(cell).is_ok()
        };
        let refused = |&(row, col): &(u32, u32)| {
            let range = range_around(ranges, ws, col, row)?;
            (!is_target(&(range.min_row, range.min_col))).then_some((row, col, range))
        };
        let filled = targets.filled.iter().find_map(refused);
        let cleared = targets.cleared.iter().find_map(refused);
        match filled
            .into_iter()
            .chain(cleared)
            .min_by_key(|found| (found.0, found.1))
        {
            Some((row, col, range)) => Err(member_error(range, col, row)),
            None => Ok(()),
        }
    }
}

/// The ranges of the array formulas over several cells in `ws`. Those that share a cell
/// are left out; Excel opens no file with them.
fn collect_ranges(ws: &WorksheetXml) -> FilledCells<()> {
    let cells = ws
        .sheet_data
        .rows
        .iter()
        .flat_map(|row| row.cells.iter().map(|cell| (cell, row.r)));
    let ranges = cells.filter_map(|(cell, row)| array_range(cell, row));
    FilledCells::new(ranges.map(|range| (range, ())).collect())
}

/// The range out of `ranges` that holds the cell `(col, row)`, if its first cell in `ws`
/// still has the array formula.
fn range_around(
    ranges: &FilledCells<()>,
    ws: &WorksheetXml,
    col: u32,
    row: u32,
) -> Option<CellArea> {
    let &(range, ()) = ranges.find(col, row)?;
    let first = find_cell(ws, range.min_col, range.min_row)?;
    (array_range(first, range.min_row) == Some(range)).then_some(range)
}

#[cold]
fn member_error(range: CellArea, col: u32, row: u32) -> Error {
    let names = [
        (col, row),
        (range.min_col, range.min_row),
        (range.max_col, range.max_row),
    ]
    .map(|(col, row)| coordinates_to_cell_name(col, row));
    let [Ok(cell), Ok(first), Ok(last)] = names else {
        return Error::Internal("array formula range is outside the grid".to_string());
    };
    Error::InvalidArgument(format!(
        "cell {cell} is part of the array formula in {first}:{last}; change {first}, or write the whole range"
    ))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::test_random::{case_count, Rng};

    const COLUMNS: [&str; 6] = ["A", "B", "C", "D", "E", "F"];
    const ROWS: usize = 8;

    fn cell_with(col: u32, row: u32, value: &str, range: Option<&str>) -> Cell {
        Cell {
            r: crate::utils::cell_ref::compact_cell_ref(col, row).unwrap(),
            col,
            v: Some(value.to_string()),
            f: range.map(|range| {
                Box::new(CellFormula {
                    t: Some("array".to_string()),
                    reference: Some(range.to_string()),
                    value: Some("{1,2;3,4}*2".to_string()),
                    ..Default::default()
                })
            }),
            ..Default::default()
        }
    }

    /// Numbers in A1:F8, and array formulas in B2:B4, D2:E3, and C6:F6.
    fn store_arrays(worksheet: &mut WorksheetXml) {
        let ranges = [(2, 2, "B2:B4"), (4, 2, "D2:E3"), (3, 6, "C6:F6")];
        let rows = (1..=ROWS as u32).map(|row| Row {
            r: row,
            cells: (1..=COLUMNS.len() as u32)
                .map(|col| {
                    let range = ranges.iter().find(|range| (range.0, range.1) == (col, row));
                    cell_with(
                        col,
                        row,
                        &format!("{}", 100 * row + col),
                        range.map(|range| range.2),
                    )
                })
                .collect(),
            ..Default::default()
        });
        worksheet.sheet_data.rows = rows.collect();
    }

    fn value(rng: &mut Rng) -> CellValue {
        rng.pick(&[
            CellValue::Empty,
            CellValue::Number(-1.0),
            CellValue::Formula {
                expr: "1+1".to_string(),
                result: None,
            },
        ])
    }

    fn edit(workbook: &mut Workbook, rng: &mut Rng) {
        let names: Vec<String> = workbook
            .worksheets
            .iter()
            .map(|sheet| sheet.0.clone())
            .collect();
        let sheet = rng.pick(&names);
        let row = 1 + rng.below(ROWS) as u32;
        let col = rng.pick(&COLUMNS);
        let cell = format!("{col}{row}");
        let outcome = match rng.below(16) {
            0..=3 => workbook.set_cell_value(&sheet, &cell, value(rng)),
            4 | 5 => {
                let data = (0..2).map(|_| vec![value(rng), value(rng)]).collect();
                workbook.set_sheet_data(&sheet, data, row, 1 + rng.below(5) as u32)
            }
            6 => workbook.set_row_height(&sheet, row, 20.0),
            7 => workbook.set_cell_style(&sheet, &cell, 0),
            8 => workbook.insert_rows(&sheet, row, 1),
            9 => workbook.remove_row(&sheet, row),
            10 => workbook.duplicate_row(&sheet, row),
            11 => workbook.insert_cols(&sheet, col, 1),
            12 => workbook.remove_col(&sheet, col),
            13 => workbook
                .copy_sheet(&sheet, &format!("Copy{}", rng.below(1000)))
                .map(drop),
            14 if names.len() > 2 => workbook.delete_sheet(&sheet),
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

    /// The cells of a sheet that no calculation may change: those without a formula that
    /// no array formula fills.
    fn free_cells(ws: &WorksheetXml) -> Vec<(u32, u32, Option<String>)> {
        let ranges = collect_ranges(ws);
        let rows = ws.sheet_data.rows.iter();
        let cells = rows.flat_map(|row| row.cells.iter().map(|cell| (cell, row.r)));
        cells
            .filter(|(cell, row)| cell.f.is_none() && ranges.find(cell.col, *row).is_none())
            .map(|(cell, row)| (cell.col, row, cell.v.clone()))
            .collect()
    }

    #[test]
    fn the_kept_ranges_agree_with_new_ones_on_random_edits() {
        let (mut compared, mut found) = (0, 0);
        let cases = case_count(100);
        for seed in 0..cases {
            let rng = &mut Rng::new(seed);
            let mut workbook = Workbook::new();
            workbook.new_sheet("Other").unwrap();
            for (_, worksheet) in &mut workbook.worksheets {
                store_arrays(worksheet.get_mut().unwrap());
            }
            for step in 0..30 {
                for idx in 0..workbook.worksheets.len() {
                    workbook.ensure_hydrated(idx).unwrap();
                    let ws = workbook.worksheets[idx].1.get().unwrap();
                    workbook.array_ranges.of_sheet(idx, ws);
                }
                edit(&mut workbook, rng);
                for (idx, kept) in workbook.array_ranges.sheets.iter().enumerate() {
                    let Some(kept) = kept else { continue };
                    let ws = workbook.worksheet_ref_by_index(idx).unwrap();
                    let new = collect_ranges(ws);
                    for (col, row) in (1..=9).flat_map(|col| (1..=12).map(move |row| (col, row))) {
                        let range = range_around(kept, ws, col, row);
                        assert_eq!(
                            range,
                            range_around(&new, ws, col, row),
                            "seed {seed}, step {step}, sheet {idx}, column {col}, row {row}"
                        );
                        compared += 1;
                        found += u32::from(range.is_some());
                    }
                }
                let before: Vec<_> = (0..workbook.worksheets.len())
                    .map(|idx| {
                        // The calculation reads the rows beyond a row limit too.
                        workbook.ensure_hydrated(idx).unwrap();
                        free_cells(workbook.worksheet_ref_by_index(idx).unwrap())
                    })
                    .collect();
                workbook.calculate_all().unwrap();
                for (idx, before) in before.iter().enumerate() {
                    let after = free_cells(workbook.worksheet_ref_by_index(idx).unwrap());
                    assert_eq!(&after, before, "seed {seed}, step {step}, sheet {idx}");
                }
            }
        }
        assert!(compared > cases * 2_000, "too few compared: {compared}");
        assert!(u64::from(found) > cases * 50, "too few found: {found}");
    }

    /// Edits that move no array formula keep the ranges, so a write after each of them
    /// does not read the whole sheet.
    #[test]
    fn edits_between_writes_keep_the_ranges() {
        let mut workbook = Workbook::new();
        store_arrays(workbook.worksheets[0].1.get_mut().unwrap());
        workbook.set_cell_value("Sheet1", "A1", 1.0).unwrap();
        let edits: [fn(&mut Workbook) -> Result<()>; 6] = [
            |workbook| workbook.set_row_height("Sheet1", 1, 20.0),
            |workbook| workbook.set_col_width("Sheet1", "A", 20.0),
            |workbook| workbook.set_cell_style("Sheet1", "B3", 0),
            |workbook| workbook.merge_cells("Sheet1", "A7", "A8"),
            |workbook| workbook.set_cell_value("Sheet1", "B2", 1.0),
            |workbook| workbook.calculate_all(),
        ];
        for edit in edits {
            edit(&mut workbook).unwrap();
            assert!(workbook.array_ranges.sheets[0].is_some());
        }
        workbook.insert_rows("Sheet1", 1, 1).unwrap();
        assert!(workbook.array_ranges.sheets[0].is_none());
    }
}
