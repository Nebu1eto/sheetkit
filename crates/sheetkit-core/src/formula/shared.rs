//! Shared formulas: groups of cells that store one formula text.
//!
//! The master cell of a group holds the text; every other cell (a follower)
//! holds only the group index `si`, and its formula is the master's text with
//! relative references moved by the distance between the two cells.

use std::collections::{HashMap, HashSet};

use sheetkit_xml::worksheet::{CellFormula, WorksheetXml};

use crate::cell_ref_shift::{move_within_grid, shift_all_references};
use crate::error::Result;
use crate::formula::budget::FormulaBudget;
use crate::formula::filled_cells::{array_range, filled_area, FilledCells};

/// The master of every shared-formula group of one sheet, by group index, and the
/// cells of the array formulas over several cells.
#[derive(Debug)]
pub(crate) struct SharedFormulaIndex {
    masters: HashMap<u32, Master>,
    arrays: FilledCells<u32>,
    kept_arrays: FilledCells<()>,
    names_a_sheet: bool,
}

#[derive(Debug, PartialEq)]
struct Master {
    col: u32,
    row: u32,
    text: String,
}

/// Collects the masters of `ws`: for each group index, the first cell in
/// sheet order that carries formula text. The `ref` attribute is not used, so
/// a master outside its own range still counts.
pub(crate) fn build_index(ws: &WorksheetXml) -> SharedFormulaIndex {
    let mut masters = HashMap::new();
    let mut arrays = Vec::new();
    let mut kept_arrays = Vec::new();
    let mut names_a_sheet = false;
    for row in &ws.sheet_data.rows {
        for cell in &row.cells {
            let Some(formula) = cell.f.as_deref() else {
                continue;
            };
            let Some(text) = own_text(formula) else {
                continue;
            };
            names_a_sheet = names_a_sheet || text.contains('!');
            match filled_area(cell, row.r) {
                Some(area) => arrays.push(area),
                None => kept_arrays.extend(array_range(cell, row.r).map(|area| (area, ()))),
            }
            let Some(si) = group(formula) else {
                continue;
            };
            masters.entry(si).or_insert_with(|| Master {
                col: cell.col,
                row: row.r,
                text: text.to_string(),
            });
        }
    }
    SharedFormulaIndex {
        masters,
        arrays: FilledCells::new(arrays),
        kept_arrays: FilledCells::new(kept_arrays),
        names_a_sheet,
    }
}

impl SharedFormulaIndex {
    /// The cells that array formulas over several cells and dynamic arrays fill as the
    /// file stores them, each with the number that [`filled_area`] gives. An index kept
    /// during edits may still hold those of a formula that is gone.
    pub(crate) fn arrays(&self) -> &FilledCells<u32> {
        &self.arrays
    }

    /// The cells of the array formulas over several cells that SheetKit does not calculate
    /// because of their range. It can hold those of a formula that is gone as well.
    pub(crate) fn kept_arrays(&self) -> &FilledCells<()> {
        &self.kept_arrays
    }

    /// Whether the text of any formula cell, shared or not, may contain a
    /// sheet name. Without one, no cell of the sheet refers to another sheet.
    pub(crate) fn names_a_sheet(&self) -> bool {
        self.names_a_sheet
    }

    /// Whether this index, kept during edits, answers like `new`. It may still
    /// say that a formula names a sheet when none does any more.
    #[cfg(test)]
    pub(crate) fn agrees_with(&self, new: &Self) -> bool {
        self.masters == new.masters && (self.names_a_sheet || !new.names_a_sheet)
    }

    /// The groups whose master text matches `is_wanted`, in ascending order.
    pub(crate) fn groups_where(&self, is_wanted: impl Fn(&str) -> bool) -> Vec<u32> {
        let wanted = self.masters.iter();
        let mut groups: Vec<u32> = wanted
            .filter(|(_, master)| is_wanted(&master.text))
            .map(|(&si, _)| si)
            .collect();
        groups.sort_unstable();
        groups
    }
}

/// The group index of a follower: a shared formula cell without text of its
/// own. `None` for every other formula, also for a member that has text.
pub(crate) fn follower_group(formula: &CellFormula) -> Option<u32> {
    match own_text(formula) {
        Some(_) => None,
        None => group(formula),
    }
}

/// Text of a follower, derived from its master by offset. `None` when the
/// group has no master.
///
/// Relative references that would leave the grid stay at its edge, as in the
/// formula text that `get_cell_value` returns for the same cell.
pub(crate) fn follower_text(
    index: &SharedFormulaIndex,
    si: u32,
    col: u32,
    row: u32,
) -> Result<Option<String>> {
    let Some(master) = index.masters.get(&si) else {
        return Ok(None);
    };
    let shift = move_within_grid((master.col, master.row), (col, row));
    shift_all_references(&master.text, shift).map(Some)
}

/// Rewrites every cell of the given groups as a plain formula and removes
/// `t`, `ref`, `si`. Cached values stay. Followers of a group without a
/// master have no text to derive and are left as they are.
///
/// The work is charged to `budget`, a mutation budget, before any cell
/// changes: on error `ws` is unchanged. A second call finds no such group and
/// does nothing.
pub(crate) fn materialize_groups(
    ws: &mut WorksheetXml,
    groups: &[u32],
    budget: &mut FormulaBudget,
) -> Result<()> {
    let members = plan_members(ws, Some(groups), budget)?;
    replace_members(ws, members);
    Ok(())
}

/// Applies [`materialize_groups`] to every group of the sheet.
pub(crate) fn materialize_all(ws: &mut WorksheetXml, budget: &mut FormulaBudget) -> Result<()> {
    let members = plan_members(ws, None, budget)?;
    replace_members(ws, members);
    Ok(())
}

/// Charges to `budget` what [`materialize_groups`] charges for `groups`, or
/// [`materialize_all`] for `None`, and changes nothing. An edit that
/// materializes groups of several sheets checks all of them this way first.
pub(crate) fn check_materialization(
    ws: &WorksheetXml,
    groups: Option<&[u32]>,
    budget: &mut FormulaBudget,
) -> Result<()> {
    plan_members(ws, groups, budget).map(drop)
}

/// Row and cell position of a group member and the text it gets, `None` when it
/// keeps its own.
type Member = (usize, usize, Option<String>);

/// The members of the groups `only`, or of every group, charged to `budget`.
fn plan_members(
    ws: &WorksheetXml,
    only: Option<&[u32]>,
    budget: &FormulaBudget,
) -> Result<Vec<Member>> {
    let mut index = build_index(ws);
    if let Some(only) = only {
        let only: HashSet<u32> = only.iter().copied().collect();
        index.masters.retain(|si, _| only.contains(si));
    }
    let mut members = Vec::new();
    if index.masters.is_empty() {
        return Ok(members);
    }
    for (row_pos, row) in ws.sheet_data.rows.iter().enumerate() {
        for (cell_pos, cell) in row.cells.iter().enumerate() {
            let Some(formula) = cell.f.as_deref() else {
                continue;
            };
            let Some(si) = group(formula) else {
                continue;
            };
            let Some(master) = index.masters.get(&si) else {
                continue;
            };
            budget.charge_mutation_cells(1)?;
            let text = if own_text(formula).is_some() {
                None
            } else {
                budget.charge_mutation_input(master.text.len() as u64)?;
                let text = follower_text(&index, si, cell.col, row.r)?;
                budget.charge_mutation_output(text.as_ref().map_or(0, String::len) as u64)?;
                text
            };
            members.push((row_pos, cell_pos, text));
        }
    }
    Ok(members)
}

/// Turns the planned members into plain formulas.
fn replace_members(ws: &mut WorksheetXml, members: Vec<Member>) {
    for (row_pos, cell_pos, text) in members {
        if let Some(formula) = &mut ws.sheet_data.rows[row_pos].cells[cell_pos].f {
            formula.t = None;
            formula.reference = None;
            formula.si = None;
            if text.is_some() {
                formula.value = text;
            }
        }
    }
}

/// The group index of a member of a shared formula, master or follower.
fn group(formula: &CellFormula) -> Option<u32> {
    formula
        .si
        .filter(|_| formula.t.as_deref() == Some("shared"))
}

/// The formula text that the cell itself stores, if it is not empty.
fn own_text(formula: &CellFormula) -> Option<&str> {
    formula.value.as_deref().filter(|text| !text.is_empty())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::error::Error;
    use crate::formula::budget::FormulaLimits;
    use crate::utils::cell_ref::cell_name_to_coordinates;
    use sheetkit_xml::cell_ref::CompactCellRef;
    use sheetkit_xml::worksheet::{Cell, Row};

    /// A stored formula: its cell, group index, range, and text.
    type Stored<'a> = (&'a str, Option<u32>, Option<&'a str>, Option<&'a str>);

    /// A sheet with `cells`, given in sheet order, each with cached value 7.
    fn sheet(cells: &[Stored]) -> WorksheetXml {
        let mut ws = WorksheetXml::default();
        for &(name, si, reference, text) in cells {
            let (col, row) = cell_name_to_coordinates(name).unwrap();
            if ws.sheet_data.rows.last().is_none_or(|last| last.r != row) {
                ws.sheet_data.rows.push(Row {
                    r: row,
                    ..Row::default()
                });
            }
            let formula = CellFormula {
                t: si.map(|_| "shared".to_string()),
                si,
                reference: reference.map(str::to_string),
                value: text.map(str::to_string),
                ..CellFormula::default()
            };
            ws.sheet_data.rows.last_mut().unwrap().cells.push(Cell {
                r: CompactCellRef::new(name).unwrap(),
                col,
                f: Some(Box::new(formula)),
                v: Some("7".to_string()),
                ..Cell::default()
            });
        }
        ws
    }

    /// Every formula of `ws`, in the form that [`sheet`] takes.
    fn stored(ws: &WorksheetXml) -> Vec<Stored<'_>> {
        let cells = ws.sheet_data.rows.iter().flat_map(|row| &row.cells);
        cells
            .map(|cell| {
                assert_eq!(cell.v.as_deref(), Some("7"), "cached value of {}", cell.r);
                let formula = cell.f.as_deref().unwrap();
                assert_eq!(formula.t.is_some(), formula.si.is_some());
                let reference = formula.reference.as_deref();
                let text = formula.value.as_deref();
                (cell.r.as_str(), formula.si, reference, text)
            })
            .collect()
    }

    fn budget() -> FormulaBudget {
        FormulaBudget::secure_mutation()
    }

    #[test]
    fn a_follower_moves_relative_references_only() {
        let ws = sheet(&[
            (
                "C3",
                Some(4),
                Some("C3:E9"),
                Some("B3+$B3+B$3+$B$3+Data!A1+SUM(A3:B3)"),
            ),
            ("D5", Some(4), None, None),
        ]);
        let index = build_index(&ws);
        assert_eq!(
            follower_text(&index, 4, 4, 5).unwrap().as_deref(),
            Some("C5+$B5+C$3+$B$3+Data!B3+SUM(B5:C5)")
        );
        // Text and names that look like references stay.
        let ws = sheet(&[("A1", Some(0), None, Some("LOG10(B1)&\"B1\""))]);
        assert_eq!(
            follower_text(&build_index(&ws), 0, 1, 2)
                .unwrap()
                .as_deref(),
            Some("LOG10(B2)&\"B1\"")
        );
    }

    #[test]
    fn references_stop_at_the_edges_of_the_grid() {
        let ws = sheet(&[("B2", Some(0), None, Some("A1+XFD1048576"))]);
        let index = build_index(&ws);
        assert_eq!(
            follower_text(&index, 0, 1, 1).unwrap().as_deref(),
            Some("A1+XFC1048575")
        );
        assert_eq!(
            follower_text(&index, 0, 3, 3).unwrap().as_deref(),
            Some("B2+XFD1048576")
        );
    }

    #[test]
    fn a_group_without_a_master_has_no_text() {
        let ws = sheet(&[
            ("A1", Some(0), Some("A1:A2"), Some("B1")),
            ("A2", Some(9), None, None),
        ]);
        let index = build_index(&ws);
        assert_eq!(follower_text(&index, 9, 1, 2).unwrap(), None);
    }

    #[test]
    fn a_group_index_belongs_to_one_sheet() {
        let first = build_index(&sheet(&[("A1", Some(0), None, Some("B1"))]));
        let second = build_index(&sheet(&[("A1", Some(0), None, Some("C1*2"))]));
        assert_eq!(
            follower_text(&first, 0, 1, 2).unwrap().as_deref(),
            Some("B2")
        );
        assert_eq!(
            follower_text(&second, 0, 1, 2).unwrap().as_deref(),
            Some("C2*2")
        );
    }

    #[test]
    fn one_group_is_materialized_and_the_rest_stays() {
        // The range of group 0 covers cells that are missing or belong to
        // other groups, B3 has text of its own, and group 2 has no master.
        let before = [
            ("B1", Some(0), Some("B1:B9"), Some("A1*$D$1")),
            ("C1", Some(1), Some("C1:C2"), Some("A1")),
            ("B2", Some(0), None, None),
            ("C2", Some(1), None, None),
            ("B3", Some(0), None, Some("5+A9")),
            ("B4", Some(2), None, None),
            ("B5", None, None, Some("A1")),
            ("B6", Some(0), None, None),
        ];
        let group_0 = [
            ("B1", None, None, Some("A1*$D$1")),
            before[1],
            ("B2", None, None, Some("A2*$D$1")),
            before[3],
            ("B3", None, None, Some("5+A9")),
            before[5],
            before[6],
            ("B6", None, None, Some("A6*$D$1")),
        ];
        let mut all = group_0;
        all[1] = ("C1", None, None, Some("A1"));
        all[3] = ("C2", None, None, Some("A2"));

        let mut ws = sheet(&before);
        // A second call changes nothing.
        for _ in 0..2 {
            materialize_groups(&mut ws, &[0], &mut budget()).unwrap();
            assert_eq!(stored(&ws), group_0);
        }
        materialize_groups(&mut ws, &[2], &mut budget()).unwrap();
        assert_eq!(stored(&ws), group_0);
        for _ in 0..2 {
            materialize_all(&mut ws, &mut budget()).unwrap();
            assert_eq!(stored(&ws), all);
        }
    }

    #[test]
    fn a_materialized_member_can_be_overwritten() {
        for overwritten in ["B1", "B2"] {
            let mut ws = sheet(&[
                ("B1", Some(0), Some("B1:B3"), Some("A1")),
                ("B2", Some(0), None, None),
                ("B3", Some(0), None, None),
            ]);
            materialize_groups(&mut ws, &[0], &mut budget()).unwrap();
            let row = ws.sheet_data.rows.iter_mut();
            for cell in row.flat_map(|row| &mut row.cells) {
                if cell.r.as_str() == overwritten {
                    cell.f = Some(Box::new(CellFormula {
                        value: Some("1+1".to_string()),
                        ..CellFormula::default()
                    }));
                }
            }
            for (name, own) in [("B1", "A1"), ("B2", "A2"), ("B3", "A3")] {
                let text = if name == overwritten { "1+1" } else { own };
                assert!(stored(&ws).contains(&(name, None, None, Some(text))));
            }
        }
    }

    #[test]
    fn a_refused_budget_leaves_the_sheet_unchanged() {
        let before = [
            ("B1", Some(0), Some("B1:B3"), Some("A1+A1")),
            ("B2", Some(0), None, None),
            ("B3", Some(0), None, None),
        ];
        let limited = |limits: FormulaLimits| FormulaBudget::for_mutation(limits).unwrap();
        let default = FormulaLimits::secure_default();
        for (enough, short) in [
            (
                FormulaLimits {
                    operation_input_bytes: 10,
                    ..default
                },
                FormulaLimits {
                    operation_input_bytes: 9,
                    ..default
                },
            ),
            (
                FormulaLimits {
                    operation_output_bytes: 10,
                    ..default
                },
                FormulaLimits {
                    operation_output_bytes: 9,
                    ..default
                },
            ),
            (
                FormulaLimits {
                    operation_range_cells: 3,
                    ..default
                },
                FormulaLimits {
                    operation_range_cells: 2,
                    ..default
                },
            ),
        ] {
            let mut ws = sheet(&before);
            let error = materialize_all(&mut ws, &mut limited(short)).unwrap_err();
            assert!(
                matches!(error, Error::ResourceLimitExceeded(_)),
                "{error:?}"
            );
            assert_eq!(stored(&ws), before);
            materialize_all(&mut ws, &mut limited(enough)).unwrap();
        }
    }
}
