//! The cells that array formulas fill when they fill more than one.

use std::collections::BTreeMap;

use sheetkit_xml::worksheet::{Cell, CellFormula};

use crate::formula::eval::CellArea;
use crate::utils::cell_ref::cell_name_to_coordinates;

/// The entries of one level of [`FilledCells`] that one entry of the next level
/// bounds.
const FANOUT: usize = 8;

/// The most cells of one array formula that SheetKit calculates.
pub(crate) const MAX_FILLED_CELLS: u64 = 1 << 21;

/// Whether the range of `formula` is that of an array formula over more than one
/// cell. The range need not be a valid one.
pub(crate) fn fills_several_cells(formula: &CellFormula) -> bool {
    formula.t.as_deref() == Some("array")
        && formula
            .reference
            .as_deref()
            .and_then(|reference| reference.split_once(':'))
            .is_some_and(|(first, last)| first != last)
}

/// The cells that `reference`, one cell or a range without a sheet, names. `None` for
/// one that is outside the grid.
pub(crate) fn named_area(reference: &str) -> Option<CellArea> {
    let (first, last) = reference.split_once(':').unwrap_or((reference, reference));
    let (first_col, first_row) = cell_name_to_coordinates(first).ok()?;
    let (last_col, last_row) = cell_name_to_coordinates(last).ok()?;
    Some(CellArea {
        min_col: first_col.min(last_col),
        min_row: first_row.min(last_row),
        max_col: first_col.max(last_col),
        max_row: first_row.max(last_row),
    })
}

/// The cells of the array formula in `cell`, a cell of `row`, if they are more than one.
/// `None` for a range that is outside the grid or does not begin at `cell`.
pub(crate) fn array_range(cell: &Cell, row: u32) -> Option<CellArea> {
    let formula = cell
        .f
        .as_deref()
        .filter(|formula| fills_several_cells(formula))?;
    let area = named_area(formula.reference.as_deref()?)?;
    ((area.min_col, area.min_row) == (cell.col, row) && area.len() > 1).then_some(area)
}

/// The cells that an array formula SheetKit calculates fills as the file stores it, and
/// the number of its cell metadata record, or 0. A formula with a record can be a
/// dynamic array, whose cells may be one.
///
/// `None` for a formula whose result SheetKit leaves as it is stored: one with a range over
/// more than [`MAX_FILLED_CELLS`], outside the grid, or with dollar signs, and one that
/// does not begin at `cell`. Excel opens no file with the last, but a range from its last
/// cell to its first one is the same as the other way round.
pub(crate) fn filled_area(cell: &Cell, row: u32) -> Option<(CellArea, u32)> {
    let formula = cell.f.as_deref()?;
    let reference = formula.reference.as_deref()?;
    let record = metadata_record(cell);
    if formula.t.as_deref() != Some("array") || (record == 0 && !fills_several_cells(formula)) {
        return None;
    }
    let area = named_area(reference).filter(|_| !reference.contains('$'))?;
    let is_calculated =
        (area.min_col, area.min_row) == (cell.col, row) && area.len() <= MAX_FILLED_CELLS;
    is_calculated.then_some((area, record))
}

/// The number of the cell metadata record of `cell`, or 0 when it has none.
pub(crate) fn metadata_record(cell: &Cell) -> u32 {
    cell.rare.as_ref().map_or(0, |meta| meta.cm)
}

/// Areas of one sheet that share no cell, each with a value, found by the cells
/// in them.
///
/// The areas are sorted by row and column. Every level of `bounds` holds the
/// smallest areas around each [`FANOUT`] entries of the level below it, so that a
/// search skips all areas that are elsewhere.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct FilledCells<T> {
    areas: Vec<(CellArea, T)>,
    bounds: Vec<Vec<CellArea>>,
}

impl<T> Default for FilledCells<T> {
    fn default() -> Self {
        Self {
            areas: Vec::new(),
            bounds: Vec::new(),
        }
    }
}

impl<T> FilledCells<T> {
    /// Indexes `areas`. Those that share a cell with another one are left out; Excel
    /// does not open a file that has them. Then an area between them can be left
    /// out as well.
    pub(crate) fn new(mut areas: Vec<(CellArea, T)>) -> Self {
        areas.sort_by_key(|(area, _)| (area.min_row, area.min_col));
        // What reaches the current row, by first column: an area with its index, or
        // the bounds of areas that are left out. None of them share a column, and
        // those that ended before go when they are met.
        let mut open: BTreeMap<u32, (CellArea, Option<usize>)> = BTreeMap::new();
        let mut is_left_out = vec![false; areas.len()];
        for (index, &(area, _)) in areas.iter().enumerate() {
            let mut reach = area;
            while let Some((&min_col, &(met, other))) = open.range(..=reach.max_col).next_back() {
                if met.max_col < reach.min_col {
                    break;
                }
                open.remove(&min_col);
                if met.max_row >= area.min_row {
                    is_left_out[index] = true;
                    if let Some(other) = other {
                        is_left_out[other] = true;
                    }
                    reach = around(reach, met);
                }
            }
            let is_alone = !is_left_out[index];
            open.insert(reach.min_col, (reach, is_alone.then_some(index)));
        }
        let mut is_left_out = is_left_out.into_iter();
        areas.retain(|_| is_left_out.next() == Some(false));
        let mut bounds: Vec<Vec<CellArea>> = Vec::new();
        let mut level: Vec<CellArea> = areas.iter().map(|&(area, _)| area).collect();
        while level.len() > FANOUT {
            level = level.chunks(FANOUT).filter_map(bound).collect();
            bounds.push(level.clone());
        }
        Self { areas, bounds }
    }

    pub(crate) fn is_empty(&self) -> bool {
        self.areas.is_empty()
    }

    /// The area that holds the cell `(col, row)`, and its value.
    pub(crate) fn find(&self, col: u32, row: u32) -> Option<&(CellArea, T)> {
        if self.is_empty() {
            return None;
        }
        let cell = CellArea {
            min_col: col,
            min_row: row,
            max_col: col,
            max_row: row,
        };
        let mut found = None;
        self.visit(cell, |entry| found = Some(entry));
        found
    }

    /// Calls `visit` with every area that shares a cell with `area`, in order, and
    /// returns how many areas and bounds it compared.
    pub(crate) fn visit<'a>(
        &'a self,
        area: CellArea,
        mut visit: impl FnMut(&'a (CellArea, T)),
    ) -> u64 {
        let top = self.bounds.len();
        let size = |level: usize| match level.checked_sub(1) {
            Some(level) => self.bounds[level].len(),
            None => self.areas.len(),
        };
        let mut compared = 0;
        // An entry is at `position` of a level; level 0 holds the areas.
        let (mut level, mut position) = (top, 0);
        while position < size(level) {
            compared += 1;
            let is_met = match level.checked_sub(1) {
                Some(level) => intersection(self.bounds[level][position], area).is_some(),
                None => {
                    let entry = &self.areas[position];
                    let is_met = intersection(entry.0, area).is_some();
                    if is_met {
                        visit(entry);
                    }
                    is_met
                }
            };
            if is_met && level > 0 {
                level -= 1;
                position *= FANOUT;
                continue;
            }
            position += 1;
            // After the last entry of a group the search goes on above it.
            while level < top && (position % FANOUT == 0 || position == size(level)) {
                level += 1;
                position = (position - 1) / FANOUT + 1;
            }
        }
        compared
    }
}

/// The smallest area around `areas`.
fn bound(areas: &[CellArea]) -> Option<CellArea> {
    areas.iter().copied().reduce(around)
}

/// The smallest area around `a` and `b`.
fn around(a: CellArea, b: CellArea) -> CellArea {
    CellArea {
        min_col: a.min_col.min(b.min_col),
        min_row: a.min_row.min(b.min_row),
        max_col: a.max_col.max(b.max_col),
        max_row: a.max_row.max(b.max_row),
    }
}

/// The cells that are in `a` and in `b`.
pub(crate) fn intersection(a: CellArea, b: CellArea) -> Option<CellArea> {
    let shared = CellArea {
        min_col: a.min_col.max(b.min_col),
        min_row: a.min_row.max(b.min_row),
        max_col: a.max_col.min(b.max_col),
        max_row: a.max_row.min(b.max_row),
    };
    (shared.min_col <= shared.max_col && shared.min_row <= shared.max_row).then_some(shared)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn area(min_col: u32, min_row: u32, max_col: u32, max_row: u32) -> CellArea {
        CellArea {
            min_col,
            min_row,
            max_col,
            max_row,
        }
    }

    /// The next number of a fixed pseudo-random sequence, below `limit`.
    fn next(state: &mut u64, limit: u32) -> u32 {
        *state = state
            .wrapping_mul(6_364_136_223_846_793_005)
            .wrapping_add(1_442_695_040_888_963_407);
        ((*state >> 33) % u64::from(limit)) as u32
    }

    #[test]
    fn areas_are_found_as_by_comparing_all_of_them() {
        let mut state = 7;
        for (count, extent) in [(0, 10), (1, 10), (9, 12), (70, 40), (3_000, 300)] {
            let mut entries = Vec::new();
            for number in 0..count {
                let (col, row) = (next(&mut state, extent) + 1, next(&mut state, extent) + 1);
                let (width, height) = (next(&mut state, 6), next(&mut state, 6));
                entries.push((area(col, row, col + width, row + height), number));
            }
            entries.sort_by_key(|(area, _)| (area.min_row, area.min_col));
            let all = FilledCells::new(entries.clone());
            for entry in &all.areas {
                let met = |other: &&(CellArea, u32)| intersection(other.0, entry.0).is_some();
                assert_eq!(entries.iter().filter(met).count(), 1, "{entry:?}");
            }

            // Areas that share no cell are all there.
            let mut expected: Vec<(CellArea, u32)> = Vec::new();
            for entry in entries {
                let is_free = |other: &(CellArea, u32)| intersection(other.0, entry.0).is_none();
                if expected.iter().all(is_free) {
                    expected.push(entry);
                }
            }
            let cells = FilledCells::new(expected.clone());
            assert_eq!(cells.areas, expected);
            assert_eq!(cells.is_empty(), count == 0);
            for _ in 0..300 {
                let (col, row) = (next(&mut state, extent) + 1, next(&mut state, extent) + 1);
                let (width, height) = (next(&mut state, extent), next(&mut state, 20));
                let wanted = area(col, row, col + width, row + height);
                let meets = |entry: &&(CellArea, u32)| intersection(entry.0, wanted).is_some();
                let mut found = Vec::new();
                cells.visit(wanted, |entry| found.push(entry));
                assert_eq!(found, expected.iter().filter(meets).collect::<Vec<_>>());
                let holds = |entry: &&(CellArea, u32)| entry.0.contains(col, row);
                assert_eq!(cells.find(col, row), expected.iter().find(holds));
            }
        }
    }

    #[test]
    fn a_search_skips_areas_that_are_elsewhere() {
        let column = (0..100_000).map(|n| (area(1, 3 * n + 1, 2, 3 * n + 3), n));
        let cells = FilledCells::new(column.collect());
        assert_eq!(cells.find(2, 150_000).map(|entry| entry.1), Some(49_999));
        assert!(cells.visit(area(2, 150_000, 2, 150_000), |_| {}) <= 60);
        assert!(cells.visit(area(3, 1, 9, 400_000), |_| {}) <= 8);
    }

    #[test]
    fn areas_that_share_a_cell_are_left_out() {
        let kept = |areas: &[CellArea]| {
            let cells = FilledCells::new(areas.iter().map(|&area| (area, ())).collect());
            cells
                .areas
                .iter()
                .map(|&(area, ())| area)
                .collect::<Vec<_>>()
        };
        // Neither has the first cell of the other.
        assert_eq!(kept(&[area(2, 1, 2, 3), area(1, 2, 3, 2)]), []);
        // One of them meets two others; the last begins below them.
        let three = [area(1, 1, 1, 3), area(3, 1, 3, 3), area(1, 3, 3, 4)];
        let below = area(1, 5, 9, 5);
        assert_eq!(kept(&[three[0], three[1], three[2], below]), [below]);
        // They touch, and share no cell.
        let four = [
            area(1, 1, 1, 3),
            area(2, 1, 9, 1),
            area(2, 2, 9, 3),
            area(1, 4, 9, 4),
        ];
        assert_eq!(kept(&four), four);
        let grid = area(1, 1, 16_384, 1_048_576);
        assert_eq!(kept(&vec![grid; 200_000]), []);
    }
}
