//! The cells of array formulas over several cells, whose values only the formula sets.
//!
//! As in Excel, a write must not change a part of such a range. It may write the first
//! cell, which holds the formula and replaces it, alone or together with other cells.
//!
//! The cells of a dynamic array can be written. The first one then replaces the formula,
//! and any other one is in the way of the result, which the formula shows as #SPILL!. In
//! both cases the other cells lose the values that the formula gave them. Clearing one
//! of them changes nothing.

use std::collections::BTreeMap;
use std::sync::OnceLock;

use quick_xml::events::{BytesStart, Event};
use quick_xml::XmlVersion;

use crate::cell_ref_shift::StructuralShift;
use crate::formula::eval::CellArea;
use crate::formula::filled_cells::{array_range, intersection, metadata_record, FilledCells};
use crate::utils::cell_ref::coordinates_to_cell_name;
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};
use crate::utils::stored_error_code;

use super::cell_ops::{find_cell, CellTargets};
use super::*;

/// The ranges of the array formulas over several cells, by sheet index, each with the
/// number of the cell metadata record of its formula, or 0. The first write to a sheet
/// collects them.
///
/// An entry is dropped when an array formula of its sheet moves or appears. It may still
/// hold the range of a formula that is gone; a search looks at the first cell.
#[derive(Default)]
pub(super) struct ArrayRanges {
    sheets: Vec<Option<FilledCells<u32>>>,
    /// Whether each cell metadata record of the workbook marks a dynamic array.
    dynamic: OnceLock<Vec<bool>>,
}

/// The parts of a workbook among which its cell metadata is.
pub(super) struct MetadataSource<'a> {
    pub(super) relationships: &'a Relationships,
    pub(super) parts: &'a [(String, Vec<u8>)],
}

/// What writes to a sheet do to its dynamic arrays.
#[derive(Default)]
pub(super) struct SpillWrites {
    /// The ranges that lose the values of the formula, and whether the formula stays.
    ended: Vec<(CellArea, bool)>,
    /// The ranges in which cells are cleared only.
    kept: FilledCells<()>,
}

impl SpillWrites {
    pub(super) fn is_empty(&self) -> bool {
        self.ended.is_empty()
    }

    /// Whether clearing the cell `(col, row)` changes nothing.
    pub(super) fn ignores_clearing(&self, col: u32, row: u32) -> bool {
        self.kept.find(col, row).is_some()
    }

    /// Takes the values of the ended arrays out of `ws`, before the writes. No cell
    /// moves.
    pub(super) fn end_arrays(&self, ws: &mut WorksheetXml) -> Result<()> {
        for &(range, is_blocked) in &self.ended {
            let first = coordinates_to_cell_name(range.min_col, range.min_row)?;
            for_each_cell(ws, range, |cell, is_first| {
                if !is_first {
                    cell.f = None;
                    cell.v = None;
                    cell.is = None;
                    cell.t = CellTypeTag::None;
                } else if is_blocked {
                    cell.v = Some(stored_error_code("#SPILL!").to_string());
                    cell.t = CellTypeTag::Error;
                    if let Some(formula) = &mut cell.f {
                        formula.reference = Some(first.clone());
                        mark_blocked(formula);
                    }
                } else {
                    return;
                }
                cell.update_meta(|meta| meta.vm = 0);
            });
        }
        Ok(())
    }

    /// Removes the cells of the ended arrays that are blank and have no style after the
    /// writes.
    pub(super) fn remove_blank_cells(&self, ws: &mut WorksheetXml) {
        remove_blank_cells(ws, self.ended.iter().map(|&(range, _)| range));
    }
}

/// Marks `formula`, a dynamic array that cannot spill, as Excel does, so that Excel
/// calculates it whenever it opens the file.
pub(super) fn mark_blocked(formula: &mut CellFormula) {
    formula.aca = Some(true);
    formula.ca = Some(true);
}

/// Calls `change` for every stored cell of `range` and tells whether it is the first cell
/// of the range.
fn for_each_cell(ws: &mut WorksheetXml, range: CellArea, mut change: impl FnMut(&mut Cell, bool)) {
    let rows = &mut ws.sheet_data.rows;
    let start = rows.partition_point(|row| row.r < range.min_row);
    for row in rows[start..].iter_mut() {
        if row.r > range.max_row {
            break;
        }
        let start = row.cells.partition_point(|cell| cell.col < range.min_col);
        for cell in row.cells[start..].iter_mut() {
            if cell.col > range.max_col {
                break;
            }
            let is_first = (cell.col, row.r) == (range.min_col, range.min_row);
            change(cell, is_first);
        }
    }
}

/// Removes the cells of `ranges`, no two of which share one, that hold nothing and have
/// no style. Goes through the rows once, however many ranges there are.
pub(super) fn remove_blank_cells(ws: &mut WorksheetXml, ranges: impl Iterator<Item = CellArea>) {
    let ranges: Vec<_> = ranges.map(|range| (range, ())).collect();
    let first = ranges.iter().map(|(range, ())| range.min_row).min();
    let last = ranges.iter().map(|(range, ())| range.max_row).max();
    let (Some(first), Some(last)) = (first, last) else {
        return;
    };
    let ranges = FilledCells::new(ranges);
    let is_blank = |cell: &Cell| {
        let has_content = cell.f.is_some() || cell.v.is_some() || cell.is.is_some();
        !has_content && cell.s.is_none() && cell.rare.is_none()
    };
    let rows = &mut ws.sheet_data.rows;
    let start = rows.partition_point(|row| row.r < first);
    for row in rows[start..].iter_mut().take_while(|row| row.r <= last) {
        let number = row.r;
        row.cells
            .retain(|cell| !is_blank(cell) || ranges.find(cell.col, number).is_none());
    }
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
    fn of_sheet(&mut self, idx: usize, ws: &WorksheetXml) -> &FilledCells<u32> {
        if self.sheets.len() <= idx {
            self.sheets.resize_with(idx + 1, || None);
        }
        self.sheets[idx].get_or_insert_with(|| collect_ranges(ws))
    }

    /// Whether the cell metadata record with the number `record` marks a dynamic array.
    /// Other records describe other properties, and a file can lack the part.
    pub(super) fn is_dynamic(&self, record: u32, source: &MetadataSource) -> bool {
        let Some(index) = record.checked_sub(1) else {
            return false;
        };
        let records = self.dynamic.get_or_init(|| {
            let is_metadata =
                |relation: &&Relationship| relation.rel_type.ends_with("/sheetMetadata");
            let mut relations = source.relationships.relationships.iter();
            let target = relations
                .find(is_metadata)
                .map(|relation| resolve_relationship_target("xl/workbook.xml", &relation.target));
            let part = source
                .parts
                .iter()
                .find(|part| Some(&part.0) == target.as_ref());
            part.map_or_else(Vec::new, |(_, xml)| dynamic_records(xml))
        });
        records.get(index as usize) == Some(&true)
    }

    /// Refuses a write to the cell `(col, row)` of `ws`, the complete sheet at `idx`,
    /// when an array formula in another cell fills it. Tells what the write does when that
    /// formula is a dynamic array.
    pub(super) fn check_write(
        &mut self,
        idx: usize,
        ws: &WorksheetXml,
        (col, row): (u32, u32),
        is_cleared: bool,
        source: &MetadataSource,
    ) -> Result<Option<Box<SpillWrites>>> {
        let Some((range, record)) = range_around(self.of_sheet(idx, ws), ws, col, row) else {
            return Ok(None);
        };
        let mut writes = Box::<SpillWrites>::default();
        let is_first = (range.min_col, range.min_row) == (col, row);
        if self.is_dynamic(record, source) {
            if is_cleared && !is_first {
                writes.kept = FilledCells::new(vec![(range, ())]);
            } else {
                writes.ended.push((range, !is_first));
            }
        } else if !is_first {
            return Err(member_error(range, col, row));
        }
        Ok(Some(writes))
    }

    /// Refuses writes to `targets` in `ws`, the complete sheet at `idx`, when one of
    /// them is a cell that an array formula fills and none is the first cell of its
    /// range. The error names the first such cell by row and column. Tells what the
    /// writes do to dynamic arrays, whose cells can be written.
    ///
    /// The cells of `targets` are sorted.
    pub(super) fn check_writes(
        &mut self,
        idx: usize,
        ws: &WorksheetXml,
        targets: &CellTargets,
        source: &MetadataSource,
    ) -> Result<SpillWrites> {
        let mut writes = SpillWrites::default();
        if self.of_sheet(idx, ws).is_empty() {
            return Ok(writes);
        }
        let ranges = self.sheets[idx].take().unwrap_or_default();
        let is_target = |cell: &(u32, u32)| {
            targets.filled.binary_search(cell).is_ok()
                || targets.cleared.binary_search(cell).is_ok()
        };
        // The dynamic arrays by first cell, with what the last field of `ended` tells, or
        // `None` as long as cells are cleared only.
        let mut spills: BTreeMap<(u32, u32), (CellArea, Option<bool>)> = BTreeMap::new();
        let mut refused = |&(row, col): &(u32, u32), is_filled: bool| {
            let (range, record) = range_around(&ranges, ws, col, row)?;
            let first = (range.min_row, range.min_col);
            let is_formula_written = is_target(&first);
            if self.is_dynamic(record, source) {
                let spill = spills.entry(first).or_insert((range, None));
                if is_filled || is_formula_written {
                    spill.1 = Some(!is_formula_written);
                }
                return None;
            }
            (!is_formula_written).then_some((row, col, range))
        };
        let filled = targets.filled.iter().find_map(|cell| refused(cell, true));
        let cleared = targets.cleared.iter().find_map(|cell| refused(cell, false));
        self.sheets[idx] = Some(ranges);
        if let Some((row, col, range)) = filled
            .into_iter()
            .chain(cleared)
            .min_by_key(|found| (found.0, found.1))
        {
            return Err(member_error(range, col, row));
        }
        let mut kept = Vec::new();
        for (range, ended) in spills.into_values() {
            match ended {
                Some(is_blocked) => writes.ended.push((range, is_blocked)),
                None => kept.push((range, ())),
            }
        }
        writes.kept = FilledCells::new(kept);
        Ok(writes)
    }
}

impl Workbook {
    /// Whether the cell metadata record with the number `record` marks a dynamic array, a
    /// formula whose range Excel fits to the result.
    pub(in crate::workbook) fn is_dynamic_array(&self, record: u32) -> bool {
        let source = MetadataSource {
            relationships: &self.workbook_rels,
            parts: &self.unknown_parts,
        };
        self.array_ranges.is_dynamic(record, &source)
    }

    /// Takes the values of a dynamic array out of all of its cells when `edit` removes the
    /// first one, which holds the formula, as Excel does. The sheet at `sheet_idx` is
    /// complete.
    pub(in crate::workbook) fn end_removed_spills(
        &mut self,
        sheet_idx: usize,
        edit: StructuralShift,
    ) -> Result<()> {
        let mut removed = CellArea {
            min_col: 1,
            min_row: 1,
            max_col: MAX_COLUMNS,
            max_row: MAX_ROWS,
        };
        match edit {
            StructuralShift::RemoveRows { start, count } => {
                (removed.min_row, removed.max_row) =
                    (start, start.saturating_add(count.saturating_sub(1)));
            }
            StructuralShift::RemoveCols { start, count } => {
                (removed.min_col, removed.max_col) =
                    (start, start.saturating_add(count.saturating_sub(1)));
            }
            _ => return Ok(()),
        }
        let Some(ws) = self.worksheets[sheet_idx].1.get() else {
            return Ok(());
        };
        let mut found = Vec::new();
        self.array_ranges
            .of_sheet(sheet_idx, ws)
            .visit(removed, |&(range, record)| {
                let is_whole = intersection(range, removed) == Some(range);
                if !is_whole && removed.contains(range.min_col, range.min_row) {
                    found.push((range, record));
                }
            });
        found.retain(|&(_, record)| self.is_dynamic_array(record));
        if found.is_empty() {
            return Ok(());
        }
        let spills = SpillWrites {
            ended: found.into_iter().map(|(range, _)| (range, false)).collect(),
            kept: FilledCells::default(),
        };
        let ws = self.worksheet_mut_by_index(sheet_idx)?;
        spills.end_arrays(ws)?;
        spills.remove_blank_cells(ws);
        Ok(())
    }
}

/// Whether each record of `<cellMetadata>` in `xml`, the metadata part of a workbook, marks
/// a dynamic array: one of the type XLDAPR whose entry in the future metadata has the
/// dynamic property. Empty when the part cannot be read.
fn dynamic_records(xml: &[u8]) -> Vec<bool> {
    fn attribute(element: &BytesStart, name: &str) -> Option<String> {
        let attribute = element.try_get_attribute(name).ok()??;
        let value = attribute.normalized_value(XmlVersion::Implicit1_0).ok()?;
        Some(value.into_owned())
    }
    fn number(element: &BytesStart, name: &str) -> Option<usize> {
        attribute(element, name)?.parse().ok()
    }
    const DYNAMIC_ARRAY: &str = "XLDAPR";

    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut dynamic_type = None;
    let mut types = 0;
    // One for each `<bk>` of the future metadata of dynamic arrays.
    let mut properties = Vec::new();
    // For each record of a dynamic array the number of its entry among these, from 1 on,
    // or 0. No larger than the `<bk/>` that it stands for.
    let mut records: Vec<u32> = Vec::new();
    let (mut in_properties, mut in_records) = (false, false);
    loop {
        match reader.read_event() {
            Ok(Event::Start(element) | Event::Empty(element)) => {
                match element.local_name().as_ref() {
                    "metadataType" => {
                        types += 1;
                        if attribute(&element, "name").as_deref() == Some(DYNAMIC_ARRAY) {
                            dynamic_type = Some(types);
                        }
                    }
                    "futureMetadata" => {
                        in_properties =
                            attribute(&element, "name").as_deref() == Some(DYNAMIC_ARRAY);
                    }
                    "cellMetadata" => in_records = true,
                    "valueMetadata" => in_records = false,
                    "bk" if in_records => records.push(0),
                    "bk" if in_properties => properties.push(false),
                    "dynamicArrayProperties" if in_properties => {
                        let is_dynamic = matches!(
                            attribute(&element, "fDynamic").as_deref(),
                            Some("1" | "true")
                        );
                        if let Some(property) = properties.last_mut() {
                            *property |= is_dynamic;
                        }
                    }
                    "rc" if in_records && dynamic_type.is_some() => {
                        let is_dynamic = number(&element, "t") == dynamic_type;
                        if let Some(last) = records.last_mut().filter(|_| is_dynamic) {
                            let entry = number(&element, "v");
                            let entry = entry.and_then(|entry| u32::try_from(entry).ok());
                            *last = entry.and_then(|entry| entry.checked_add(1)).unwrap_or(0);
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                "futureMetadata" => in_properties = false,
                "cellMetadata" => in_records = false,
                _ => {}
            },
            Ok(Event::Eof) => break,
            Ok(_) => {}
            Err(_) => return Vec::new(),
        }
    }
    let is_dynamic = |record: u32| {
        let index = record.checked_sub(1);
        index.and_then(|index| properties.get(index as usize)) == Some(&true)
    };
    records.into_iter().map(is_dynamic).collect()
}

/// The ranges of the array formulas over several cells in `ws`, with their cell metadata
/// records. Those that share a cell are left out; Excel opens no file with them.
fn collect_ranges(ws: &WorksheetXml) -> FilledCells<u32> {
    let cells = ws
        .sheet_data
        .rows
        .iter()
        .flat_map(|row| row.cells.iter().map(|cell| (cell, row.r)));
    let ranges =
        cells.filter_map(|(cell, row)| Some((array_range(cell, row)?, metadata_record(cell))));
    FilledCells::new(ranges.collect())
}

/// The range out of `ranges` that holds the cell `(col, row)`, with its metadata record, if
/// its first cell in `ws` still has the array formula.
fn range_around(
    ranges: &FilledCells<u32>,
    ws: &WorksheetXml,
    col: u32,
    row: u32,
) -> Option<(CellArea, u32)> {
    let &(range, record) = ranges.find(col, row)?;
    let first = find_cell(ws, range.min_col, range.min_row)?;
    let is_there =
        array_range(first, range.min_row) == Some(range) && metadata_record(first) == record;
    is_there.then_some((range, record))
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
