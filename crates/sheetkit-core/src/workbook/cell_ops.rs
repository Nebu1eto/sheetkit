use super::array_members::{MetadataSource, SpillWrites};
use super::*;
use crate::date_serial::{DateSerials, DateSystem};
use crate::formula::filled_cells::{named_area, FilledCells};
use crate::formula::parser::check_literal_exponents;
use crate::formula::shared::{
    check_materialization, follower_group, follower_text, materialize_groups,
};
use crate::formula::stored_names::{has_nameless_reference, stored_formula, with_table_name};
use crate::formula::FormulaBudget;
use crate::utils::stored_error_code;
use crate::utils::text_limits::{check_cell_text, check_cell_text_parts};

impl Workbook {
    /// Get the value of a cell.
    ///
    /// Returns [`CellValue::Empty`] for cells that have no value or do not
    /// exist in the sheet data.
    pub fn get_cell_value(&self, sheet: &str, cell: &str) -> Result<CellValue> {
        // The workbook's own limits are valid for its trust level.
        self.get_cell_value_validated(sheet, cell, self.default_traversal_limits())
    }

    /// Gets one cell value with an explicit retained-value limit, validated
    /// for the workbook's trust level.
    pub fn get_cell_value_with_limits(
        &self,
        sheet: &str,
        cell: &str,
        limits: crate::traversal::TraversalLimits,
    ) -> Result<CellValue> {
        let limits = limits.validate_for(self.trust())?;
        self.get_cell_value_validated(sheet, cell, limits)
    }

    fn get_cell_value_validated(
        &self,
        sheet: &str,
        cell: &str,
        limits: crate::traversal::TraversalLimits,
    ) -> Result<CellValue> {
        let sheet_idx = self.sheet_index(sheet)?;
        let ws = self.worksheet_ref_by_index(sheet_idx)?;
        let (col, row) = cell_name_to_coordinates(cell)?;
        let Some(xml_cell) = find_cell(ws, col, row) else {
            return Ok(CellValue::Empty);
        };

        let retained_bytes = u64::try_from(std::mem::size_of::<CellValue>())
            .unwrap_or(u64::MAX)
            .saturating_add(crate::row::cell_cloned_payload_bytes(
                xml_cell,
                &self.sst_runtime,
            ));
        crate::traversal::check_limit(
            crate::resource::ResourceDimension::RetainedBytes,
            limits.max_output_bytes(),
            retained_bytes,
        )?;
        let mut value = self.xml_cell_to_value(xml_cell)?;
        if let Some(group) = xml_cell.f.as_deref().and_then(follower_group) {
            let index = self.shared_formula_index(sheet_idx)?;
            let text = follower_text(&index, group, col, row)?;
            if let (CellValue::Formula { expr, .. }, Some(text)) = (&mut value, text) {
                crate::traversal::check_limit(
                    crate::resource::ResourceDimension::RetainedBytes,
                    limits.max_output_bytes(),
                    retained_bytes.saturating_add(text.len() as u64),
                )?;
                *expr = text;
            }
        }
        Ok(value)
    }

    /// Set the value of a cell.
    ///
    /// The value can be any type that implements `Into<CellValue>`, including
    /// `&str`, `String`, `f64`, `i32`, `i64`, and `bool`.
    ///
    /// Setting a cell to [`CellValue::Empty`] removes the cell from the row.
    /// A [`CellValue::Date`] is stored as a serial of the workbook's
    /// [date system](Self::date_system). A cell that has a date number format
    /// keeps its style; any other cell gets its style with the short date
    /// format (number format 14).
    ///
    /// Replacing or clearing the cell that defines a shared formula turns the
    /// other cells of the group into ordinary formulas.
    ///
    /// The cells that an array formula in another cell fills cannot be changed one by
    /// one: a value, a formula, and [`CellValue::Empty`] return
    /// [`Error::InvalidArgument`]. A write to the first cell, which holds the formula,
    /// replaces it, and the other cells keep their values.
    ///
    /// The cells of a dynamic array can be written, as in Excel. A write to the first
    /// one replaces the formula and clears the others. A write to another one stands in
    /// the way of the result: the formula shows `#SPILL!`, which a file stores as
    /// `#VALUE!`, and the rest is cleared, until [`calculate_all`](Self::calculate_all) finds
    /// the cells empty again. Clearing such a cell while the formula fills it changes
    /// nothing.
    pub fn set_cell_value(
        &mut self,
        sheet: &str,
        cell: &str,
        value: impl Into<CellValue>,
    ) -> Result<()> {
        let mut value = value.into();
        let sheet_idx = self.sheet_index(sheet)?;
        let (col, row_num) = cell_name_to_coordinates(cell)?;
        let limits = self.limits();
        validate_mutation_values(
            std::iter::once(&mut value),
            limits.formula,
            limits.trust,
            true,
        )?;
        self.set_cell_value_at(sheet_idx, col, row_num, value)
    }

    /// Write `value` at `(col, row_num)` of the sheet at `sheet_idx`. The
    /// caller has resolved the sheet, parsed the reference and checked the
    /// value's numbers and formula budget. Stored strings, streamed sheets,
    /// hydration, the formulas that depend on the replaced cell and the date style
    /// are checked here, in that order, before the sheet or the styles change.
    fn set_cell_value_at(
        &mut self,
        sheet_idx: usize,
        col: u32,
        row_num: u32,
        mut value: CellValue,
    ) -> Result<()> {
        validate_stored_string(&value)?;
        validate_run_colors(&value, col, row_num)?;
        self.reject_streamed_mutation(sheet_idx)?;
        if matches!(&value, CellValue::Formula { expr, .. } if has_nameless_reference(expr)) {
            TableNames::new(self, sheet_idx).complete(col, row_num, &mut value)?;
        }
        self.ensure_hydrated(sheet_idx)?;

        let date_system = self.date_system();
        let ws = self.worksheets[sheet_idx].1.get_mut().unwrap();
        let metadata = MetadataSource {
            relationships: &self.workbook_rels,
            parts: &self.unknown_parts,
        };
        let is_cleared = matches!(value, CellValue::Empty);
        let spills =
            self.array_ranges
                .check_write(sheet_idx, ws, (col, row_num), is_cleared, &metadata)?;
        let ignores_clearing =
            |spills: &SpillWrites| is_cleared && spills.ignores_clearing(col, row_num);
        if spills.as_deref().is_some_and(ignores_clearing) {
            return Ok(());
        }
        // Nothing below moves a row or a cell before the write.
        let position = CellPosition::find(ws, col, row_num);
        let current = position.cell(ws);
        let master_group = current.and_then(shared_master_group);
        let date_style = if matches!(value, CellValue::Date(_)) {
            let style = current.and_then(|cell| cell.s);
            // The style is registered below, so nothing after it may fail.
            if let Some(group) = master_group {
                let mut budget = FormulaBudget::for_mutation_prevalidated(self.limits.formula);
                check_materialization(ws, Some(&[group]), &mut budget)?;
            }
            Some(crate::style::date_style_for(&mut self.stylesheet, style)?)
        } else {
            None
        };
        if let Some(group) = master_group {
            let mut budget = FormulaBudget::for_mutation_prevalidated(self.limits.formula);
            materialize_groups(ws, &[group], &mut budget)?;
            self.mark_sheet_dirty(sheet_idx);
        } else {
            self.mark_sheet_dirty_keeping_groups(sheet_idx);
            if let CellValue::Formula { expr, .. } = &value {
                self.note_written_formula(sheet_idx, expr.contains('!'));
            }
        }

        if let Some(spills) = spills.as_deref().filter(|spills| !spills.is_empty()) {
            self.end_spills(sheet_idx, spills)?;
        }
        let ws = self.worksheets[sheet_idx].1.get_mut().unwrap();
        if is_cleared {
            let rows = &mut ws.sheet_data.rows;
            match (position.row, position.cell) {
                (Err(idx), _) => rows.insert(idx, new_row(row_num)),
                (Ok(row), Ok(idx)) => drop(rows[row].cells.remove(idx)),
                (Ok(_), Err(_)) => {}
            }
            if let Some(spills) = spills {
                spills.remove_blank_cells(ws);
            }
            return Ok(());
        }
        let xml_cell = position.cell_or_insert(ws, col, row_num)?;
        value_to_xml_cell(&mut self.sst_runtime, xml_cell, value, date_system);
        if let Some(style_id) = date_style {
            xml_cell.s = Some(style_id);
        }
        if let Some(spills) = spills {
            spills.remove_blank_cells(ws);
        }
        Ok(())
    }

    /// The table that has the cell `(col, row)` if `formula` needs its name.
    fn table_around(
        &mut self,
        sheet_idx: usize,
        (col, row): (u32, u32),
        formula: &str,
    ) -> Result<Option<String>> {
        if !has_nameless_reference(formula) {
            return Ok(None);
        }
        TableNames::new(self, sheet_idx).around(col, row, formula)
    }

    /// Takes the values of the dynamic arrays that `spills` ends out of the sheet at
    /// `sheet_idx`. No cell moves. The ranges of the sheet stay listed, because a search
    /// in them looks at the formula, which has another range or is gone.
    #[cold]
    fn end_spills(&mut self, sheet_idx: usize, spills: &SpillWrites) -> Result<()> {
        let ws = self.worksheet_mut_by_index(sheet_idx)?;
        spills.end_arrays(ws)
    }

    /// The date system of the workbook, from `date1904` in its properties.
    ///
    /// It describes the serials stored in cells. Dates that the API returns
    /// and accepts are 1900 serials in both systems; see
    /// [`DateSystem`].
    pub fn date_system(&self) -> DateSystem {
        match &self.workbook_xml.workbook_pr {
            Some(properties) if properties.date1904 == Some(true) => DateSystem::V1904,
            _ => DateSystem::V1900,
        }
    }

    /// Convert an XML Cell to a CellValue through the shared read
    /// classification ([`crate::row::try_parse_cell_type_value`]), so every
    /// read API returns the same value. Numbers, including cached formula
    /// numbers, become dates when [`DateInterpretation::NumFmt`] is active and
    /// the cell's style is a date format. Dates are 1900 serials.
    ///
    /// [`DateInterpretation::NumFmt`]: super::open_options::DateInterpretation::NumFmt
    pub(crate) fn xml_cell_to_value(&self, xml_cell: &Cell) -> Result<CellValue> {
        self.cell_value_with_serials(xml_cell, DateSerials::Api(self.date_system()))
    }

    /// Like [`Self::xml_cell_to_value`], with dates as the serials that the
    /// workbook stores, which formulas and number formats work on.
    pub(crate) fn stored_cell_value(&self, xml_cell: &Cell) -> Result<CellValue> {
        self.cell_value_with_serials(xml_cell, DateSerials::Stored(self.date_system()))
    }

    fn cell_value_with_serials(&self, xml_cell: &Cell, serials: DateSerials) -> Result<CellValue> {
        let promote_number_to_date = matches!(xml_cell.t, CellTypeTag::None | CellTypeTag::Number)
            && matches!(
                self.date_interpretation,
                super::open_options::DateInterpretation::NumFmt
            )
            && self.is_date_styled_cell(xml_cell);
        crate::row::parse_with_serials(
            xml_cell.t,
            xml_cell.v.as_deref(),
            xml_cell.f.as_deref(),
            xml_cell.is.as_deref(),
            &self.sst_runtime,
            promote_number_to_date,
            serials,
        )
    }

    /// Check whether a cell's style indicates a date/time number format.
    pub(crate) fn is_date_styled_cell(&self, xml_cell: &Cell) -> bool {
        xml_cell
            .s
            .is_some_and(|id| crate::style::style_is_date(&self.stylesheet, id))
    }

    /// Get the formatted display text for a cell, applying its number format.
    ///
    /// If the cell has a style with a number format, a number is formatted
    /// according to that format code. Text, and a boolean as `TRUE` or `FALSE`,
    /// goes through the text section of the code: the fourth section, or a last
    /// section with `@`; without one it is returned as it is. Empty cells return
    /// an empty string.
    pub fn get_cell_formatted_value(&self, sheet: &str, cell: &str) -> Result<String> {
        let ws = self.worksheet_ref(sheet)?;
        let (col, row) = cell_name_to_coordinates(cell)?;

        let Some(xml_cell) = find_cell(ws, col, row) else {
            return Ok(String::new());
        };

        let cell_value = self.stored_cell_value(xml_cell)?;
        let date_system = self.date_system();

        let shown = match &cell_value {
            CellValue::Formula {
                result: Some(result),
                ..
            } => result.as_ref(),
            value => value,
        };
        if let Some(format_code) = self.cell_format_code(xml_cell) {
            match shown {
                CellValue::Number(number) | CellValue::Date(number) => {
                    let text = crate::numfmt::format_number_in(*number, &format_code, date_system);
                    return Ok(text);
                }
                CellValue::String(_) | CellValue::RichString(_) | CellValue::Bool(_) => {
                    let text = shown.to_string();
                    let formatted = crate::numfmt::format_text(&text, &format_code);
                    return Ok(formatted.map(String::from).unwrap_or(text));
                }
                _ => {}
            }
        }

        Ok(date_system.api_value(cell_value).to_string())
    }

    /// Get the number format code string for a cell from its style.
    /// Returns `None` if the cell has no style or the default "General" format.
    pub(crate) fn cell_format_code(&self, xml_cell: &Cell) -> Option<String> {
        let style_idx = xml_cell.s? as usize;
        let xf = self.stylesheet.cell_xfs.xfs.get(style_idx)?;
        let num_fmt_id = xf.num_fmt_id.unwrap_or(0);

        if num_fmt_id == 0 {
            return None;
        }

        // Try built-in format
        if let Some(code) = crate::numfmt::builtin_format_code(num_fmt_id) {
            return Some(code.to_string());
        }

        // Try custom format
        if let Some(ref num_fmts) = self.stylesheet.num_fmts {
            if let Some(nf) = num_fmts
                .num_fmts
                .iter()
                .find(|nf| nf.num_fmt_id == num_fmt_id)
            {
                return Some(nf.format_code.clone());
            }
        }

        None
    }

    /// Register a new style and return its ID.
    ///
    /// The style is deduplicated: if an identical style already exists in
    /// the stylesheet, the existing ID is returned.
    pub fn add_style(&mut self, style: &crate::style::Style) -> Result<u32> {
        if let Some(size) = style.font.as_ref().and_then(|font| font.size) {
            crate::rich_text::validate_font_size(size)?;
        }
        let (stylesheet, index) = self.stylesheet.indexed();
        crate::style::add_style_with_scan_limit(
            stylesheet,
            index,
            style,
            self.limits.style_scan_entries,
        )
    }

    /// Get the style ID applied to a cell.
    ///
    /// Returns `None` if the cell does not exist or has no explicit style
    /// (i.e. uses the default style 0).
    pub fn get_cell_style(&self, sheet: &str, cell: &str) -> Result<Option<u32>> {
        let ws = self.worksheet_ref(sheet)?;

        let (col, row) = cell_name_to_coordinates(cell)?;
        Ok(find_cell(ws, col, row).and_then(|cell| cell.s))
    }

    /// Set the style ID for a cell.
    ///
    /// If the cell does not exist, an empty cell with just the style is created.
    /// The `style_id` must be a valid index in cellXfs.
    pub fn set_cell_style(&mut self, sheet: &str, cell: &str, style_id: u32) -> Result<()> {
        // Validate the style_id.
        if style_id as usize >= self.stylesheet.cell_xfs.xfs.len() {
            return Err(Error::StyleNotFound { id: style_id });
        }

        let sheet_idx = self.sheet_index(sheet)?;
        let (col, row_num) = cell_name_to_coordinates(cell)?;
        let ws = self.worksheet_mut_keeping_groups(sheet_idx)?;
        find_or_create_cell(ws, col, row_num)?.s = Some(style_id);
        Ok(())
    }

    /// Merge a range of cells on the given sheet.
    ///
    /// `top_left` and `bottom_right` are cell references like "A1" and "C3".
    /// Returns an error if the range overlaps with an existing merge region.
    pub fn merge_cells(&mut self, sheet: &str, top_left: &str, bottom_right: &str) -> Result<()> {
        self.edit_worksheet(sheet, |ws| {
            crate::merge::merge_cells(ws, top_left, bottom_right)
        })
    }

    /// Remove a merged cell range from the given sheet.
    ///
    /// `reference` is the exact range string like "A1:C3".
    pub fn unmerge_cell(&mut self, sheet: &str, reference: &str) -> Result<()> {
        self.edit_worksheet(sheet, |ws| crate::merge::unmerge_cell(ws, reference))
    }

    /// Get all merged cell ranges on the given sheet.
    ///
    /// Returns a list of range strings like `["A1:B2", "D1:F3"]`.
    pub fn get_merge_cells(&self, sheet: &str) -> Result<Vec<String>> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::merge::get_merge_cells(ws))
    }

    /// Set a formula on a cell.
    ///
    /// This is a convenience wrapper around [`Self::set_cell_value`] with
    /// [`CellValue::Formula`]. Functions newer than Excel 2007 are stored, and
    /// read back, with the prefix that Excel needs, such as `_xlfn.IFS`; so are
    /// the parameters of LET and LAMBDA.
    pub fn set_cell_formula(&mut self, sheet: &str, cell: &str, formula: &str) -> Result<()> {
        self.set_cell_formula_with_limits(sheet, cell, formula, self.default_formula_limits())
    }

    /// Set a formula using caller-selected limits for this mutation,
    /// validated for the workbook's trust level.
    pub fn set_cell_formula_with_limits(
        &mut self,
        sheet: &str,
        cell: &str,
        formula: &str,
        limits: crate::formula::FormulaLimits,
    ) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        self.reject_streamed_mutation(sheet_idx)?;
        let (col, row_num) = cell_name_to_coordinates(cell)?;
        let budget = crate::formula::FormulaBudget::for_mutation_with_trust(limits, self.trust())?;
        budget.charge_mutation_cells(1)?;
        let formula_bytes = u64::try_from(formula.len()).unwrap_or(u64::MAX);
        budget.charge_mutation_input(formula_bytes)?;
        let stored = match self.table_around(sheet_idx, (col, row_num), formula)? {
            Some(table) => with_table_name(formula, &table),
            None => stored_formula(formula),
        };
        let formula = match stored {
            Some(stored) => stored,
            None => fallible_formula_copy(formula)?,
        };
        budget.charge_mutation_output(u64::try_from(formula.len()).unwrap_or(u64::MAX))?;
        check_literal_exponents(&formula)?;
        self.set_cell_value_at(
            sheet_idx,
            col,
            row_num,
            CellValue::Formula {
                expr: formula,
                result: None,
            },
        )
    }

    /// Fill a range of cells with a formula, adjusting row references for each
    /// row relative to the first cell in the range.
    ///
    /// `range` is an A1-style range like `"D2:D10"`. The `formula` is the base
    /// formula for the first cell of the range. For each subsequent row, the
    /// row references in the formula are shifted by the row offset. Absolute
    /// row references (`$1`) are left unchanged.
    pub fn fill_formula(&mut self, sheet: &str, range: &str, formula: &str) -> Result<()> {
        self.fill_formula_with_limits(sheet, range, formula, self.default_formula_limits())
    }

    /// Fill a single-column range using caller-selected limits, validated
    /// for the workbook's trust level.
    pub fn fill_formula_with_limits(
        &mut self,
        sheet: &str,
        range: &str,
        formula: &str,
        limits: crate::formula::FormulaLimits,
    ) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        self.reject_streamed_mutation(sheet_idx)?;
        let Some((start, end)) = range.split_once(':') else {
            return Err(Error::InvalidCellReference(
                "invalid fill formula range".to_string(),
            ));
        };
        if end.contains(':') {
            return Err(Error::InvalidCellReference(
                "invalid fill formula range".to_string(),
            ));
        }
        let (start_col, start_row) = cell_name_to_coordinates(start)?;
        let (end_col, end_row) = cell_name_to_coordinates(end)?;

        if start_col != end_col {
            return Err(Error::InvalidCellReference(
                "fill_formula only supports single-column ranges".to_string(),
            ));
        }
        if start_row > end_row {
            return Err(Error::InvalidCellReference(
                "fill_formula range must be ascending".to_string(),
            ));
        }

        let cell_count = u64::from(end_row - start_row) + 1;
        let budget = crate::formula::FormulaBudget::for_mutation_with_trust(limits, self.trust())?;
        budget.charge_mutation_cells(cell_count)?;
        let input_bytes = u64::try_from(formula.len()).unwrap_or(u64::MAX);
        budget.check_mutation_input(input_bytes)?;
        let scan_count = cell_count.saturating_mul(3).saturating_sub(2);
        let cumulative_input = input_bytes.saturating_mul(scan_count);
        budget.charge_mutation_input_total(cumulative_input)?;
        check_literal_exponents(formula)?;
        let stored = match self.table_around(sheet_idx, (start_col, start_row), formula)? {
            Some(table) => with_table_name(formula, &table),
            None => stored_formula(formula),
        };
        let formula = stored.as_deref().unwrap_or(formula);

        let mut cumulative_output = 0u64;
        for row in start_row..=end_row {
            let row_offset = row as i32 - start_row as i32;
            let shifted_len = if row_offset == 0 {
                formula.len()
            } else {
                crate::cell_ref_shift::shifted_cell_references_len_with_abs(
                    formula,
                    |col, r, _abs_col, abs_row| {
                        if abs_row {
                            (col, r)
                        } else {
                            (col, (r as i32 + row_offset) as u32)
                        }
                    },
                )?
            };
            cumulative_output =
                cumulative_output.saturating_add(u64::try_from(shifted_len).unwrap_or(u64::MAX));
        }
        budget.charge_mutation_output(cumulative_output)?;

        let capacity = usize::try_from(cell_count)
            .map_err(|_| Error::Internal("formula fill range is too large".to_string()))?;
        let mut staged = Vec::new();
        staged
            .try_reserve_exact(capacity)
            .map_err(|_| Error::Internal("formula fill allocation failed".to_string()))?;

        for row in start_row..=end_row {
            let row_offset = row as i32 - start_row as i32;
            let adjusted = if row_offset == 0 {
                fallible_formula_copy(formula)?
            } else {
                let shifted_len = crate::cell_ref_shift::shifted_cell_references_len_with_abs(
                    formula,
                    |col, r, _abs_col, abs_row| {
                        if abs_row {
                            (col, r)
                        } else {
                            (col, (r as i32 + row_offset) as u32)
                        }
                    },
                )?;
                crate::cell_ref_shift::shift_cell_references_with_abs_preallocated(
                    formula,
                    shifted_len,
                    |col, r, _abs_col, abs_row| {
                        if abs_row {
                            (col, r)
                        } else {
                            (col, (r as i32 + row_offset) as u32)
                        }
                    },
                )?
            };
            staged.push((row, adjusted));
        }

        self.ensure_hydrated(sheet_idx)?;
        let mut targets = CellTargets::default();
        let writes: Vec<(u32, u32, CellValue)> = staged
            .into_iter()
            .map(|(row, expr)| (row, start_col, CellValue::Formula { expr, result: None }))
            .collect();
        for (row, col, value) in &writes {
            targets.add(*row, *col, value);
        }
        self.apply_cell_writes(sheet_idx, targets, writes)
    }

    /// Set a cell to a rich text value (multiple formatted runs).
    pub fn set_cell_rich_text(
        &mut self,
        sheet: &str,
        cell: &str,
        runs: Vec<crate::rich_text::RichTextRun>,
    ) -> Result<()> {
        self.set_cell_value(sheet, cell, CellValue::RichString(runs))
    }

    /// Get rich text runs for a cell, if it contains rich text.
    ///
    /// Returns `None` if the cell is empty, contains a plain string, or holds
    /// a non-string value.
    pub fn get_cell_rich_text(
        &self,
        sheet: &str,
        cell: &str,
    ) -> Result<Option<Vec<crate::rich_text::RichTextRun>>> {
        let (col, row) = cell_name_to_coordinates(cell)?;
        let ws = self.worksheet_ref(sheet)?;

        let Some(xml_cell) = find_cell(ws, col, row) else {
            return Ok(None);
        };

        if xml_cell.t == CellTypeTag::SharedString {
            if let Some(ref v) = xml_cell.v {
                if let Ok(idx) = v.parse::<usize>() {
                    return Ok(self.sst_runtime.get_rich_text(idx));
                }
            }
        }
        Ok(None)
    }

    /// Set multiple cell values at once. Each entry is a (cell_ref, value) pair.
    ///
    /// This is more efficient than calling `set_cell_value` repeatedly from
    /// FFI because it crosses the language boundary only once. Shared formulas
    /// are handled as in [`Self::set_cell_value`], but no style changes: a date
    /// written to a cell without a date number format reads back as a number. An
    /// error leaves the cells unchanged.
    ///
    /// Cells that an array formula fills can be written only together with the first
    /// cell of its range, in any order; see [`Self::set_cell_value`].
    pub fn set_cell_values(
        &mut self,
        sheet: &str,
        mut entries: Vec<(String, CellValue)>,
    ) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        self.reject_streamed_mutation(sheet_idx)?;
        let limits = self.limits();
        validate_mutation_values(
            entries.iter_mut().map(|(_, value)| value),
            limits.formula,
            limits.trust,
            true,
        )?;
        for (cell, value) in &entries {
            validate_stored_string(value)?;
            cell_name_to_coordinates(cell)?;
        }
        self.set_cell_values_prevalidated(sheet_idx, entries)
    }

    /// Decodes a raw transfer buffer (the `raw_transfer` or
    /// `raw_transfer_v2` format) and writes its cells to `sheet`, with the
    /// buffer's first cell placed at `start_cell` (for example `"A1"`).
    ///
    /// Decoding uses the workbook's traversal and formula limits, so a
    /// trusted workbook accepts buffers beyond the untrusted defaults. On
    /// error the sheet is unchanged.
    pub fn set_sheet_data_buffer(
        &mut self,
        sheet: &str,
        buf: &[u8],
        start_cell: &str,
    ) -> Result<()> {
        let (start_col, start_row) = cell_name_to_coordinates(start_cell)?;
        crate::raw_transfer_write::validate_cell_transfer_target(self, sheet)?;
        let formula = crate::formula::FormulaBudget::for_mutation_with_trust(
            self.default_formula_limits(),
            self.trust(),
        )?;
        let transfer =
            crate::raw_transfer_write::raw_buffer_to_validated_cell_transfer_with_budget(
                buf,
                start_row,
                start_col,
                self.default_traversal_limits(),
                formula,
            )?;
        self.set_validated_cell_transfer(sheet, transfer)
    }

    /// Apply an opaque raw transfer without resetting its formula budget.
    pub fn set_validated_cell_transfer(
        &mut self,
        sheet: &str,
        mut transfer: crate::raw_transfer_write::ValidatedCellTransfer,
    ) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        self.reject_streamed_mutation(sheet_idx)?;
        for (_, value) in &mut transfer.entries {
            validate_finite_cell_value(value)?;
            if let CellValue::Formula { expr, .. } = value {
                check_literal_exponents(expr)?;
                store_function_names(expr);
            }
        }
        self.set_cell_values_prevalidated(sheet_idx, transfer.entries)
    }

    fn set_cell_values_prevalidated(
        &mut self,
        sheet_idx: usize,
        mut entries: Vec<(String, CellValue)>,
    ) -> Result<()> {
        self.ensure_hydrated(sheet_idx)?;

        let mut tables = TableNames::new(self, sheet_idx);
        let mut coordinates = Vec::with_capacity(entries.len());
        let mut targets = CellTargets::with_capacity(entries.len());
        for (cell, value) in &mut entries {
            let (col, row_num) = cell_name_to_coordinates(cell)?;
            validate_run_colors(value, col, row_num)?;
            tables.complete(col, row_num, value)?;
            coordinates.push((row_num, col));
            targets.add(row_num, col, value);
        }
        let writes = entries
            .into_iter()
            .zip(coordinates)
            .map(|((_, value), (row_num, col))| (row_num, col, value));
        self.apply_cell_writes(sheet_idx, targets, writes)
    }

    /// Apply cell writes to a hydrated sheet in input order, replacing its
    /// streamed rows if it has any.
    ///
    /// `targets` describes `writes`, which yields `(row, col, value)` triples.
    /// Missing rows and cells are inserted with one merge per sheet and per row,
    /// so the cost is linear in existing plus new entries instead of shifting
    /// the tail of the sheet for every insertion. `Empty` removes the cell; a
    /// later write to the same position recreates it unstyled, as a fresh cell.
    ///
    /// Everything that can fail comes before the first change to the sheet.
    fn apply_cell_writes<I>(
        &mut self,
        sheet_idx: usize,
        mut targets: CellTargets,
        writes: I,
    ) -> Result<()>
    where
        I: IntoIterator<Item = (u32, u32, CellValue)>,
    {
        sort_and_dedup(&mut targets.rows);
        sort_and_dedup(&mut targets.filled);
        sort_and_dedup(&mut targets.cleared);

        let date_system = self.date_system();
        let ws = self.worksheets[sheet_idx].1.get_mut().unwrap();
        let metadata = MetadataSource {
            relationships: &self.workbook_rels,
            parts: &self.unknown_parts,
        };
        let spills = self
            .array_ranges
            .check_writes(sheet_idx, ws, &targets, &metadata)?;
        let sheet_rows = &ws.sheet_data.rows;

        let new_rows: Vec<Row> = targets
            .rows
            .iter()
            .filter(|row_num| {
                sheet_rows
                    .binary_search_by_key(*row_num, |row| row.r)
                    .is_err()
            })
            .map(|&row_num| new_row(row_num))
            .collect();
        let mut new_cells: Vec<(u32, Vec<Cell>)> = Vec::new();
        let mut master_groups: Vec<u32> = Vec::new();
        for group in targets.filled.chunk_by(|left, right| left.0 == right.0) {
            let row_num = group[0].0;
            let existing: &[Cell] = match sheet_rows.binary_search_by_key(&row_num, |row| row.r) {
                Ok(idx) => &sheet_rows[idx].cells,
                Err(_) => &[],
            };
            let mut cells = Vec::with_capacity(group.len());
            for &(_, col) in group {
                match existing.binary_search_by_key(&col, |cell| cell.col) {
                    Ok(idx) => master_groups.extend(shared_master_group(&existing[idx])),
                    Err(_) => cells.push(Cell {
                        r: crate::utils::cell_ref::compact_cell_ref(col, row_num)?,
                        col,
                        ..Default::default()
                    }),
                }
            }
            if !cells.is_empty() {
                new_cells.push((row_num, cells));
            }
        }
        for &(row_num, col) in &targets.cleared {
            master_groups.extend(find_cell(ws, col, row_num).and_then(shared_master_group));
        }

        if !master_groups.is_empty() {
            sort_and_dedup(&mut master_groups);
            let mut budget = FormulaBudget::for_mutation_prevalidated(self.limits.formula);
            materialize_groups(ws, &master_groups, &mut budget)?;
            self.forget_shared_formulas(sheet_idx);
        }
        self.invalidate_streamed(sheet_idx);
        self.mark_sheet_dirty_keeping_groups(sheet_idx);
        if !spills.is_empty() {
            self.end_spills(sheet_idx, &spills)?;
        }

        let sheet_rows = &mut self.worksheets[sheet_idx]
            .1
            .get_mut()
            .unwrap()
            .sheet_data
            .rows;

        merge_sorted_missing(sheet_rows, new_rows, |row| row.r);
        for (row_num, cells) in new_cells {
            if let Ok(idx) = sheet_rows.binary_search_by_key(&row_num, |row| row.r) {
                merge_sorted_missing(&mut sheet_rows[idx].cells, cells, |cell| cell.col);
            }
        }

        // Removals are deferred so that positions stay stable while writes
        // are applied in input order.
        let mut removed: HashSet<(u32, u32)> = HashSet::new();
        let mut names_a_sheet = false;
        for (row_num, col, value) in writes {
            let Ok(row_idx) = sheet_rows.binary_search_by_key(&row_num, |row| row.r) else {
                continue;
            };
            let row = &mut sheet_rows[row_idx];
            let found = row.cells.binary_search_by_key(&col, |cell| cell.col);
            if value == CellValue::Empty {
                if found.is_ok() && !spills.ignores_clearing(col, row_num) {
                    removed.insert((row_num, col));
                }
                continue;
            }
            let Ok(cell_idx) = found else {
                continue;
            };
            let xml_cell = &mut row.cells[cell_idx];
            if !removed.is_empty() && removed.remove(&(row_num, col)) {
                xml_cell.s = None;
                xml_cell.update_meta(|meta| {
                    meta.ph = false;
                    meta.ext_lst = None;
                });
            }
            if let CellValue::Formula { expr, .. } = &value {
                names_a_sheet = names_a_sheet || expr.contains('!');
            }
            value_to_xml_cell(&mut self.sst_runtime, xml_cell, value, date_system);
        }

        if !removed.is_empty() {
            let mut removed: Vec<(u32, u32)> = removed.into_iter().collect();
            removed.sort_unstable();
            for group in removed.chunk_by(|left, right| left.0 == right.0) {
                let Ok(row_idx) = sheet_rows.binary_search_by_key(&group[0].0, |row| row.r) else {
                    continue;
                };
                let mut pending = group.iter().map(|&(_, col)| col).peekable();
                sheet_rows[row_idx].cells.retain(|cell| {
                    while pending.next_if(|&col| col < cell.col).is_some() {}
                    pending.next_if_eq(&cell.col).is_none()
                });
            }
        }
        if let Some(ws) = self.worksheets[sheet_idx].1.get_mut() {
            spills.remove_blank_cells(ws);
        }

        self.note_written_formula(sheet_idx, names_a_sheet);
        Ok(())
    }

    /// Set a contiguous block of cell values from a 2D array.
    ///
    /// `data` is a row-major 2D array of values. `start_row` and `start_col`
    /// are 1-based. The first value in `data[0][0]` maps to the cell at
    /// `(start_col, start_row)`.
    ///
    /// This is the fastest way to populate a sheet from JS because it crosses
    /// the FFI boundary only once for the entire dataset. Shared formulas
    /// and styles are handled as in [`Self::set_cell_values`].
    ///
    /// The rows of a streamed sheet are replaced as a whole. An error leaves the
    /// sheet unchanged.
    pub fn set_sheet_data(
        &mut self,
        sheet: &str,
        mut data: Vec<Vec<CellValue>>,
        start_row: u32,
        start_col: u32,
    ) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        let row_count = u32::try_from(data.len()).map_err(|_| Error::InvalidRowNumber(u32::MAX))?;
        if row_count > 0 {
            // Validate the origin itself: when every row is empty the column
            // check below is skipped and `start_row` would otherwise escape.
            crate::utils::cell_ref::compact_cell_ref(start_col, start_row)?;
            let last_row = start_row
                .checked_add(row_count - 1)
                .ok_or(Error::InvalidRowNumber(u32::MAX))?;
            crate::utils::cell_ref::compact_cell_ref(start_col, last_row)?;
        }

        let max_cols = data.iter().map(Vec::len).max().unwrap_or(0);
        if max_cols > 0 {
            let width =
                u32::try_from(max_cols).map_err(|_| Error::InvalidColumnNumber(u32::MAX))?;
            let last_col = start_col
                .checked_add(width - 1)
                .ok_or(Error::InvalidColumnNumber(u32::MAX))?;
            crate::utils::cell_ref::compact_cell_ref(last_col, start_row)?;
        }

        let limits = self.limits();
        validate_mutation_values(
            data.iter_mut().flatten(),
            limits.formula,
            limits.trust,
            true,
        )?;
        let mut tables = TableNames::new(self, sheet_idx);
        for (row_num, row_values) in (start_row..).zip(&mut data) {
            for (col, value) in (start_col..).zip(row_values) {
                validate_stored_string(value)?;
                validate_run_colors(value, col, row_num)?;
                tables.complete(col, row_num, value)?;
            }
        }

        self.ensure_hydrated(sheet_idx)?;

        let mut targets = CellTargets::with_capacity(data.iter().map(Vec::len).sum());
        for (row_num, row_values) in (start_row..).zip(&data) {
            // A row without values is created as well.
            targets.rows.push(row_num);
            for (col, value) in (start_col..).zip(row_values) {
                targets.add(row_num, col, value);
            }
        }
        let writes = data
            .into_iter()
            .enumerate()
            .flat_map(|(row_offset, row_values)| {
                let row_num = start_row + row_offset as u32;
                row_values
                    .into_iter()
                    .enumerate()
                    .map(move |(col_offset, value)| (row_num, start_col + col_offset as u32, value))
            });
        self.apply_cell_writes(sheet_idx, targets, writes)
    }

    /// Set values in a single row starting from the given column.
    ///
    /// `row_num` is 1-based. `start_col` is 1-based.
    /// Values are placed left-to-right starting at `start_col`.
    pub fn set_row_values(
        &mut self,
        sheet: &str,
        row_num: u32,
        start_col: u32,
        values: Vec<CellValue>,
    ) -> Result<()> {
        self.set_sheet_data(sheet, vec![values], row_num, start_col)
    }
}

/// The cells that a batch of writes touches, as `(row, column)` pairs in any
/// order and with duplicates.
#[derive(Default)]
pub(super) struct CellTargets {
    /// Every row that must exist afterwards, also one that only gets `Empty`.
    rows: Vec<u32>,
    /// Cells that receive a value.
    pub(super) filled: Vec<(u32, u32)>,
    /// Cells that are removed.
    pub(super) cleared: Vec<(u32, u32)>,
}

impl CellTargets {
    /// Targets with room for `cells` values.
    fn with_capacity(cells: usize) -> Self {
        Self {
            filled: Vec::with_capacity(cells),
            ..Self::default()
        }
    }

    /// Records that `value` is written to a cell.
    fn add(&mut self, row: u32, col: u32, value: &CellValue) {
        if self.rows.last() != Some(&row) {
            self.rows.push(row);
        }
        match value {
            CellValue::Empty => self.cleared.push((row, col)),
            _ => self.filled.push((row, col)),
        }
    }
}

/// Where a cell is in the sorted rows of a sheet and the sorted cells of its
/// row, or, as `Err`, where it belongs.
struct CellPosition {
    row: std::result::Result<usize, usize>,
    cell: std::result::Result<usize, usize>,
}

impl CellPosition {
    /// Looks up the cell at `(col, row)`.
    fn find(ws: &WorksheetXml, col: u32, row: u32) -> Self {
        let rows = &ws.sheet_data.rows;
        let row = rows.binary_search_by_key(&row, |r| r.r);
        let cell = match row {
            Ok(idx) => rows[idx].cells.binary_search_by_key(&col, |c| c.col),
            Err(_) => Err(0),
        };
        Self { row, cell }
    }

    /// The cell, if it exists. `ws` is the sheet of the lookup.
    fn cell<'a>(&self, ws: &'a WorksheetXml) -> Option<&'a Cell> {
        let cells = &ws.sheet_data.rows[self.row.ok()?].cells;
        Some(&cells[self.cell.ok()?])
    }

    /// The cell, inserted empty and unstyled if it is missing. `ws`, `col` and
    /// `row` are those of the lookup. Fails without a change for a position
    /// outside the grid.
    fn cell_or_insert<'a>(
        &self,
        ws: &'a mut WorksheetXml,
        col: u32,
        row: u32,
    ) -> Result<&'a mut Cell> {
        let missing = match self.cell {
            Ok(_) => None,
            Err(_) => Some(Cell {
                r: crate::utils::cell_ref::compact_cell_ref(col, row)?,
                col,
                ..Default::default()
            }),
        };
        let rows = &mut ws.sheet_data.rows;
        let (Ok(row_idx) | Err(row_idx)) = self.row;
        if self.row.is_err() {
            rows.insert(row_idx, new_row(row));
        }
        let cells = &mut rows[row_idx].cells;
        let (Ok(idx) | Err(idx)) = self.cell;
        if let Some(cell) = missing {
            cells.insert(idx, cell);
        }
        Ok(&mut cells[idx])
    }
}

/// The cell at `(col, row)`, if it exists.
pub(super) fn find_cell(ws: &WorksheetXml, col: u32, row: u32) -> Option<&Cell> {
    CellPosition::find(ws, col, row).cell(ws)
}

/// The cell at `(col, row)`, inserted empty and unstyled if it is missing.
/// Fails without a change for a position outside the grid.
fn find_or_create_cell(ws: &mut WorksheetXml, col: u32, row: u32) -> Result<&mut Cell> {
    CellPosition::find(ws, col, row).cell_or_insert(ws, col, row)
}

/// The shared-formula group whose text `cell` stores. The other cells of the
/// group lose their formula when that text goes away.
fn shared_master_group(cell: &Cell) -> Option<u32> {
    let formula = cell.f.as_deref()?;
    let is_member = formula.t.as_deref() == Some("shared");
    let group = formula.si.filter(|_| is_member)?;
    follower_group(formula).is_none().then_some(group)
}

/// Check each value in order: finite numbers first, then, for formulas, the
/// mutation budget of `limits`. With `prevalidated`, `limits` come from the
/// workbook's resolved profile, so the budget is built without ceiling
/// checks and only when the first formula appears. Otherwise `limits` are
/// validated for `trust` before any value, so invalid explicit limits fail
/// even when no formula is written.
fn validate_mutation_values<'a>(
    values: impl IntoIterator<Item = &'a mut CellValue>,
    limits: crate::formula::FormulaLimits,
    trust: crate::trust::Trust,
    prevalidated: bool,
) -> Result<()> {
    let mut budget = if prevalidated {
        None
    } else {
        Some(crate::formula::FormulaBudget::for_mutation_with_trust(
            limits, trust,
        )?)
    };
    for value in values {
        validate_finite_cell_value(value)?;
        if let CellValue::Formula { expr, result } = value {
            let budget = budget.get_or_insert_with(|| {
                crate::formula::FormulaBudget::for_mutation_prevalidated(limits)
            });
            budget.charge_mutation_cells(1)?;
            let input_bytes = u64::try_from(expr.len()).unwrap_or(u64::MAX);
            let cached_output_bytes = result
                .as_deref()
                .map(formula_cached_result_output_len)
                .transpose()?
                .unwrap_or(0);
            budget.charge_mutation_input(input_bytes)?;
            store_function_names(expr);
            let stored_bytes = u64::try_from(expr.len()).unwrap_or(u64::MAX);
            budget.charge_mutation_output(stored_bytes.saturating_add(cached_output_bytes))?;
            check_literal_exponents(expr)?;
        }
    }
    Ok(())
}

/// Reject values that would serialize as `NaN`, `inf`, or `-inf`.
///
/// Numbers, date serials, numeric or date formula cached results, and
/// rich-text font sizes must be finite. Non-finite numbers return the same
/// `Error::StreamNonFiniteValue` the stream writer uses, so every write path
/// rejects them identically.
fn validate_finite_cell_value(value: &CellValue) -> Result<()> {
    match value {
        CellValue::Number(n) | CellValue::Date(n) if !n.is_finite() => {
            Err(Error::StreamNonFiniteValue)
        }
        CellValue::Formula {
            result: Some(result),
            ..
        } => match result.as_ref() {
            CellValue::Number(n) | CellValue::Date(n) if !n.is_finite() => {
                Err(Error::StreamNonFiniteValue)
            }
            _ => Ok(()),
        },
        CellValue::RichString(runs) => crate::rich_text::validate_run_sizes(runs),
        _ => Ok(()),
    }
}

/// The tables of a sheet, read when a formula has a reference without the name of one,
/// such as `[@Qty]`.
struct TableNames<'w> {
    workbook: &'w mut Workbook,
    sheet_idx: usize,
    /// Whether a table was looked for. The names are listed for the second time, because
    /// most writes ask only once.
    was_asked: bool,
    /// The names of the tables by their cells.
    tables: Option<FilledCells<String>>,
    /// Counts the formulas that [`complete`](Self::complete) makes longer.
    budget: Option<FormulaBudget>,
}

impl<'w> TableNames<'w> {
    fn new(workbook: &'w mut Workbook, sheet_idx: usize) -> Self {
        TableNames {
            workbook,
            sheet_idx,
            was_asked: false,
            tables: None,
            budget: None,
        }
    }

    /// The table that has the cell `(col, row)` if `formula` needs its name.
    fn around(&mut self, col: u32, row: u32, formula: &str) -> Result<Option<String>> {
        if !has_nameless_reference(formula) {
            return Ok(None);
        }
        if let Some(tables) = &self.tables {
            return Ok(tables.find(col, row).map(|(_, name)| name.clone()));
        }
        // Kept by the workbook, so that the next write does not parse them again.
        self.workbook.hydrate_tables()?;
        let tables = self.workbook.tables.iter();
        let mut tables = tables
            .filter(|table| table.2 == self.sheet_idx)
            .filter_map(|(_, table, _)| Some((named_area(&table.reference)?, table)));
        if !std::mem::replace(&mut self.was_asked, true) {
            let around = tables.find(|(area, _)| area.contains(col, row));
            return Ok(around.map(|(_, table)| table.display_name.clone()));
        }
        let tables = tables.map(|(area, table)| (area, table.display_name.clone()));
        let tables = self.tables.insert(FilledCells::new(tables.collect()));
        Ok(tables.find(col, row).map(|(_, name)| name.clone()))
    }

    /// Writes the name of its table into the formula `value` of the cell `(col, row)`,
    /// as Excel does.
    fn complete(&mut self, col: u32, row: u32, value: &mut CellValue) -> Result<()> {
        if let CellValue::Formula { expr, .. } = value {
            if let Some(table) = self.around(col, row, expr)? {
                if let Some(stored) = with_table_name(expr, &table) {
                    let budget = match &self.budget {
                        Some(budget) => budget,
                        None => {
                            let limits = self.workbook.default_formula_limits();
                            let trust = self.workbook.trust();
                            let budget = FormulaBudget::for_mutation_with_trust(limits, trust)?;
                            self.budget.insert(budget)
                        }
                    };
                    budget.charge_mutation_output(stored.len() as u64)?;
                    *expr = stored;
                }
            }
        }
        Ok(())
    }
}

/// Gives the functions in the formula of a caller the names that Excel stores.
fn store_function_names(formula: &mut String) {
    if let Some(stored) = stored_formula(formula) {
        *formula = stored;
    }
}

fn fallible_formula_copy(formula: &str) -> Result<String> {
    let mut copy = String::new();
    copy.try_reserve_exact(formula.len())
        .map_err(|_| Error::Internal("formula allocation failed".to_string()))?;
    copy.push_str(formula);
    Ok(copy)
}

/// Reject text over Excel's limit of 32,767 UTF-16 code units and unknown error
/// tokens, also as cached formula results.
fn validate_stored_string(value: &CellValue) -> Result<()> {
    match value {
        CellValue::String(value) => check_cell_text(value),
        CellValue::RichString(runs) => {
            check_cell_text_parts(runs.iter().map(|run| run.text.as_str()))
        }
        CellValue::Error(value) => crate::utils::validate_error_cell_value(value),
        CellValue::Formula {
            result: Some(result),
            ..
        } => match result.as_ref() {
            CellValue::Error(value) => crate::utils::validate_error_cell_value(value),
            _ => Ok(()),
        },
        _ => Ok(()),
    }
}

/// Reject a rich text run whose color [`crate::color::parse_argb`] does not
/// accept. The error names the cell at `(col, row)`.
fn validate_run_colors(value: &CellValue, col: u32, row: u32) -> Result<()> {
    let CellValue::RichString(runs) = value else {
        return Ok(());
    };
    for color in runs.iter().filter_map(|run| run.color.as_deref()) {
        if let Err(Error::InvalidArgument(message)) = crate::color::parse_argb(color) {
            let cell = crate::utils::cell_ref::coordinates_to_cell_name(col, row)?;
            return Err(Error::InvalidArgument(format!("cell {cell}: {message}")));
        }
    }
    Ok(())
}

/// Bytes that the cached formula result `value` adds to the output. Fails for
/// text over the cell text limit and for a value that cannot be cached.
fn formula_cached_result_output_len(value: &CellValue) -> Result<u64> {
    let length = match value {
        CellValue::Empty => 0,
        CellValue::Bool(_) => 1,
        CellValue::Number(value) => value.to_string().len(),
        CellValue::Date(serial) => crate::date_serial::serial_to_date_cell_text(*serial)
            .map(|text| text.len())
            .unwrap_or_else(|| serial.to_string().len()),
        CellValue::String(value) | CellValue::Error(value) => {
            check_cell_text(value)?;
            value.len()
        }
        CellValue::Formula { .. } | CellValue::RichString(_) => {
            return Err(Error::Internal(
                "unsupported formula cached result type".to_string(),
            ));
        }
    };
    u64::try_from(length)
        .map_err(|_| Error::Internal("formula cached result is not addressable".to_string()))
}

/// Write a CellValue into an XML Cell (mutating it in place). Dates become
/// serials of `date_system`.
pub(crate) fn value_to_xml_cell(
    sst: &mut SharedStringTable,
    xml_cell: &mut Cell,
    value: CellValue,
    date_system: DateSystem,
) {
    // Clear previous values. The metadata records describe the old content (a
    // dynamic array formula, a rich value), so they go with it.
    xml_cell.t = CellTypeTag::None;
    if xml_cell.rare.is_some() {
        xml_cell.update_meta(|meta| {
            meta.cm = 0;
            meta.vm = 0;
        });
    }
    xml_cell.v = None;
    xml_cell.f = None;
    xml_cell.is = None;

    match value {
        CellValue::String(s) => {
            let idx = sst.add_owned(s);
            xml_cell.t = CellTypeTag::SharedString;
            xml_cell.v = Some(idx.to_string());
        }
        CellValue::Number(n) => {
            xml_cell.v = Some(n.to_string());
        }
        CellValue::Date(serial) => {
            // Dates are stored as numbers in Excel. The style must apply a
            // date number format for correct display.
            xml_cell.v = Some(date_system.stored_serial(serial).to_string());
        }
        CellValue::Bool(b) => {
            xml_cell.t = CellTypeTag::Boolean;
            xml_cell.v = Some(if b { "1" } else { "0" }.to_string());
        }
        CellValue::Formula { expr, result } => {
            xml_cell.f = Some(Box::new(CellFormula {
                value: Some(expr),
                ..Default::default()
            }));
            if let Some(result) = result {
                write_formula_cached_result(xml_cell, *result, date_system);
            }
        }
        CellValue::Error(e) => {
            xml_cell.t = CellTypeTag::Error;
            xml_cell.v = Some(stored_error_code(&e).to_string());
        }
        CellValue::Empty => {
            // Already cleared above; the caller should have removed the cell.
        }
        CellValue::RichString(runs) => {
            let idx = sst.add_rich_text(&runs);
            xml_cell.t = CellTypeTag::SharedString;
            xml_cell.v = Some(idx.to_string());
        }
    }
}

fn write_formula_cached_result(xml_cell: &mut Cell, result: CellValue, date_system: DateSystem) {
    match result {
        CellValue::Empty | CellValue::Formula { .. } | CellValue::RichString(_) => {}
        CellValue::Bool(value) => {
            xml_cell.t = CellTypeTag::Boolean;
            xml_cell.v = Some(if value { "1" } else { "0" }.to_string());
        }
        CellValue::Number(value) => xml_cell.v = Some(value.to_string()),
        // A serial without ISO text is cached as a plain number.
        CellValue::Date(serial) => match date_system.date_cell_text(serial) {
            Some(text) => {
                xml_cell.t = CellTypeTag::Date;
                xml_cell.v = Some(text);
            }
            None => xml_cell.v = Some(date_system.stored_serial(serial).to_string()),
        },
        CellValue::String(value) => {
            xml_cell.t = CellTypeTag::FormulaString;
            xml_cell.v = Some(value);
        }
        CellValue::Error(value) => {
            xml_cell.t = CellTypeTag::Error;
            xml_cell.v = Some(stored_error_code(&value).to_string());
        }
    }
}

/// Create a new empty row with the given 1-based row number.
pub(crate) fn new_row(row_num: u32) -> Row {
    Row {
        r: row_num,
        ..Default::default()
    }
}

/// Sort `values` (skipped when already sorted) and drop duplicates.
fn sort_and_dedup<T: Ord>(values: &mut Vec<T>) {
    if !values.is_sorted() {
        values.sort_unstable();
    }
    values.dedup();
}

/// Merge `missing` into `items`. Both must be sorted by `key`, and no key in
/// `missing` may already occur in `items`. Runs one backward pass over the
/// tail that moves, so appending costs only the new items.
fn merge_sorted_missing<T: Clone, K: Ord>(
    items: &mut Vec<T>,
    mut missing: Vec<T>,
    key: impl Fn(&T) -> K,
) {
    let (Some(first), Some(last)) = (missing.first(), items.last()) else {
        if items.is_empty() {
            *items = missing;
        }
        return;
    };
    if key(last) < key(first) {
        items.append(&mut missing);
        return;
    }
    let filler = first.clone();
    let mut read = items.len();
    items.resize(read + missing.len(), filler);
    let mut write = items.len();
    while let Some(next) = missing.pop() {
        let next_key = key(&next);
        while read > 0 && key(&items[read - 1]) > next_key {
            read -= 1;
            write -= 1;
            items.swap(read, write);
        }
        write -= 1;
        items[write] = next;
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::utils::constants::MAX_CELL_CHARS;
    use tempfile::TempDir;

    #[test]
    fn test_set_and_get_string_value() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Hello").unwrap();
        let val = wb.get_cell_value("Sheet1", "A1").unwrap();
        assert_eq!(val, CellValue::String("Hello".to_string()));
    }

    #[test]
    fn test_set_and_get_number_value() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "B2", 42.5f64).unwrap();
        let val = wb.get_cell_value("Sheet1", "B2").unwrap();
        assert_eq!(val, CellValue::Number(42.5));
    }

    #[test]
    fn test_set_and_get_bool_value() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "C3", true).unwrap();
        let val = wb.get_cell_value("Sheet1", "C3").unwrap();
        assert_eq!(val, CellValue::Bool(true));

        wb.set_cell_value("Sheet1", "D4", false).unwrap();
        let val = wb.get_cell_value("Sheet1", "D4").unwrap();
        assert_eq!(val, CellValue::Bool(false));
    }

    #[test]
    fn test_set_value_sheet_not_found() {
        let mut wb = Workbook::new();
        let result = wb.set_cell_value("NoSuchSheet", "A1", "test");
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_get_value_sheet_not_found() {
        let wb = Workbook::new();
        let result = wb.get_cell_value("NoSuchSheet", "A1");
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_get_empty_cell_returns_empty() {
        let wb = Workbook::new();
        let val = wb.get_cell_value("Sheet1", "Z99").unwrap();
        assert_eq!(val, CellValue::Empty);
    }

    #[test]
    fn test_cell_value_roundtrip_save_open() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("cell_roundtrip.xlsx");

        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Hello").unwrap();
        wb.set_cell_value("Sheet1", "B1", 42.0f64).unwrap();
        wb.set_cell_value("Sheet1", "C1", true).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(
            wb2.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("Hello".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::Number(42.0)
        );
        assert_eq!(
            wb2.get_cell_value("Sheet1", "C1").unwrap(),
            CellValue::Bool(true)
        );
    }

    #[test]
    fn test_set_empty_value_clears_cell() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "test").unwrap();
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("test".to_string())
        );

        wb.set_cell_value("Sheet1", "A1", CellValue::Empty).unwrap();
        assert_eq!(wb.get_cell_value("Sheet1", "A1").unwrap(), CellValue::Empty);
    }

    #[test]
    fn test_string_too_long_returns_error() {
        let mut wb = Workbook::new();
        let long_string = "x".repeat(MAX_CELL_CHARS + 1);
        let result = wb.set_cell_value("Sheet1", "A1", long_string.as_str());
        assert!(result.is_err());
        assert!(matches!(
            result.unwrap_err(),
            Error::CellValueTooLong { .. }
        ));
    }

    #[test]
    fn test_set_multiple_cells_same_row() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "first").unwrap();
        wb.set_cell_value("Sheet1", "B1", "second").unwrap();
        wb.set_cell_value("Sheet1", "C1", "third").unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("first".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::String("second".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "C1").unwrap(),
            CellValue::String("third".to_string())
        );
    }

    /// Row 1 of the saved first worksheet part.
    fn saved_row(wb: &Workbook) -> String {
        use std::io::Read as _;
        let buffer = wb.save_to_buffer().unwrap();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
        let mut xml = String::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        let start = xml.find("<row").unwrap_or(xml.len());
        let end = xml.find("</sheetData>").unwrap_or(xml.len());
        xml[start..end.max(start)].to_string()
    }

    #[test]
    fn a_cell_cleared_and_set_in_one_batch_has_no_old_extension() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", 1.0).unwrap();
        let ws = wb.worksheet_mut("Sheet1").unwrap();
        ws.sheet_data.rows[0].cells[0].update_meta(|meta| {
            meta.ext_lst = Some(sheetkit_xml::raw::XmlFragment {
                name: "extLst".to_string(),
                attributes: Vec::new(),
                children: Vec::new(),
            });
        });
        let entries = [CellValue::Empty, CellValue::Number(2.0)];
        let entries = entries.map(|value| ("A1".to_string(), value));
        wb.set_cell_values("Sheet1", entries.to_vec()).unwrap();
        assert!(!saved_row(&wb).contains("extLst"));
    }

    #[test]
    fn replacing_cell_content_drops_its_metadata_and_styling_keeps_it() {
        let rich_value = || {
            let mut wb = Workbook::new();
            wb.set_cell_value("Sheet1", "A1", 1.0).unwrap();
            let ws = wb.worksheet_mut("Sheet1").unwrap();
            let cell = &mut ws.sheet_data.rows[0].cells[0];
            cell.update_meta(|meta| {
                meta.cm = 3;
                meta.vm = 4;
            });
            wb
        };
        type Edit = fn(&mut Workbook) -> Result<()>;
        let edits: [(&str, Edit); 7] = [
            ("value", |wb| wb.set_cell_value("Sheet1", "A1", 2.0)),
            ("empty", |wb| {
                wb.set_cell_value("Sheet1", "A1", CellValue::Empty)
            }),
            ("batch", |wb| {
                wb.set_cell_values("Sheet1", vec![("A1".to_string(), CellValue::Bool(true))])
            }),
            ("sheet data", |wb| {
                wb.set_sheet_data("Sheet1", vec![vec![CellValue::from("x")]], 1, 1)
            }),
            ("formula", |wb| wb.set_cell_formula("Sheet1", "A1", "1+1")),
            ("fill", |wb| wb.fill_formula("Sheet1", "A1:A2", "1+1")),
            ("rich text", |wb| {
                wb.set_cell_rich_text(
                    "Sheet1",
                    "A1",
                    vec![crate::rich_text::RichTextRun {
                        text: "x".to_string(),
                        font: None,
                        size: None,
                        bold: true,
                        italic: false,
                        color: None,
                    }],
                )
            }),
        ];
        for (name, edit) in edits {
            let mut wb = rich_value();
            edit(&mut wb).unwrap();
            let row = saved_row(&wb);
            assert!(
                !row.contains(" cm=") && !row.contains(" vm="),
                "{name}: {row}"
            );
        }

        let mut wb = rich_value();
        let style = wb.add_style(&crate::style::Style::default()).unwrap();
        wb.set_cell_style("Sheet1", "A1", style).unwrap();
        let row = saved_row(&wb);
        assert!(row.contains(r#" cm="3" vm="4""#), "{row}");
    }

    #[test]
    fn test_overwrite_cell_value() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "original").unwrap();
        wb.set_cell_value("Sheet1", "A1", "updated").unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("updated".to_string())
        );
    }

    #[test]
    fn test_set_and_get_error_value() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", CellValue::Error("#DIV/0!".to_string()))
            .unwrap();
        let val = wb.get_cell_value("Sheet1", "A1").unwrap();
        assert_eq!(val, CellValue::Error("#DIV/0!".to_string()));
    }

    #[test]
    fn test_set_and_get_date_value() {
        use crate::style::{builtin_num_fmts, NumFmtStyle, Style};

        let mut wb = Workbook::new();
        // Create a date style.
        let style_id = wb
            .add_style(&Style {
                num_fmt: Some(NumFmtStyle::Builtin(builtin_num_fmts::DATE_MDY)),
                ..Style::default()
            })
            .unwrap();

        // Set a date value.
        let date_serial = crate::cell::date_to_serial(jiff::civil::date(2024, 6, 15));
        wb.set_cell_value("Sheet1", "A1", CellValue::Date(date_serial))
            .unwrap();
        wb.set_cell_style("Sheet1", "A1", style_id).unwrap();

        // Get the value back -- it should be Date because the cell has a date style.
        let val = wb.get_cell_value("Sheet1", "A1").unwrap();
        assert_eq!(val, CellValue::Date(date_serial));
    }

    #[test]
    fn test_formula_date_cache_is_iso_date_cell_or_number() {
        use std::io::Read;
        // ISO text for a date-time in years 1..=9999; any other serial is
        // cached as a plain number and reads back as that number. The
        // StreamWriter test writes the same cells.
        for (serial, text) in [
            (2_958_465.5, Some("9999-12-31T12:00:00")),
            (1.0, Some("1900-01-01T00:00:00")),
            (59.5, Some("1900-02-28T12:00:00")),
            // Excel's 1900-02-29, which has no ISO text.
            (60.0, None),
            (60.5, None),
            (60.999_999_999_9, None),
            (61.0, Some("1900-03-01T00:00:00")),
            (2_958_465.999_999_9, None),
            (2_958_466.0, None),
            (2_958_466.75, None),
            (95_051_805.0, None),
            (95_051_806.0, None),
            (0.5, None),
            (0.0, None),
            (-1.0, None),
        ] {
            let mut wb = Workbook::new();
            let value = CellValue::Formula {
                expr: "1".to_string(),
                result: Some(Box::new(CellValue::Date(serial))),
            };
            wb.set_cell_value("Sheet1", "A1", value).unwrap();
            let bytes = wb.save_to_buffer().unwrap();
            let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes.as_slice())).unwrap();
            let mut xml = String::new();
            archive
                .by_name("xl/worksheets/sheet1.xml")
                .unwrap()
                .read_to_string(&mut xml)
                .unwrap();
            let (expected, result) = match text {
                Some(text) => (
                    format!("<c r=\"A1\" t=\"d\"><f>1</f><v>{text}</v></c>"),
                    CellValue::Date(serial),
                ),
                None => (
                    format!("<c r=\"A1\"><f>1</f><v>{serial}</v></c>"),
                    CellValue::Number(serial),
                ),
            };
            assert!(xml.contains(&expected), "{serial}: {xml}");
            let reopened = Workbook::open_from_buffer(&bytes).unwrap();
            assert_eq!(
                reopened.get_cell_value("Sheet1", "A1").unwrap(),
                CellValue::Formula {
                    expr: "1".to_string(),
                    result: Some(Box::new(result)),
                },
                "{serial}"
            );
        }
    }

    #[test]
    fn test_date_value_applies_default_date_style() {
        let mut wb = Workbook::new();
        // Set a date value without an explicit date style.
        let date_serial = crate::cell::date_to_serial(jiff::civil::date(2024, 6, 15));
        wb.set_cell_value("Sheet1", "A1", CellValue::Date(date_serial))
            .unwrap();

        // The write applies the default date style, so it reads back as Date.
        let val = wb.get_cell_value("Sheet1", "A1").unwrap();
        assert_eq!(val, CellValue::Date(date_serial));
    }

    #[test]
    fn test_explicit_iso_date_cell_is_date() {
        let wb = Workbook::new();
        let cell = Cell {
            r: "A1".try_into().unwrap(),
            col: 1,
            t: CellTypeTag::Date,
            v: Some("2024-06-15".to_string()),
            ..Default::default()
        };

        assert_eq!(
            wb.xml_cell_to_value(&cell).unwrap(),
            CellValue::Date(crate::cell::date_to_serial(jiff::civil::date(2024, 6, 15)))
        );
    }

    #[test]
    fn test_explicit_numeric_date_cell_is_date() {
        let wb = Workbook::new();
        let cell = Cell {
            r: "A1".try_into().unwrap(),
            col: 1,
            t: CellTypeTag::Date,
            v: Some("45292.5".to_string()),
            ..Default::default()
        };

        assert_eq!(
            wb.xml_cell_to_value(&cell).unwrap(),
            CellValue::Date(45292.5)
        );
    }

    #[test]
    fn test_formula_with_explicit_date_cache_preserves_date_result() {
        let wb = Workbook::new();
        let cell = Cell {
            r: "A1".try_into().unwrap(),
            col: 1,
            t: CellTypeTag::Date,
            v: Some("2024-06-15".to_string()),
            f: Some(Box::new(CellFormula {
                value: Some("TODAY()".to_string()),
                ..Default::default()
            })),
            ..Default::default()
        };

        assert_eq!(
            wb.xml_cell_to_value(&cell).unwrap(),
            CellValue::Formula {
                expr: "TODAY()".to_string(),
                result: Some(Box::new(CellValue::Date(crate::cell::date_to_serial(
                    jiff::civil::date(2024, 6, 15)
                )))),
            }
        );
    }

    #[test]
    fn test_date_value_roundtrip_through_save() {
        use crate::style::{builtin_num_fmts, NumFmtStyle, Style};

        let mut wb = Workbook::new();
        let style_id = wb
            .add_style(&Style {
                num_fmt: Some(NumFmtStyle::Builtin(builtin_num_fmts::DATETIME)),
                ..Style::default()
            })
            .unwrap();

        let dt = jiff::civil::date(2024, 3, 15).at(14, 30, 0, 0);
        let serial = crate::cell::datetime_to_serial(dt);
        wb.set_cell_value("Sheet1", "A1", CellValue::Date(serial))
            .unwrap();
        wb.set_cell_style("Sheet1", "A1", style_id).unwrap();

        let dir = tempfile::TempDir::new().unwrap();
        let path = dir.path().join("date_test.xlsx");
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let val = wb2.get_cell_value("Sheet1", "A1").unwrap();
        assert_eq!(val, CellValue::Date(serial));
    }

    #[test]
    fn test_set_and_get_formula_value() {
        let mut wb = Workbook::new();
        wb.set_cell_value(
            "Sheet1",
            "A1",
            CellValue::Formula {
                expr: "SUM(B1:B10)".to_string(),
                result: None,
            },
        )
        .unwrap();
        let val = wb.get_cell_value("Sheet1", "A1").unwrap();
        match val {
            CellValue::Formula { expr, .. } => {
                assert_eq!(expr, "SUM(B1:B10)");
            }
            other => panic!("expected Formula, got {:?}", other),
        }
    }

    #[test]
    fn test_formula_cached_results_roundtrip_through_save() {
        let cases = [
            ("A1", CellValue::Number(42.0)),
            ("A2", CellValue::Bool(true)),
            ("A3", CellValue::String("cached".to_string())),
            ("A4", CellValue::Error("#DIV/0!".to_string())),
            ("A5", CellValue::Date(45292.5)),
        ];
        let mut wb = Workbook::new();
        for (cell, result) in &cases {
            wb.set_cell_value(
                "Sheet1",
                cell,
                CellValue::Formula {
                    expr: "1+1".to_string(),
                    result: Some(Box::new(result.clone())),
                },
            )
            .unwrap();
            assert_eq!(
                wb.get_cell_value("Sheet1", cell).unwrap(),
                CellValue::Formula {
                    expr: "1+1".to_string(),
                    result: Some(Box::new(result.clone())),
                }
            );
        }

        let dir = tempfile::TempDir::new().unwrap();
        let path = dir.path().join("formula_cached_results.xlsx");
        wb.save(&path).unwrap();
        let reopened = Workbook::open(&path).unwrap();
        for (cell, result) in &cases {
            assert_eq!(
                reopened.get_cell_value("Sheet1", cell).unwrap(),
                CellValue::Formula {
                    expr: "1+1".to_string(),
                    result: Some(Box::new(result.clone())),
                }
            );
        }
    }

    #[test]
    fn test_set_string_at_max_length() {
        let mut wb = Workbook::new();
        let max_string = "x".repeat(MAX_CELL_CHARS);
        wb.set_cell_value("Sheet1", "A1", max_string.as_str())
            .unwrap();
        let val = wb.get_cell_value("Sheet1", "A1").unwrap();
        assert_eq!(val, CellValue::String(max_string));
    }

    #[test]
    fn test_set_cells_different_rows() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "row1").unwrap();
        wb.set_cell_value("Sheet1", "A3", "row3").unwrap();
        wb.set_cell_value("Sheet1", "A2", "row2").unwrap(); // inserted between

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("row1".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "A2").unwrap(),
            CellValue::String("row2".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "A3").unwrap(),
            CellValue::String("row3".to_string())
        );
    }

    #[test]
    fn test_string_deduplication_in_sst() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "same").unwrap();
        wb.set_cell_value("Sheet1", "A2", "same").unwrap();
        wb.set_cell_value("Sheet1", "A3", "different").unwrap();

        // Both A1 and A2 should point to the same SST index
        assert_eq!(wb.sst_runtime.len(), 2);
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("same".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "A2").unwrap(),
            CellValue::String("same".to_string())
        );
    }

    #[test]
    fn test_add_style_returns_id() {
        use crate::style::{FontStyle, Style};

        let mut wb = Workbook::new();
        let style = Style {
            font: Some(FontStyle {
                bold: true,
                ..FontStyle::default()
            }),
            ..Style::default()
        };
        let id = wb.add_style(&style).unwrap();
        assert!(id > 0);
    }

    #[test]
    fn test_get_cell_style_unstyled_cell_returns_none() {
        let wb = Workbook::new();
        let result = wb.get_cell_style("Sheet1", "A1").unwrap();
        assert!(result.is_none());
    }

    #[test]
    fn test_set_cell_style_on_existing_value() {
        use crate::style::{FontStyle, Style};

        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Hello").unwrap();

        let style = Style {
            font: Some(FontStyle {
                bold: true,
                ..FontStyle::default()
            }),
            ..Style::default()
        };
        let style_id = wb.add_style(&style).unwrap();
        wb.set_cell_style("Sheet1", "A1", style_id).unwrap();

        let retrieved_id = wb.get_cell_style("Sheet1", "A1").unwrap();
        assert_eq!(retrieved_id, Some(style_id));

        // The value should still be there.
        let val = wb.get_cell_value("Sheet1", "A1").unwrap();
        assert_eq!(val, CellValue::String("Hello".to_string()));
    }

    #[test]
    fn test_set_cell_style_on_empty_cell_creates_cell() {
        use crate::style::{FontStyle, Style};

        let mut wb = Workbook::new();
        let style = Style {
            font: Some(FontStyle {
                bold: true,
                ..FontStyle::default()
            }),
            ..Style::default()
        };
        let style_id = wb.add_style(&style).unwrap();

        // Set style on a cell that doesn't exist yet.
        wb.set_cell_style("Sheet1", "B5", style_id).unwrap();

        let retrieved_id = wb.get_cell_style("Sheet1", "B5").unwrap();
        assert_eq!(retrieved_id, Some(style_id));

        // The cell value should be empty.
        let val = wb.get_cell_value("Sheet1", "B5").unwrap();
        assert_eq!(val, CellValue::Empty);
    }

    #[test]
    fn test_set_cell_style_invalid_id() {
        let mut wb = Workbook::new();
        let result = wb.set_cell_style("Sheet1", "A1", 999);
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::StyleNotFound { .. }));
    }

    #[test]
    fn test_set_cell_style_sheet_not_found() {
        let mut wb = Workbook::new();
        let style = crate::style::Style::default();
        let style_id = wb.add_style(&style).unwrap();
        let result = wb.set_cell_style("NoSuchSheet", "A1", style_id);
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_get_cell_style_sheet_not_found() {
        let wb = Workbook::new();
        let result = wb.get_cell_style("NoSuchSheet", "A1");
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_style_roundtrip_save_open() {
        use crate::style::{
            AlignmentStyle, BorderLineStyle, BorderSideStyle, BorderStyle, FillStyle, FontStyle,
            HorizontalAlign, NumFmtStyle, PatternType, Style, StyleColor, VerticalAlign,
        };

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("style_roundtrip.xlsx");

        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Styled").unwrap();

        let style = Style {
            font: Some(FontStyle {
                name: Some("Arial".to_string()),
                size: Some(14.0),
                bold: true,
                italic: true,
                color: Some(StyleColor::Rgb("FFFF0000".to_string())),
                ..FontStyle::default()
            }),
            fill: Some(FillStyle {
                pattern: PatternType::Solid,
                fg_color: Some(StyleColor::Rgb("FFFFFF00".to_string())),
                bg_color: None,
                gradient: None,
            }),
            border: Some(BorderStyle {
                left: Some(BorderSideStyle {
                    style: BorderLineStyle::Thin,
                    color: None,
                }),
                right: Some(BorderSideStyle {
                    style: BorderLineStyle::Thin,
                    color: None,
                }),
                top: Some(BorderSideStyle {
                    style: BorderLineStyle::Thin,
                    color: None,
                }),
                bottom: Some(BorderSideStyle {
                    style: BorderLineStyle::Thin,
                    color: None,
                }),
                diagonal: None,
            }),
            alignment: Some(AlignmentStyle {
                horizontal: Some(HorizontalAlign::Center),
                vertical: Some(VerticalAlign::Center),
                wrap_text: true,
                ..AlignmentStyle::default()
            }),
            num_fmt: Some(NumFmtStyle::Custom("#,##0.00".to_string())),
            protection: None,
        };
        let style_id = wb.add_style(&style).unwrap();
        wb.set_cell_style("Sheet1", "A1", style_id).unwrap();
        wb.save(&path).unwrap();

        // Re-open and verify.
        let wb2 = Workbook::open(&path).unwrap();
        let retrieved_id = wb2.get_cell_style("Sheet1", "A1").unwrap();
        assert_eq!(retrieved_id, Some(style_id));

        // Verify the value is still there.
        let val = wb2.get_cell_value("Sheet1", "A1").unwrap();
        assert_eq!(val, CellValue::String("Styled".to_string()));

        // Reverse-lookup the style to verify components survived the roundtrip.
        let retrieved_style = crate::style::get_style(&wb2.stylesheet, style_id).unwrap();
        assert!(retrieved_style.font.is_some());
        let font = retrieved_style.font.unwrap();
        assert!(font.bold);
        assert!(font.italic);
        assert_eq!(font.name, Some("Arial".to_string()));

        assert!(retrieved_style.fill.is_some());
        let fill = retrieved_style.fill.unwrap();
        assert_eq!(fill.pattern, PatternType::Solid);

        assert!(retrieved_style.alignment.is_some());
        let align = retrieved_style.alignment.unwrap();
        assert_eq!(align.horizontal, Some(HorizontalAlign::Center));
        assert_eq!(align.vertical, Some(VerticalAlign::Center));
        assert!(align.wrap_text);
    }

    #[test]
    fn test_set_and_get_cell_rich_text() {
        use crate::rich_text::RichTextRun;

        let mut wb = Workbook::new();
        let runs = vec![
            RichTextRun {
                text: "Bold".to_string(),
                font: None,
                size: None,
                bold: true,
                italic: false,
                color: None,
            },
            RichTextRun {
                text: " Normal".to_string(),
                font: None,
                size: None,
                bold: false,
                italic: false,
                color: None,
            },
        ];
        wb.set_cell_rich_text("Sheet1", "A1", runs.clone()).unwrap();

        // The cell value should be a shared string whose plain text is "Bold Normal".
        let val = wb.get_cell_value("Sheet1", "A1").unwrap();
        assert_eq!(val.to_string(), "Bold Normal");

        // get_cell_rich_text should return the runs.
        let got = wb.get_cell_rich_text("Sheet1", "A1").unwrap();
        assert!(got.is_some());
        let got_runs = got.unwrap();
        assert_eq!(got_runs.len(), 2);
        assert_eq!(got_runs[0].text, "Bold");
        assert!(got_runs[0].bold);
        assert_eq!(got_runs[1].text, " Normal");
        assert!(!got_runs[1].bold);
    }

    #[test]
    fn test_get_cell_rich_text_returns_none_for_plain() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", CellValue::String("plain".to_string()))
            .unwrap();
        let got = wb.get_cell_rich_text("Sheet1", "A1").unwrap();
        assert!(got.is_none());
    }

    #[test]
    fn test_rich_text_roundtrip_save_open() {
        use crate::rich_text::RichTextRun;

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("rich_text.xlsx");

        // Note: quick-xml's serde deserializer trims leading and trailing
        // whitespace from text content. To avoid false failures, test text
        // values must not rely on boundary whitespace being preserved.
        let mut wb = Workbook::new();
        let runs = vec![
            RichTextRun {
                text: "Hello".to_string(),
                font: Some("Arial".to_string()),
                size: Some(14.0),
                bold: true,
                italic: false,
                color: Some("#FF0000".to_string()),
            },
            RichTextRun {
                text: "World".to_string(),
                font: None,
                size: None,
                bold: false,
                italic: true,
                color: None,
            },
        ];
        wb.set_cell_rich_text("Sheet1", "B2", runs).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let val = wb2.get_cell_value("Sheet1", "B2").unwrap();
        assert_eq!(val.to_string(), "HelloWorld");

        let got = wb2.get_cell_rich_text("Sheet1", "B2").unwrap();
        assert!(got.is_some());
        let got_runs = got.unwrap();
        assert_eq!(got_runs.len(), 2);
        assert_eq!(got_runs[0].text, "Hello");
        assert!(got_runs[0].bold);
        assert_eq!(got_runs[0].font.as_deref(), Some("Arial"));
        assert_eq!(got_runs[0].size, Some(14.0));
        assert_eq!(got_runs[0].color.as_deref(), Some("FFFF0000"));
        assert_eq!(got_runs[1].text, "World");
        assert!(got_runs[1].italic);
        assert!(!got_runs[1].bold);
    }

    #[test]
    fn test_set_cell_formula() {
        let mut wb = Workbook::new();
        wb.set_cell_formula("Sheet1", "A1", "SUM(B1:B10)").unwrap();
        let val = wb.get_cell_value("Sheet1", "A1").unwrap();
        match val {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "SUM(B1:B10)"),
            other => panic!("expected Formula, got {:?}", other),
        }
    }

    #[test]
    fn test_fill_formula_basic() {
        let mut wb = Workbook::new();
        wb.fill_formula("Sheet1", "D2:D5", "SUM(A2:C2)").unwrap();

        // D2 should have the base formula unchanged
        match wb.get_cell_value("Sheet1", "D2").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "SUM(A2:C2)"),
            other => panic!("D2: expected Formula, got {:?}", other),
        }
        // D3 should have row shifted by 1
        match wb.get_cell_value("Sheet1", "D3").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "SUM(A3:C3)"),
            other => panic!("D3: expected Formula, got {:?}", other),
        }
        // D4 should have row shifted by 2
        match wb.get_cell_value("Sheet1", "D4").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "SUM(A4:C4)"),
            other => panic!("D4: expected Formula, got {:?}", other),
        }
        // D5 should have row shifted by 3
        match wb.get_cell_value("Sheet1", "D5").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "SUM(A5:C5)"),
            other => panic!("D5: expected Formula, got {:?}", other),
        }
    }

    #[test]
    fn test_fill_formula_preserves_absolute_refs() {
        let mut wb = Workbook::new();
        wb.fill_formula("Sheet1", "B1:B3", "$A$1*A1").unwrap();

        match wb.get_cell_value("Sheet1", "B1").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "$A$1*A1"),
            other => panic!("B1: expected Formula, got {:?}", other),
        }
        match wb.get_cell_value("Sheet1", "B2").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "$A$1*A2"),
            other => panic!("B2: expected Formula, got {:?}", other),
        }
        match wb.get_cell_value("Sheet1", "B3").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "$A$1*A3"),
            other => panic!("B3: expected Formula, got {:?}", other),
        }
    }

    #[test]
    fn test_fill_formula_single_cell() {
        let mut wb = Workbook::new();
        wb.fill_formula("Sheet1", "A1:A1", "B1+C1").unwrap();
        match wb.get_cell_value("Sheet1", "A1").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "B1+C1"),
            other => panic!("expected Formula, got {:?}", other),
        }
    }

    #[test]
    fn test_fill_formula_invalid_range() {
        let mut wb = Workbook::new();
        assert!(wb.fill_formula("Sheet1", "INVALID", "A1").is_err());
    }

    #[test]
    fn test_fill_formula_multi_column_range_rejected() {
        let mut wb = Workbook::new();
        assert!(wb.fill_formula("Sheet1", "A1:B5", "C1").is_err());
    }

    #[test]
    fn formula_assignment_rejects_input_over_secure_default_without_mutation() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "original").unwrap();
        let formula = "x".repeat(
            crate::formula::FormulaLimits::secure_default().per_formula_input_bytes as usize + 1,
        );

        let error = wb.set_cell_formula("Sheet1", "A1", &formula).unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(
            metadata.operation(),
            crate::ResourceOperation::FormulaMutate
        );
        assert_eq!(metadata.dimension(), crate::ResourceDimension::InputBytes);
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("original".to_string())
        );
    }

    #[test]
    fn formula_assignment_with_limits_preserves_opaque_excel_formula() {
        let mut wb = Workbook::new();
        let formula = "_xlfn.UNSUPPORTED(A1)";
        let limits = crate::formula::FormulaLimits {
            per_formula_input_bytes: formula.len() as u64,
            operation_input_bytes: formula.len() as u64,
            operation_output_bytes: formula.len() as u64,
            ..crate::formula::FormulaLimits::secure_default()
        };

        wb.set_cell_formula_with_limits("Sheet1", "A1", formula, limits)
            .unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::Formula {
                expr: formula.to_string(),
                result: None,
            }
        );
    }

    #[test]
    fn fill_formula_range_limit_is_exact_and_atomic() {
        let exact = crate::formula::FormulaLimits {
            operation_range_cells: 2,
            ..crate::formula::FormulaLimits::secure_default()
        };
        let mut accepted = Workbook::new();
        accepted
            .fill_formula_with_limits("Sheet1", "D1:D2", "A1", exact)
            .unwrap();
        assert!(matches!(
            accepted.get_cell_value("Sheet1", "D2").unwrap(),
            CellValue::Formula { .. }
        ));

        let mut rejected = Workbook::new();
        rejected.set_cell_value("Sheet1", "D1", "first").unwrap();
        rejected.set_cell_value("Sheet1", "D2", "second").unwrap();
        let over = crate::formula::FormulaLimits {
            operation_range_cells: 1,
            ..crate::formula::FormulaLimits::secure_default()
        };
        let error = rejected
            .fill_formula_with_limits("Sheet1", "D1:D2", "A1", over)
            .unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(
            metadata.dimension(),
            crate::ResourceDimension::RangeCellCount
        );
        assert_eq!(
            rejected.get_cell_value("Sheet1", "D1").unwrap(),
            CellValue::String("first".to_string())
        );
        assert_eq!(
            rejected.get_cell_value("Sheet1", "D2").unwrap(),
            CellValue::String("second".to_string())
        );
    }

    #[test]
    fn fill_formula_output_expansion_limit_is_exact_and_atomic() {
        let exact = crate::formula::FormulaLimits {
            operation_output_bytes: 5,
            ..crate::formula::FormulaLimits::secure_default()
        };
        let mut accepted = Workbook::new();
        accepted
            .fill_formula_with_limits("Sheet1", "D1:D2", "A9", exact)
            .unwrap();
        assert_eq!(
            accepted.get_cell_value("Sheet1", "D2").unwrap(),
            CellValue::Formula {
                expr: "A10".to_string(),
                result: None,
            }
        );

        let mut rejected = Workbook::new();
        rejected.set_cell_value("Sheet1", "D1", "first").unwrap();
        rejected.set_cell_value("Sheet1", "D2", "second").unwrap();
        let over = crate::formula::FormulaLimits {
            operation_output_bytes: 4,
            ..crate::formula::FormulaLimits::secure_default()
        };
        let error = rejected
            .fill_formula_with_limits("Sheet1", "D1:D2", "A9", over)
            .unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(metadata.dimension(), crate::ResourceDimension::OutputBytes);
        assert_eq!(
            rejected.get_cell_value("Sheet1", "D1").unwrap(),
            CellValue::String("first".to_string())
        );
        assert_eq!(
            rejected.get_cell_value("Sheet1", "D2").unwrap(),
            CellValue::String("second".to_string())
        );
    }

    #[test]
    fn fill_formula_cumulative_scan_work_fails_before_commit() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "D1", "first").unwrap();
        wb.set_cell_value("Sheet1", "D2", "second").unwrap();
        wb.set_cell_value("Sheet1", "D3", "third").unwrap();
        let limits = crate::formula::FormulaLimits {
            operation_input_bytes: 5,
            ..crate::formula::FormulaLimits::secure_default()
        };

        let error = wb
            .fill_formula_with_limits("Sheet1", "D1:D3", "A1", limits)
            .unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(metadata.dimension(), crate::ResourceDimension::InputBytes);
        assert_eq!(
            wb.get_cell_value("Sheet1", "D1").unwrap(),
            CellValue::String("first".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "D3").unwrap(),
            CellValue::String("third".to_string())
        );
    }

    #[test]
    fn fill_formula_shift_failure_is_atomic() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "D1", "first").unwrap();
        wb.set_cell_value("Sheet1", "D2", "second").unwrap();

        assert!(wb.fill_formula("Sheet1", "D1:D2", "A1048576").is_err());
        assert_eq!(
            wb.get_cell_value("Sheet1", "D1").unwrap(),
            CellValue::String("first".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "D2").unwrap(),
            CellValue::String("second".to_string())
        );
    }

    #[test]
    fn generic_formula_batch_rejects_before_any_mutation() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "original").unwrap();
        let oversized = "x".repeat(
            crate::formula::FormulaLimits::secure_default().per_formula_input_bytes as usize + 1,
        );

        let error = wb
            .set_cell_values(
                "Sheet1",
                vec![
                    (
                        "A1".to_string(),
                        CellValue::Formula {
                            expr: "1+1".to_string(),
                            result: None,
                        },
                    ),
                    (
                        "B1".to_string(),
                        CellValue::Formula {
                            expr: oversized,
                            result: None,
                        },
                    ),
                ],
            )
            .unwrap_err();
        assert!(matches!(error, Error::ResourceLimitExceeded(_)));
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("original".to_string())
        );
        assert_eq!(wb.get_cell_value("Sheet1", "B1").unwrap(), CellValue::Empty);
    }

    #[test]
    fn generic_single_formula_uses_secure_mutation_limits() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "original").unwrap();
        let oversized = "x".repeat(
            crate::formula::FormulaLimits::secure_default().per_formula_input_bytes as usize + 1,
        );

        let error = wb
            .set_cell_value(
                "Sheet1",
                "A1",
                CellValue::Formula {
                    expr: oversized,
                    result: None,
                },
            )
            .unwrap_err();

        assert!(matches!(error, Error::ResourceLimitExceeded(_)));
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("original".to_string())
        );
    }

    #[test]
    fn formula_cached_result_output_budget_is_exact() {
        let values = [
            CellValue::Formula {
                expr: "x".to_string(),
                result: Some(Box::new(CellValue::String("ab".to_string()))),
            },
            CellValue::Formula {
                expr: "y".to_string(),
                result: Some(Box::new(CellValue::Error("#N".to_string()))),
            },
        ];
        let exact = crate::formula::FormulaLimits {
            operation_output_bytes: 6,
            ..crate::formula::FormulaLimits::secure_default()
        };
        for prevalidated in [false, true] {
            validate_mutation_values(
                values.clone().iter_mut(),
                exact,
                crate::trust::Trust::Untrusted,
                prevalidated,
            )
            .unwrap();

            let over = crate::formula::FormulaLimits {
                operation_output_bytes: 5,
                ..exact
            };
            let error = validate_mutation_values(
                values.clone().iter_mut(),
                over,
                crate::trust::Trust::Untrusted,
                prevalidated,
            )
            .unwrap_err();
            let Error::ResourceLimitExceeded(metadata) = error else {
                panic!("expected a structured formula mutation limit error");
            };
            assert_eq!(metadata.operation_code(), "formula_mutate");
            assert_eq!(metadata.dimension_code(), "output_bytes");
            assert_eq!(metadata.limit(), 5);
            assert_eq!(metadata.observed(), 6);
        }
    }

    #[test]
    fn formula_cached_result_length_failure_is_atomic() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "first").unwrap();
        wb.set_cell_value("Sheet1", "B1", "second").unwrap();
        let error = wb
            .set_cell_values(
                "Sheet1",
                vec![
                    (
                        "A1".to_string(),
                        CellValue::Formula {
                            expr: "1+1".to_string(),
                            result: Some(Box::new(CellValue::String("x".repeat(MAX_CELL_CHARS)))),
                        },
                    ),
                    (
                        "B1".to_string(),
                        CellValue::Formula {
                            expr: "2+2".to_string(),
                            result: Some(Box::new(CellValue::Error(
                                "x".repeat(MAX_CELL_CHARS + 1),
                            ))),
                        },
                    ),
                ],
            )
            .unwrap_err();
        assert!(matches!(error, Error::CellValueTooLong { .. }));
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("first".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::String("second".to_string())
        );
    }

    #[test]
    fn sheet_data_formula_budget_failure_is_atomic() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "first").unwrap();
        wb.set_cell_value("Sheet1", "B1", "second").unwrap();
        let oversized = "x".repeat(
            crate::formula::FormulaLimits::secure_default().per_formula_input_bytes as usize + 1,
        );

        let error = wb
            .set_sheet_data(
                "Sheet1",
                vec![vec![
                    CellValue::Formula {
                        expr: "1+1".to_string(),
                        result: None,
                    },
                    CellValue::Formula {
                        expr: oversized,
                        result: None,
                    },
                ]],
                1,
                1,
            )
            .unwrap_err();

        assert!(matches!(error, Error::ResourceLimitExceeded(_)));
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("first".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::String("second".to_string())
        );
    }

    #[test]
    fn test_set_cell_values_batch() {
        let mut wb = Workbook::new();
        wb.set_cell_values(
            "Sheet1",
            vec![
                ("A1".to_string(), CellValue::String("hello".to_string())),
                ("B1".to_string(), CellValue::Number(42.0)),
                ("C1".to_string(), CellValue::Bool(true)),
                ("A2".to_string(), CellValue::String("world".to_string())),
            ],
        )
        .unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("hello".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::Number(42.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "C1").unwrap(),
            CellValue::Bool(true)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "A2").unwrap(),
            CellValue::String("world".to_string())
        );
    }

    #[test]
    fn test_set_cell_values_empty_removes_cell() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "existing").unwrap();
        wb.set_cell_values("Sheet1", vec![("A1".to_string(), CellValue::Empty)])
            .unwrap();
        assert_eq!(wb.get_cell_value("Sheet1", "A1").unwrap(), CellValue::Empty);
    }

    #[test]
    fn test_set_sheet_data_basic() {
        let mut wb = Workbook::new();
        wb.set_sheet_data(
            "Sheet1",
            vec![
                vec![
                    CellValue::String("Name".to_string()),
                    CellValue::String("Age".to_string()),
                ],
                vec![
                    CellValue::String("Alice".to_string()),
                    CellValue::Number(30.0),
                ],
                vec![
                    CellValue::String("Bob".to_string()),
                    CellValue::Number(25.0),
                ],
            ],
            1,
            1,
        )
        .unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("Name".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::String("Age".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "A2").unwrap(),
            CellValue::String("Alice".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B2").unwrap(),
            CellValue::Number(30.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "A3").unwrap(),
            CellValue::String("Bob".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B3").unwrap(),
            CellValue::Number(25.0)
        );
    }

    #[test]
    fn test_set_sheet_data_with_offset() {
        let mut wb = Workbook::new();
        // Start at C3 (col=3, row=3)
        wb.set_sheet_data(
            "Sheet1",
            vec![
                vec![CellValue::Number(1.0), CellValue::Number(2.0)],
                vec![CellValue::Number(3.0), CellValue::Number(4.0)],
            ],
            3,
            3,
        )
        .unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "C3").unwrap(),
            CellValue::Number(1.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "D3").unwrap(),
            CellValue::Number(2.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "C4").unwrap(),
            CellValue::Number(3.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "D4").unwrap(),
            CellValue::Number(4.0)
        );
        // A1 should still be empty
        assert_eq!(wb.get_cell_value("Sheet1", "A1").unwrap(), CellValue::Empty);
    }

    #[test]
    fn test_set_sheet_data_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("batch_roundtrip.xlsx");

        let mut wb = Workbook::new();
        wb.set_sheet_data(
            "Sheet1",
            vec![
                vec![
                    CellValue::String("Header1".to_string()),
                    CellValue::String("Header2".to_string()),
                ],
                vec![CellValue::Number(100.0), CellValue::Bool(true)],
            ],
            1,
            1,
        )
        .unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(
            wb2.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("Header1".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::String("Header2".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Sheet1", "A2").unwrap(),
            CellValue::Number(100.0)
        );
        assert_eq!(
            wb2.get_cell_value("Sheet1", "B2").unwrap(),
            CellValue::Bool(true)
        );
    }

    #[test]
    fn test_set_row_values() {
        let mut wb = Workbook::new();
        wb.set_row_values(
            "Sheet1",
            1,
            1,
            vec![
                CellValue::String("A".to_string()),
                CellValue::String("B".to_string()),
                CellValue::String("C".to_string()),
            ],
        )
        .unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("A".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::String("B".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "C1").unwrap(),
            CellValue::String("C".to_string())
        );
    }

    #[test]
    fn test_set_row_values_with_offset() {
        let mut wb = Workbook::new();
        // Start at column D (col=4)
        wb.set_row_values(
            "Sheet1",
            2,
            4,
            vec![CellValue::Number(10.0), CellValue::Number(20.0)],
        )
        .unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "D2").unwrap(),
            CellValue::Number(10.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "E2").unwrap(),
            CellValue::Number(20.0)
        );
    }

    #[test]
    fn test_set_sheet_data_merges_with_existing() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "existing").unwrap();
        wb.set_sheet_data(
            "Sheet1",
            vec![vec![CellValue::Empty, CellValue::String("new".to_string())]],
            1,
            1,
        )
        .unwrap();

        // A1 was cleared by Empty
        assert_eq!(wb.get_cell_value("Sheet1", "A1").unwrap(), CellValue::Empty);
        // B1 was added
        assert_eq!(
            wb.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::String("new".to_string())
        );
    }

    /// Saves a workbook with a date-styled number cell and a plain-number
    /// cell for reuse across the interpretation round-trip tests below.
    fn write_workbook_with_date_style(path: &std::path::Path) {
        use crate::style::{builtin_num_fmts, NumFmtStyle, Style};
        let mut wb = Workbook::new();
        let date_style = wb
            .add_style(&Style {
                num_fmt: Some(NumFmtStyle::Builtin(builtin_num_fmts::DATE_MDY)),
                ..Style::default()
            })
            .unwrap();
        wb.set_cell_value("Sheet1", "A1", 46127.0_f64).unwrap();
        wb.set_cell_style("Sheet1", "A1", date_style).unwrap();
        wb.set_cell_value("Sheet1", "B1", 42.0_f64).unwrap();
        wb.save(path).unwrap();
    }

    #[test]
    fn test_get_cell_value_num_fmt_default_promotes_date_styled_cells() {
        let dir = tempfile::TempDir::new().unwrap();
        let path = dir.path().join("get_cell_value_default.xlsx");
        write_workbook_with_date_style(&path);

        // Default interpretation is `NumFmt`, so date-styled numeric cells
        // come back as dates while plain numbers stay numbers.
        let wb = Workbook::open(&path).unwrap();
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::Date(46127.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::Number(42.0)
        );
    }

    #[test]
    fn test_get_cell_value_cell_type_keeps_numbers() {
        let dir = tempfile::TempDir::new().unwrap();
        let path = dir.path().join("get_cell_value_cell_type.xlsx");
        write_workbook_with_date_style(&path);

        // Opting into `CellType` makes the reader strictly follow the cell
        // type attribute, so even date-styled number cells stay numbers.
        let wb = Workbook::open_with_options(
            &path,
            &crate::workbook::OpenOptions::new()
                .date_interpretation(crate::workbook::DateInterpretation::CellType),
        )
        .unwrap();
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::Number(46127.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::Number(42.0)
        );
    }

    #[test]
    fn test_get_rows_num_fmt_default_promotes_date_styled_cells() {
        let dir = tempfile::TempDir::new().unwrap();
        let path = dir.path().join("get_rows_default.xlsx");
        write_workbook_with_date_style(&path);

        // `get_rows` now honors the same interpretation option as
        // `get_cell_value` and the streaming reader.
        let wb = Workbook::open(&path).unwrap();
        let rows = wb.get_rows("Sheet1").unwrap();
        assert_eq!(rows.len(), 1);
        let cells = &rows[0].1;
        assert_eq!(cells[0].1, CellValue::Date(46127.0));
        assert_eq!(cells[1].1, CellValue::Number(42.0));
    }

    #[test]
    fn test_get_rows_cell_type_keeps_numbers() {
        let dir = tempfile::TempDir::new().unwrap();
        let path = dir.path().join("get_rows_cell_type.xlsx");
        write_workbook_with_date_style(&path);

        let wb = Workbook::open_with_options(
            &path,
            &crate::workbook::OpenOptions::new()
                .date_interpretation(crate::workbook::DateInterpretation::CellType),
        )
        .unwrap();
        let rows = wb.get_rows("Sheet1").unwrap();
        assert_eq!(rows.len(), 1);
        let cells = &rows[0].1;
        assert_eq!(cells[0].1, CellValue::Number(46127.0));
        assert_eq!(cells[1].1, CellValue::Number(42.0));
    }

    #[test]
    fn test_set_sheet_data_replaces_streamed_backing_on_save() {
        let dir = tempfile::TempDir::new().unwrap();
        let path = dir.path().join("streamed_sheet_data_replacement.xlsx");
        let mut wb = Workbook::new();
        let mut writer = wb.new_stream_writer("Streamed").unwrap();
        writer
            .write_row(1, &[CellValue::String("streamed".to_string())])
            .unwrap();
        wb.apply_stream_writer(writer).unwrap();

        wb.set_sheet_data(
            "Streamed",
            vec![vec![CellValue::String("replacement".to_string())]],
            1,
            1,
        )
        .unwrap();
        wb.save(&path).unwrap();

        let reopened = Workbook::open(&path).unwrap();
        assert_eq!(
            reopened.get_cell_value("Streamed", "A1").unwrap(),
            CellValue::String("replacement".to_string())
        );
    }

    #[test]
    fn get_cell_value_charges_shared_string_before_cloning() {
        let mut workbook = Workbook::new();
        workbook
            .set_cell_value("Sheet1", "A1", "x".repeat(1_024))
            .unwrap();
        let exact = u64::try_from(std::mem::size_of::<CellValue>()).unwrap() + 1_024;
        let limits = crate::traversal::TraversalLimits::new(1, 1, 1, exact).unwrap();

        assert_eq!(
            workbook
                .get_cell_value_with_limits("Sheet1", "A1", limits)
                .unwrap(),
            workbook.get_cell_value("Sheet1", "A1").unwrap()
        );

        let error = workbook
            .get_cell_value_with_limits(
                "Sheet1",
                "A1",
                crate::traversal::TraversalLimits::new(1, 1, 1, exact - 1).unwrap(),
            )
            .unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(
            metadata.dimension(),
            crate::ResourceDimension::RetainedBytes
        );
        assert_eq!(metadata.limit(), exact - 1);
        assert_eq!(metadata.observed(), exact);
    }

    #[test]
    fn shared_formula_followers_resolve_in_cell_row_and_column_reads() {
        use sheetkit_xml::worksheet::{Cell, CellFormula, Row, SheetData};

        let shared = |cell: &str, col: u32, master: Option<&str>, si: u32, cached: &str| Cell {
            r: cell.try_into().unwrap(),
            col,
            v: Some(cached.to_string()),
            f: Some(Box::new(CellFormula {
                t: Some("shared".to_string()),
                reference: master.map(|_| "B1:B2".to_string()),
                si: Some(si),
                value: master.map(str::to_string),
                ..Default::default()
            })),
            ..Default::default()
        };
        let row = |r: u32, cells: Vec<Cell>| Row {
            r,
            cells,
            ..Default::default()
        };
        let mut wb = Workbook::new();
        wb.worksheet_mut("Sheet1").unwrap().sheet_data = SheetData {
            rows: vec![
                row(1, vec![shared("B1", 2, Some("A1*2"), 0, "2")]),
                row(
                    2,
                    vec![shared("B2", 2, None, 0, "4"), shared("C2", 3, None, 9, "5")],
                ),
            ],
        };
        let formula = |expr: &str, cached: f64| CellValue::Formula {
            expr: expr.to_string(),
            result: Some(Box::new(CellValue::Number(cached))),
        };

        assert_eq!(
            wb.get_cell_value("Sheet1", "B1").unwrap(),
            formula("A1*2", 2.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B2").unwrap(),
            formula("A2*2", 4.0)
        );
        // A follower without a master keeps its empty expression.
        assert_eq!(wb.get_cell_value("Sheet1", "C2").unwrap(), formula("", 5.0));

        let rows = wb.get_rows("Sheet1").unwrap();
        assert_eq!(
            rows[1].1,
            vec![(2, formula("A2*2", 4.0)), (3, formula("", 5.0))]
        );
        let cols = wb.get_cols("Sheet1").unwrap();
        assert_eq!(
            cols[0],
            (
                "B".to_string(),
                vec![(1, formula("A1*2", 2.0)), (2, formula("A2*2", 4.0))]
            )
        );
    }

    #[test]
    fn non_finite_numbers_are_rejected_on_every_write_path() {
        for n in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY] {
            let values = [
                CellValue::Number(n),
                CellValue::Date(n),
                CellValue::Formula {
                    expr: "1+1".to_string(),
                    result: Some(Box::new(CellValue::Number(n))),
                },
                CellValue::Formula {
                    expr: "1+1".to_string(),
                    result: Some(Box::new(CellValue::Date(n))),
                },
            ];
            for value in values {
                let mut wb = Workbook::new();
                let error = wb
                    .set_cell_value("Sheet1", "A1", value.clone())
                    .unwrap_err();
                assert!(matches!(error, Error::StreamNonFiniteValue), "{value:?}");
                let error = wb
                    .set_cell_values("Sheet1", vec![("A1".to_string(), value.clone())])
                    .unwrap_err();
                assert!(matches!(error, Error::StreamNonFiniteValue));
                let error = wb
                    .set_sheet_data("Sheet1", vec![vec![value.clone()]], 1, 1)
                    .unwrap_err();
                assert!(matches!(error, Error::StreamNonFiniteValue));
                let error = wb
                    .set_row_values("Sheet1", 1, 1, vec![value.clone()])
                    .unwrap_err();
                assert!(matches!(error, Error::StreamNonFiniteValue));
                assert!(wb.get_rows("Sheet1").unwrap().is_empty());
            }
        }
    }

    #[test]
    fn non_finite_numbers_are_rejected_in_raw_transfer() {
        let buf = crate::raw_transfer_write::cells_to_raw_buffer(&[(
            1,
            vec![(1, CellValue::Number(f64::NAN))],
        )])
        .unwrap();
        let transfer =
            crate::raw_transfer_write::raw_buffer_to_validated_cell_transfer(&buf, 1, 1).unwrap();
        let mut wb = Workbook::new();
        let error = wb
            .set_validated_cell_transfer("Sheet1", transfer)
            .unwrap_err();
        assert!(matches!(error, Error::StreamNonFiniteValue));
        assert!(wb.get_rows("Sheet1").unwrap().is_empty());
    }

    #[test]
    fn non_finite_and_non_positive_font_sizes_are_rejected() {
        let mut wb = Workbook::new();
        for size in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY, 0.0, -1.0] {
            let run = crate::rich_text::RichTextRun {
                text: "a".to_string(),
                font: None,
                size: Some(size),
                bold: false,
                italic: false,
                color: None,
            };
            let error = wb
                .set_cell_rich_text("Sheet1", "A1", vec![run])
                .unwrap_err();
            assert!(matches!(error, Error::InvalidArgument(_)), "{size}");
            let style = crate::style::Style {
                font: Some(crate::style::FontStyle {
                    size: Some(size),
                    ..Default::default()
                }),
                ..Default::default()
            };
            assert!(matches!(
                wb.add_style(&style).unwrap_err(),
                Error::InvalidArgument(_)
            ));
        }
        let style = crate::style::Style {
            font: Some(crate::style::FontStyle {
                size: Some(11.5),
                ..Default::default()
            }),
            ..Default::default()
        };
        assert!(wb.add_style(&style).is_ok());
    }

    #[test]
    fn set_sheet_data_rejects_row_zero_origin_with_empty_rows() {
        let mut wb = Workbook::new();
        let error = wb
            .set_sheet_data("Sheet1", vec![vec![], vec![]], 0, 1)
            .unwrap_err();
        assert!(matches!(error, Error::InvalidCellReference(_)));
        let error = wb
            .set_sheet_data("Sheet1", vec![vec![], vec![]], 1, 0)
            .unwrap_err();
        assert!(matches!(error, Error::InvalidCellReference(_)));
        assert!(wb.get_rows("Sheet1").unwrap().is_empty());

        // A legitimate block of empty rows still saves and reopens.
        wb.set_sheet_data("Sheet1", vec![vec![], vec![]], 1, 1)
            .unwrap();
        let reopened = Workbook::open_from_buffer(&wb.save_to_buffer().unwrap()).unwrap();
        assert_eq!(
            reopened.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::Empty
        );
    }
}

/// Trust wiring of workbook operations, checked with lowered untrusted
/// defaults so that each limit is reachable with small inputs.
#[cfg(test)]
mod shared_formula_write_tests {
    use super::*;

    /// A workbook in which A1 defines a shared formula for A2.
    fn workbook() -> Workbook {
        let mut wb = Workbook::new();
        let ws = wb.worksheet_mut("Sheet1").unwrap();
        for (row, own) in [(1, true), (2, false)] {
            find_or_create_cell(ws, 1, row).unwrap().f = Some(Box::new(CellFormula {
                t: Some("shared".to_string()),
                si: Some(0),
                reference: own.then(|| "A1:A2".to_string()),
                value: own.then(|| "C1+1".to_string()),
                ..Default::default()
            }));
        }
        wb
    }

    #[test]
    fn a_refused_budget_leaves_the_shared_formula_and_the_cell() {
        let mut wb = workbook();
        // Enough for the text that is written, not for `C2+1` of the follower.
        wb.limits.formula.operation_output_bytes = 3;
        let before = wb.worksheet_ref("Sheet1").unwrap().sheet_data.clone();
        type Edit = fn(&mut Workbook) -> Result<()>;
        let edits: [Edit; 5] = [
            |wb| wb.set_cell_value("Sheet1", "A1", CellValue::Empty),
            |wb| wb.set_cell_value("Sheet1", "A1", "text"),
            |wb| {
                let entries = vec![("B9".into(), 1.0.into()), ("A1".into(), CellValue::Empty)];
                wb.set_cell_values("Sheet1", entries)
            },
            |wb| wb.set_sheet_data("Sheet1", vec![vec![1.0.into(), 2.0.into()]], 1, 1),
            |wb| wb.fill_formula("Sheet1", "A1:A1", "1"),
        ];
        wb.sheet_dirty[0] = false;
        for (index, edit) in edits.into_iter().enumerate() {
            let error = edit(&mut wb).unwrap_err();
            assert!(matches!(error, Error::ResourceLimitExceeded(_)), "{error}");
            let ws = wb.worksheet_ref("Sheet1").unwrap();
            assert_eq!(ws.sheet_data, before, "{index}");
            assert!(!wb.is_sheet_dirty(0), "{index}");
        }
        // Replacing the follower needs no other text.
        wb.set_cell_value("Sheet1", "A2", 1.0).unwrap();
    }
}

#[cfg(test)]
mod trust_operation_tests {
    use super::*;
    use crate::trust::test_support::with_untrusted_defaults;
    use crate::trust::Trust;
    use crate::workbook::open_options::OpenOptions;

    const HINT: &str = "; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted";

    /// Saves `wb` and opens the bytes again as untrusted, then raises the
    /// copy to `trust`.
    fn reopened(wb: &Workbook, trust: Trust) -> Workbook {
        let bytes = wb.save_to_buffer().unwrap();
        let mut copy = Workbook::open_from_buffer_with_options(
            &bytes,
            &OpenOptions::new().trust(Trust::Untrusted),
        )
        .unwrap();
        copy.set_trust(trust).unwrap();
        copy
    }

    fn assert_hinted(error: Error) {
        match &error {
            Error::ResourceLimitExceeded(metadata) => assert!(metadata.suggests_trust(), "{error}"),
            other => panic!("expected a resource limit error, got {other}"),
        }
        assert!(error.to_string().ends_with(HINT), "{error}");
    }

    fn lowered_cells(max_cells: u64) -> crate::traversal::TraversalLimits {
        crate::traversal::TraversalLimits::new(
            crate::traversal::DEFAULT_MAX_ROWS,
            crate::traversal::DEFAULT_MAX_COLUMNS,
            max_cells,
            crate::traversal::DEFAULT_MAX_OUTPUT_BYTES,
        )
        .unwrap()
    }

    fn column_of_numbers(count: u32) -> Workbook {
        let mut wb = Workbook::new();
        for row in 1..=count {
            wb.set_cell_value("Sheet1", &format!("A{row}"), f64::from(row))
                .unwrap();
        }
        wb
    }

    fn svg_options() -> crate::render::RenderOptions {
        crate::render::RenderOptions {
            sheet_name: "Sheet1".to_string(),
            ..crate::render::RenderOptions::default()
        }
    }

    #[test]
    fn trusted_traversal_lifts_cell_limit() {
        let base = column_of_numbers(11);
        with_untrusted_defaults(
            |profile| profile.traversal = lowered_cells(10),
            || {
                let untrusted = reopened(&base, Trust::Untrusted);
                assert_eq!(untrusted.default_traversal_limits().max_cells(), 10);
                assert_hinted(untrusted.render_to_svg(&svg_options()).unwrap_err());

                let trusted = reopened(&base, Trust::Trusted);
                assert_eq!(trusted.default_traversal_limits().max_cells(), u64::MAX);
                trusted.render_to_svg(&svg_options()).unwrap();
                assert_eq!(
                    trusted.get_cell_value("Sheet1", "A11").unwrap(),
                    CellValue::Number(11.0)
                );

                assert_eq!(trusted.trust(), Trust::Trusted);
            },
        );
    }

    #[test]
    fn trusted_svg_and_getter_caps_lift() {
        let mut base = column_of_numbers(40);
        let author = "an author name of 32 bytes total".to_string();
        assert_eq!(author.len(), 32);
        for cell in ["B1", "B2"] {
            base.add_comment(
                "Sheet1",
                &CommentConfig {
                    cell: cell.to_string(),
                    author: author.clone(),
                    text: "note".to_string(),
                },
            )
            .unwrap();
        }
        with_untrusted_defaults(
            |profile| {
                profile.svg_output_bytes = 4_096;
                profile.repeated_getter_bytes = 16;
            },
            || {
                let mut untrusted = reopened(&base, Trust::Untrusted);
                assert_hinted(untrusted.render_to_svg(&svg_options()).unwrap_err());
                assert_hinted(untrusted.get_comments("Sheet1").unwrap_err());

                let mut trusted = reopened(&base, Trust::Trusted);
                assert!(trusted.render_to_svg(&svg_options()).unwrap().len() > 4_096);
                assert_eq!(trusted.get_comments("Sheet1").unwrap().len(), 2);
            },
        );
    }

    #[test]
    fn new_workbook_raw_buffer_uses_trusted_limits() {
        let rows: Vec<(u32, Vec<(u32, CellValue)>)> = (1..=11)
            .map(|row| (row, vec![(1, CellValue::Number(f64::from(row)))]))
            .collect();
        let buffer = crate::raw_transfer_write::cells_to_raw_buffer(&rows).unwrap();
        with_untrusted_defaults(
            |profile| profile.traversal = lowered_cells(10),
            || {
                let mut untrusted = reopened(&Workbook::new(), Trust::Untrusted);
                assert_hinted(
                    untrusted
                        .set_sheet_data_buffer("Sheet1", &buffer, "A1")
                        .unwrap_err(),
                );
                assert_eq!(
                    untrusted.get_cell_value("Sheet1", "A1").unwrap(),
                    CellValue::Empty
                );

                let mut trusted = Workbook::new();
                trusted
                    .set_sheet_data_buffer("Sheet1", &buffer, "B2")
                    .unwrap();
                assert_eq!(
                    trusted.get_cell_value("Sheet1", "B12").unwrap(),
                    CellValue::Number(11.0)
                );
            },
        );
    }

    fn vba_project() -> Vec<u8> {
        fn record(output: &mut Vec<u8>, id: u16, data: &[u8]) {
            output.extend_from_slice(&id.to_le_bytes());
            output.extend_from_slice(&u32::try_from(data.len()).unwrap().to_le_bytes());
            output.extend_from_slice(data);
        }
        fn uncompressed(data: &[u8]) -> Vec<u8> {
            let mut output = vec![0x01];
            let header = u16::try_from(data.len() - 1).unwrap();
            output.extend_from_slice(&header.to_le_bytes());
            output.extend_from_slice(data);
            output
        }
        let mut dir = Vec::new();
        record(&mut dir, 0x0003, &1252_u16.to_le_bytes());
        record(&mut dir, 0x0019, b"Module1");
        record(&mut dir, 0x001A, b"Module1");
        record(&mut dir, 0x0031, &0_u32.to_le_bytes());
        record(&mut dir, 0x0021, &[]);
        record(&mut dir, 0x002B, &[]);
        let streams = [
            ("dir", uncompressed(&dir)),
            ("Module1", uncompressed(b"Sub Hello()\r\nEnd Sub\r\n")),
            ("_VBA_PROJECT", vec![0xCC, 0x61]),
        ];
        let mut output = Vec::new();
        let mut compound = cfb::CompoundFile::create(std::io::Cursor::new(&mut output)).unwrap();
        compound.create_storage("/VBA").unwrap();
        for (name, bytes) in &streams {
            let mut stream = compound.create_stream(format!("/VBA/{name}")).unwrap();
            std::io::Write::write_all(&mut stream, bytes).unwrap();
        }
        compound.flush().unwrap();
        drop(compound);
        output
    }

    #[test]
    fn workbook_vba_modules_use_workbook_limits() {
        let project = vba_project();
        with_untrusted_defaults(
            |profile| profile.vba.output_bytes = 4,
            || {
                let mut untrusted = reopened(&Workbook::new(), Trust::Untrusted);
                untrusted.vba_blob = Some(project.clone());
                assert_hinted(untrusted.get_vba_modules().unwrap_err());

                let mut trusted = Workbook::new();
                trusted.vba_blob = Some(project.clone());
                let modules = trusted.get_vba_modules().unwrap().unwrap();
                assert_eq!(modules.modules.len(), 1);
            },
        );

        // Explicit limits above the untrusted ceiling need a trusted workbook.
        let above_ceiling = crate::vba::VbaLimits {
            module_count: crate::vba::VbaLimits::hard_ceiling().module_count + 1,
            ..crate::vba::VbaLimits::default()
        };
        let mut untrusted = reopened(&Workbook::new(), Trust::Untrusted);
        untrusted.vba_blob = Some(project.clone());
        assert!(untrusted
            .get_vba_modules_with_limits(above_ceiling)
            .is_err());
        assert!(untrusted.get_vba_modules().unwrap().is_some());
        let mut trusted = Workbook::new();
        trusted.vba_blob = Some(project);
        assert!(trusted
            .get_vba_modules_with_limits(above_ceiling)
            .unwrap()
            .is_some());
    }

    #[test]
    fn style_scan_cap_lifts_when_trusted() {
        let font = |bold: bool, italic: bool| crate::style::Style {
            font: Some(crate::style::FontStyle {
                bold,
                italic,
                ..crate::style::FontStyle::default()
            }),
            ..crate::style::Style::default()
        };
        let mut base = Workbook::new();
        base.add_style(&font(true, false)).unwrap();
        base.add_style(&font(false, true)).unwrap();
        assert_eq!(base.stylesheet.fonts.fonts.len(), 3);
        with_untrusted_defaults(
            |profile| profile.style_scan_entries = 2,
            || {
                let mut untrusted = reopened(&base, Trust::Untrusted);
                let error = untrusted.add_style(&font(true, true)).unwrap_err();
                assert!(
                    matches!(error, Error::CellStylesExceeded { max: 2 }),
                    "{error}"
                );

                let mut trusted = reopened(&base, Trust::Trusted);
                trusted.add_style(&font(true, true)).unwrap();
                assert_eq!(trusted.stylesheet.fonts.fonts.len(), 4);
            },
        );
    }
}

#[cfg(test)]
mod write_setup_tests {
    use super::*;
    use crate::formula::{FormulaBudget, FormulaLimits};
    use crate::rich_text::RichTextRun;
    use crate::trust::Trust;
    use crate::utils::constants::MAX_CELL_CHARS;
    use crate::workbook::open_options::OpenOptions;

    /// Copies of the single-cell write checks as they were before the
    /// sheet and reference were resolved once per call. The bodies are
    /// unchanged apart from the names they call and the style of a date.
    mod previous {
        use super::super::*;

        pub(super) fn validate_formula_values_for_mutation<'a>(
            values: impl IntoIterator<Item = &'a CellValue>,
            limits: crate::formula::FormulaLimits,
            trust: crate::trust::Trust,
        ) -> Result<()> {
            let budget = crate::formula::FormulaBudget::for_mutation_with_trust(limits, trust)?;
            for value in values {
                validate_finite_cell_value(value)?;
                if let CellValue::Formula { expr, result } = value {
                    budget.charge_mutation_cells(1)?;
                    let input_bytes = u64::try_from(expr.len()).unwrap_or(u64::MAX);
                    let cached_output_bytes = result
                        .as_deref()
                        .map(formula_cached_result_output_len)
                        .transpose()?
                        .unwrap_or(0);
                    budget.charge_mutation_input(input_bytes)?;
                    budget
                        .charge_mutation_output(input_bytes.saturating_add(cached_output_bytes))?;
                }
            }
            Ok(())
        }

        impl Workbook {
            pub(super) fn previous_set_cell_value(
                &mut self,
                sheet: &str,
                cell: &str,
                value: impl Into<CellValue>,
            ) -> Result<()> {
                let value = value.into();
                self.sheet_index(sheet)?;
                cell_name_to_coordinates(cell)?;
                validate_formula_values_for_mutation(
                    std::iter::once(&value),
                    self.default_formula_limits(),
                    self.trust(),
                )?;
                self.previous_set_cell_value_prevalidated(sheet, cell, value)
            }

            fn previous_set_cell_value_prevalidated(
                &mut self,
                sheet: &str,
                cell: &str,
                value: CellValue,
            ) -> Result<()> {
                let date_style = if matches!(value, CellValue::Date(_)) {
                    let style = self.get_cell_style(sheet, cell)?;
                    Some(crate::style::date_style_for(&mut self.stylesheet, style)?)
                } else {
                    None
                };

                // Validate string length and error tokens.
                validate_stored_string(&value)?;

                let sheet_idx = self.sheet_index(sheet)?;
                self.reject_streamed_mutation(sheet_idx)?;
                self.ensure_hydrated(sheet_idx)?;
                self.mark_sheet_dirty(sheet_idx);

                let (col, row_num) = cell_name_to_coordinates(cell)?;
                let cell_ref = crate::utils::cell_ref::compact_cell_ref(col, row_num)?;

                let ws = self.worksheets[sheet_idx].1.get_mut().unwrap();

                // Find or create the row via binary search (rows are sorted by row number).
                let row_idx = match ws.sheet_data.rows.binary_search_by_key(&row_num, |r| r.r) {
                    Ok(idx) => idx,
                    Err(idx) => {
                        ws.sheet_data.rows.insert(idx, new_row(row_num));
                        idx
                    }
                };

                let row = &mut ws.sheet_data.rows[row_idx];

                // Handle Empty: remove the cell if present.
                if value == CellValue::Empty {
                    if let Ok(idx) = row.cells.binary_search_by_key(&col, |c| c.col) {
                        row.cells.remove(idx);
                    }
                    return Ok(());
                }

                // Find or create the cell via binary search on cached column number.
                let cell_idx = match row.cells.binary_search_by_key(&col, |c| c.col) {
                    Ok(idx) => idx,
                    Err(insert_pos) => {
                        row.cells.insert(
                            insert_pos,
                            Cell {
                                r: cell_ref,
                                col,
                                ..Default::default()
                            },
                        );
                        insert_pos
                    }
                };

                let xml_cell = &mut row.cells[cell_idx];
                value_to_xml_cell(&mut self.sst_runtime, xml_cell, value, DateSystem::V1900);
                if let Some(style_id) = date_style {
                    xml_cell.s = Some(style_id);
                }

                Ok(())
            }
        }
    }

    fn run(text: &str, size: Option<f64>) -> RichTextRun {
        RichTextRun {
            text: text.to_string(),
            font: None,
            size,
            bold: false,
            italic: false,
            color: None,
        }
    }

    fn formula(expr: String, result: Option<CellValue>) -> CellValue {
        CellValue::Formula {
            expr,
            result: result.map(Box::new),
        }
    }

    /// Values covering every check on the single-cell write path.
    fn values() -> Vec<CellValue> {
        let long = "x".repeat(MAX_CELL_CHARS + 1);
        let long_formula = "1+".repeat(40_000) + "1";
        vec![
            CellValue::Number(1.5),
            CellValue::Number(f64::NAN),
            CellValue::Number(f64::NEG_INFINITY),
            CellValue::Date(45_000.25),
            CellValue::Date(f64::INFINITY),
            CellValue::Bool(true),
            CellValue::String("text".to_string()),
            CellValue::String(long.clone()),
            CellValue::Error("#N/A".to_string()),
            CellValue::Error("#BOGUS".to_string()),
            CellValue::Empty,
            formula("SUM(A1:A2)".to_string(), None),
            formula(long_formula, None),
            formula("1".to_string(), Some(CellValue::Number(f64::NAN))),
            formula("1".to_string(), Some(CellValue::Date(45_000.0))),
            formula("1".to_string(), Some(CellValue::String(long.clone()))),
            formula(
                "1".to_string(),
                Some(CellValue::Error("#BOGUS".to_string())),
            ),
            formula(
                "1".to_string(),
                Some(CellValue::Error("#DIV/0!".to_string())),
            ),
            CellValue::RichString(vec![run("rich", Some(11.0))]),
            CellValue::RichString(vec![run("rich", Some(f64::NAN))]),
            CellValue::RichString(vec![run(&long, None)]),
        ]
    }

    const SHEETS: [&str; 3] = ["Sheet1", "Missing", "Streamed"];
    const CELLS: [&str; 11] = [
        "A1", "C3", "B2", "A0", "XFE1", "a1", "$A$1", "", "1A", "A1048577", "\u{c4}1",
    ];

    /// A workbook with a styled cell, a date cell and a streamed sheet, as
    /// created (trusted) or reopened (untrusted, sheets hydrated lazily).
    fn workbook(trust: Trust) -> Workbook {
        let mut wb = Workbook::new();
        let style = wb
            .add_style(&crate::style::Style {
                font: Some(crate::style::FontStyle {
                    bold: true,
                    ..Default::default()
                }),
                ..Default::default()
            })
            .unwrap();
        wb.set_cell_value("Sheet1", "A1", 7.0).unwrap();
        wb.set_cell_style("Sheet1", "A1", style).unwrap();
        wb.set_cell_value("Sheet1", "B2", CellValue::Date(44_000.0))
            .unwrap();
        if trust == Trust::Untrusted {
            let bytes = wb.save_to_buffer().unwrap();
            wb = Workbook::open_from_buffer_with_options(
                &bytes,
                &OpenOptions::new().trust(Trust::Untrusted),
            )
            .unwrap();
        }
        let mut writer = wb.new_stream_writer("Streamed").unwrap();
        writer
            .write_row(1, &[CellValue::String("streamed".to_string())])
            .unwrap();
        wb.apply_stream_writer(writer).unwrap();
        assert_eq!(wb.trust(), trust);
        wb
    }

    fn state(wb: &Workbook) -> String {
        let mut out = format!("{:?}", wb.get_rows("Sheet1").unwrap());
        for cell in ["A1", "B2", "C3"] {
            out.push_str(&format!(
                "|{:?}",
                wb.get_cell_style("Sheet1", cell).unwrap()
            ));
        }
        out.push_str(&format!("|{:?}", wb.stylesheet.cell_xfs));
        out
    }

    #[test]
    fn single_cell_writes_match_the_previous_checks() {
        for trust in [Trust::Trusted, Trust::Untrusted] {
            let mut previous = workbook(trust);
            let mut current = workbook(trust);
            let mut failures = 0;
            for sheet in SHEETS {
                for cell in CELLS {
                    for value in values() {
                        let expected = previous.previous_set_cell_value(sheet, cell, value.clone());
                        let actual = current.set_cell_value(sheet, cell, value.clone());
                        assert_eq!(
                            format!("{actual:?}"),
                            format!("{expected:?}"),
                            "{trust:?} {sheet} {cell:?} {value:?}"
                        );
                        if actual.is_err() {
                            failures += 1;
                        }
                        assert_eq!(state(&current), state(&previous), "{sheet} {cell:?}");
                    }
                }
            }
            // Most combinations fail; some succeed on each sheet.
            assert!(failures > 0);
            assert!(failures < SHEETS.len() * CELLS.len() * values().len());
            assert_eq!(
                current.save_to_buffer().unwrap(),
                previous.save_to_buffer().unwrap()
            );
        }
    }

    #[test]
    fn mutation_value_checks_match_the_previous_validator() {
        let values = values();
        let invalid = [
            FormulaLimits {
                per_formula_nesting_depth: FormulaBudget::HARD_PER_FORMULA_NESTING_DEPTH + 1,
                ..FormulaLimits::secure_default()
            },
            FormulaLimits {
                per_formula_tokens: FormulaBudget::HARD_PER_FORMULA_TOKENS + 1,
                ..FormulaLimits::secure_default()
            },
        ];
        let valid = [
            FormulaLimits::secure_default(),
            FormulaLimits::for_trust(Trust::Trusted),
            FormulaLimits {
                operation_output_bytes: 30,
                ..FormulaLimits::secure_default()
            },
            FormulaLimits {
                operation_input_bytes: 12,
                ..FormulaLimits::secure_default()
            },
            FormulaLimits {
                per_formula_input_bytes: 1,
                ..FormulaLimits::secure_default()
            },
        ];
        // Every prefix and every single value, so cumulative charges and
        // the first failing value are both covered.
        let mut sequences: Vec<&[CellValue]> = (0..=values.len()).map(|n| &values[..n]).collect();
        sequences.extend(values.chunks(1));
        for trust in [Trust::Untrusted, Trust::Trusted] {
            for limits in valid.iter().chain(&invalid) {
                let validated = FormulaBudget::for_mutation_with_trust(*limits, trust).is_ok();
                for sequence in &sequences {
                    let expected = format!(
                        "{:?}",
                        previous::validate_formula_values_for_mutation(
                            sequence.iter(),
                            *limits,
                            trust
                        )
                    );
                    let checked = validate_mutation_values(
                        sequence.to_vec().iter_mut(),
                        *limits,
                        trust,
                        false,
                    );
                    assert_eq!(format!("{checked:?}"), expected, "{trust:?} {limits:?}");
                    if validated {
                        let prevalidated = validate_mutation_values(
                            sequence.to_vec().iter_mut(),
                            *limits,
                            trust,
                            true,
                        );
                        assert_eq!(format!("{prevalidated:?}"), expected);
                    }
                }
            }
        }
    }

    #[test]
    fn profile_formula_limits_are_valid_for_their_trust() {
        let created = Workbook::new();
        let opened = workbook(Trust::Untrusted);
        let mut raised = workbook(Trust::Untrusted);
        raised.set_trust(Trust::Trusted).unwrap();
        for wb in [&created, &opened, &raised] {
            let limits = wb.limits();
            FormulaBudget::for_mutation_with_trust(limits.formula, limits.trust).unwrap();
        }
        assert_eq!(raised.limits().formula, created.limits().formula);
    }

    #[test]
    fn set_cell_value_errors_keep_their_order() {
        let mut wb = Workbook::new();
        let error = wb.set_cell_value("Missing", "A0", f64::NAN).unwrap_err();
        assert!(matches!(error, Error::SheetNotFound { .. }), "{error}");
        let error = wb.set_cell_value("Sheet1", "A0", f64::NAN).unwrap_err();
        assert!(matches!(error, Error::InvalidCellReference(_)), "{error}");
        let error = wb.set_cell_value("Sheet1", "A1", f64::NAN).unwrap_err();
        assert!(matches!(error, Error::StreamNonFiniteValue), "{error}");
        let over = "1"
            .repeat(FormulaLimits::for_trust(Trust::Trusted).per_formula_input_bytes as usize + 1);
        let error = wb
            .set_cell_value("Sheet1", "A1", formula(over, None))
            .unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = &error else {
            panic!("expected a formula input error, got {error}");
        };
        assert_eq!(metadata.operation_code(), "formula_mutate");
        assert_eq!(metadata.dimension_code(), "input_bytes");
        // The cached result length is checked before the formula size.
        let error = wb
            .set_cell_value(
                "Sheet1",
                "A1",
                formula(
                    "1".repeat(40_000),
                    Some(CellValue::String("x".repeat(MAX_CELL_CHARS + 1))),
                ),
            )
            .unwrap_err();
        assert!(matches!(error, Error::CellValueTooLong { .. }), "{error}");
        assert!(wb.get_rows("Sheet1").unwrap().is_empty());
    }

    #[test]
    fn explicit_formula_limits_are_validated_without_formulas() {
        let too_deep = FormulaLimits {
            per_formula_nesting_depth: FormulaBudget::HARD_PER_FORMULA_NESTING_DEPTH + 1,
            ..FormulaLimits::for_trust(Trust::Trusted)
        };
        let too_many_tokens = FormulaLimits {
            per_formula_tokens: FormulaBudget::HARD_PER_FORMULA_TOKENS + 1,
            ..FormulaLimits::secure_default()
        };
        for (trust, invalid) in [
            (Trust::Trusted, too_deep),
            (Trust::Untrusted, too_deep),
            (Trust::Untrusted, too_many_tokens),
        ] {
            let expected = FormulaBudget::for_mutation_with_trust(invalid, trust)
                .unwrap_err()
                .to_string();
            let numbers = [CellValue::Number(1.0), CellValue::Number(2.0)];
            let error = validate_mutation_values(numbers.clone().iter_mut(), invalid, trust, false)
                .unwrap_err();
            assert_eq!(error.to_string(), expected);

            let mut wb = workbook(trust);
            let before = state(&wb);
            let error = wb
                .set_cell_formula_with_limits("Sheet1", "C3", "1", invalid)
                .unwrap_err();
            assert_eq!(error.to_string(), expected);
            let error = wb
                .fill_formula_with_limits("Sheet1", "C3:C5", "1", invalid)
                .unwrap_err();
            assert_eq!(error.to_string(), expected);
            assert_eq!(state(&wb), before);
        }
    }

    #[test]
    fn fill_formula_writes_each_row_of_its_column() {
        let mut wb = Workbook::new();
        wb.fill_formula("Sheet1", "XFD1048574:XFD1048576", "A1+1")
            .unwrap();
        for (row, expr) in [
            (1_048_574, "A1+1"),
            (1_048_575, "A2+1"),
            (1_048_576, "A3+1"),
        ] {
            assert_eq!(
                wb.get_cell_value("Sheet1", &format!("XFD{row}")).unwrap(),
                formula(expr.to_string(), None)
            );
        }
    }
}
