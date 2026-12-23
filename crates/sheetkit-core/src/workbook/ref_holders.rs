//! One walk over everything in a workbook that names cells.
//!
//! A reference holder is any place that stores the address of a cell or range:
//! formulas, merged ranges, validations, notes, drawing anchors, and so on.
//! Operations that change addresses implement [`RefVisitor`] and run
//! [`Workbook::visit_reference_holders`] twice, first with [`Pass::Check`] and
//! then with [`Pass::Apply`]. Both passes run the same code, so an error can only
//! come from the first one, which changes nothing.
//!
//! A walk over sheet names, see [`Workbook::check_sheet_names`], asks about every
//! place that can name a sheet instead of the places that name cells of one.
//!
//! Pivot tables and their caches are not visited. The chart references that
//! [`raw_chart`](super::raw_chart) does not read are not visited either.

mod controls;
mod fragments;
mod names;
mod qualifiers;

use sheetkit_xml::chart::{CategoryRef, SeriesText, ValueRef};
use sheetkit_xml::raw::{XmlFragment, XmlFragmentChild};
use sheetkit_xml::table::TableXml;
use sheetkit_xml::worksheet::{CfVo, RowBreaks};

use super::drawing_doc::DrawingIndex;
use super::*;
pub(super) use controls::attribute_values;
pub(super) use qualifiers::SheetNameEdit;

use crate::utils::cell_ref::{column_number_to_name, coordinates_to_cell_name};
use crate::utils::constants::MAX_ROWS;

/// What the text of a [`RefSite`] looks like.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RefKind {
    /// One cell, such as `B2`.
    Cell,
    /// One cell or range, such as `B2:C9` or `3:3`.
    Range,
    /// Cells and ranges separated by spaces.
    Sqref,
    /// Formula text, whose references can name a sheet.
    Formula,
    /// The bare name of a sheet. Only a walk over sheet names asks about it.
    SheetName,
}

/// Where the text of a [`RefSite`] comes from.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Holder {
    CellFormula,
    SharedFormulaRange,
    ArrayRange,
    /// An input cell of a data table.
    DataTableInput,
    MergeCell,
    Dimension,
    AutoFilter,
    /// The whole column that a filter criterion belongs to.
    FilterColumn,
    /// The range or key of a sort state.
    FilterSort,
    ConditionalFormat,
    ConditionalFormula,
    DataValidation,
    DataValidationFormula,
    Hyperlink,
    /// The target of an internal hyperlink.
    HyperlinkLocation,
    Selection,
    /// The first visible cell of a sheet view or of one of its panes.
    ViewTopLeft,
    /// The whole row or column that follows a page break.
    PageBreak,
    DefinedName,
    PrintArea,
    /// The rows and columns that every printed page repeats.
    PrintTitles,
    TableRef,
    /// The whole header or totals row of a table.
    TableRow,
    /// The whole column of a table column.
    TableColumn,
    TableFormula,
    Sparkline,
    /// Validations and conditional formats of the `x14` extensions, and
    /// everything else that an extension stores in the same way.
    ExtDataValidation,
    ExtConditionalFormat,
    Extension,
    /// Ranges of elements that SheetKit does not model, such as protected
    /// ranges.
    OpaqueSqref,
    /// Cells of elements that SheetKit does not model, such as cell watches.
    OpaqueCell,
    /// A source range of a data consolidation.
    ConsolidationSource,
    /// The cell of a note or of a threaded comment.
    Comment,
    /// A corner of a form control or embedded object.
    ControlAnchor,
    /// The linked cell or list range of a form control.
    ControlLink,
    /// A corner of a drawing object.
    DrawingAnchor,
    ChartFormula,
    /// The source sheet of a pivot cache.
    PivotSource,
}

/// One text that names cells.
#[derive(Debug)]
pub(crate) struct RefSite<'a> {
    pub(crate) holder: Holder,
    pub(crate) kind: RefKind,
    /// Sheet whose grid a reference without a sheet name belongs to; `None`
    /// when it belongs to none, as in a workbook-wide defined name.
    pub(crate) owner_sheet: Option<usize>,
    pub(crate) text: &'a str,
}

/// What a [`RefVisitor`] wants to happen to a [`RefSite`].
#[derive(Debug, PartialEq, Eq)]
pub(crate) enum SiteOutcome {
    Keep,
    Replace(String),
    /// The cells are gone. The walk removes the element that names them, or
    /// marks it as deleted where the file format has a mark for that. A formula
    /// and a corner of an object stay as they are.
    RemoveHolder,
}

/// Decides about every reference of a walk.
pub(crate) trait RefVisitor {
    /// Decides about one text. An error ends the walk. The answer must depend
    /// on `site` alone, because each site is visited once per pass.
    fn site(&mut self, site: RefSite<'_>) -> Result<SiteOutcome>;
}

/// The two runs of a walk.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Pass {
    /// Asks the visitor and discards its answers.
    Check,
    /// Asks the visitor and carries out its answers.
    Apply,
}

/// The first and last column and row of a cell or range without whole rows or
/// columns.
struct CellRange {
    first_col: u32,
    first_row: u32,
    last_col: u32,
    last_row: u32,
}

impl CellRange {
    fn parse(reference: &str) -> Option<Self> {
        let (start, end) = reference.split_once(':').unwrap_or((reference, reference));
        let start = cell_name_to_coordinates(start).ok()?;
        let end = cell_name_to_coordinates(end).ok()?;
        Some(Self {
            first_col: start.0.min(end.0),
            first_row: start.1.min(end.1),
            last_col: start.0.max(end.0),
            last_row: start.1.max(end.1),
        })
    }

    fn rows(&self) -> u32 {
        self.last_row - self.first_row + 1
    }
}

/// The reference to a whole row; `None` for a number outside the grid.
fn row_band(row: u32) -> Option<String> {
    (1..=MAX_ROWS)
        .contains(&row)
        .then(|| format!("{row}:{row}"))
}

/// The reference to a whole column; `None` for a number outside the grid.
fn column_band(col: u32) -> Option<String> {
    let name = column_number_to_name(col).ok()?;
    Some(format!("{name}:{name}"))
}

/// The number of the row or column that a band refers to.
fn band_number(band: &str) -> Option<u32> {
    let name = band.split(':').next()?;
    name.parse()
        .ok()
        .or_else(|| column_name_to_number(name).ok())
}

/// The state of one walk.
struct Walk<'v> {
    visitor: &'v mut dyn RefVisitor,
    pass: Pass,
    /// The sheet whose cells the walk is about; `None` in a walk over sheet
    /// names.
    target: Option<usize>,
    sheet_names: Vec<String>,
    /// Whether the visitor wanted a change since the flag was last cleared.
    changed: bool,
}

impl Walk<'_> {
    fn applies(&self) -> bool {
        self.pass == Pass::Apply
    }

    /// Clear [`Self::changed`] and return whether something was changed.
    fn take_change(&mut self) -> bool {
        std::mem::take(&mut self.changed) && self.applies()
    }

    /// Whether `owner` is the target sheet.
    fn is_target(&self, owner: Option<usize>) -> bool {
        owner.is_some() && owner == self.target
    }

    /// Ask the visitor about `text`, unless it cannot refer to the target sheet,
    /// or name a sheet in a walk over sheet names.
    fn ask(
        &mut self,
        holder: Holder,
        kind: RefKind,
        owner_sheet: Option<usize>,
        text: &str,
    ) -> Result<SiteOutcome> {
        let can_name_a_sheet = match kind {
            RefKind::Formula => text.contains('!'),
            RefKind::SheetName => self.target.is_none(),
            RefKind::Cell | RefKind::Range | RefKind::Sqref => false,
        };
        if !self.is_target(owner_sheet) && !can_name_a_sheet {
            return Ok(SiteOutcome::Keep);
        }
        let outcome = self.visitor.site(RefSite {
            holder,
            kind,
            owner_sheet,
            text,
        })?;
        self.changed |= outcome != SiteOutcome::Keep;
        Ok(outcome)
    }

    /// Visit `text` in place. Returns whether its cells still exist.
    fn visit(
        &mut self,
        holder: Holder,
        kind: RefKind,
        owner_sheet: Option<usize>,
        text: &mut String,
    ) -> Result<bool> {
        match self.ask(holder, kind, owner_sheet, text)? {
            SiteOutcome::Keep => {}
            SiteOutcome::Replace(new) => {
                if self.applies() {
                    *text = new;
                }
            }
            SiteOutcome::RemoveHolder => return Ok(false),
        }
        Ok(true)
    }

    /// Visit each of `items` and remove those for which `visit` returns `false`.
    /// Returns whether any was removed.
    fn retain<T>(
        &mut self,
        items: &mut Vec<T>,
        mut visit: impl FnMut(&mut Self, &mut T) -> Result<bool>,
    ) -> Result<bool> {
        let before = items.len();
        let mut failure = None;
        items.retain_mut(|item| {
            if failure.is_some() {
                return true;
            }
            match visit(self, item) {
                Ok(keep) => keep || !self.applies(),
                Err(error) => {
                    failure = Some(error);
                    true
                }
            }
        });
        match failure {
            Some(error) => Err(error),
            None => Ok(items.len() != before),
        }
    }

    /// Visit one corner of an object, given as zero-based row and column. One
    /// outside the grid stays where it is.
    fn corner(&mut self, holder: Holder, owner: usize, row: u32, col: u32) -> Result<(u32, u32)> {
        let name = coordinates_to_cell_name(col.saturating_add(1), row.saturating_add(1));
        let Ok(name) = name else {
            return Ok((row, col));
        };
        match self.ask(holder, RefKind::Cell, Some(owner), &name)? {
            SiteOutcome::Replace(moved) => {
                let (col, row) = cell_name_to_coordinates(&moved)?;
                Ok((row - 1, col - 1))
            }
            SiteOutcome::Keep | SiteOutcome::RemoveHolder => Ok((row, col)),
        }
    }

    /// Visit the holders in the worksheet part of sheet `owner`, except form
    /// controls. Formula cells are visited only with `scan_cells`. The
    /// relationship ids of removed hyperlinks are added to `removed_links`.
    fn worksheet(
        &mut self,
        ws: &mut WorksheetXml,
        owner: usize,
        scan_cells: bool,
        removed_links: &mut Vec<String>,
    ) -> Result<()> {
        let own = Some(owner);
        if scan_cells {
            for cell in ws.sheet_data.rows.iter_mut().flat_map(|row| &mut row.cells) {
                if let Some(formula) = &mut cell.f {
                    self.cell_formula(formula, own)?;
                }
            }
        }
        if self.is_target(own) {
            self.sheet_ranges(ws, own)?;
        }

        self.retain(&mut ws.conditional_formatting, |walk, formatting| {
            let sqref = &mut formatting.sqref;
            if !walk.visit(Holder::ConditionalFormat, RefKind::Sqref, own, sqref)? {
                return Ok(false);
            }
            for rule in &mut formatting.cf_rules {
                let thresholds = rule_thresholds(rule);
                for formula in thresholds.filter_map(|value| value.val.as_mut()) {
                    walk.visit(Holder::ConditionalFormula, RefKind::Formula, own, formula)?;
                }
                for formula in &mut rule.formulas {
                    walk.visit(Holder::ConditionalFormula, RefKind::Formula, own, formula)?;
                }
            }
            Ok(true)
        })?;

        if let Some(validations) = &mut ws.data_validations {
            let removed = self.retain(&mut validations.data_validations, |walk, validation| {
                let sqref = &mut validation.sqref;
                if !walk.visit(Holder::DataValidation, RefKind::Sqref, own, sqref)? {
                    return Ok(false);
                }
                let formulas = [&mut validation.formula1, &mut validation.formula2];
                for formula in formulas.into_iter().flatten() {
                    let holder = Holder::DataValidationFormula;
                    walk.visit(holder, RefKind::Formula, own, formula)?;
                }
                Ok(true)
            })?;
            if removed {
                let left = validations.data_validations.len();
                validations.count = validations.count.map(|_| left as u32);
                if left == 0 {
                    ws.data_validations = None;
                }
            }
        }

        if let Some(links) = &mut ws.hyperlinks {
            let removed = self.retain(&mut links.hyperlinks, |walk, link| {
                if !walk.visit(Holder::Hyperlink, RefKind::Range, own, &mut link.reference)? {
                    removed_links.extend(link.r_id.clone());
                    return Ok(false);
                }
                // With a relationship, the location is a place in its target.
                let location = link.location.as_mut().filter(|_| link.r_id.is_none());
                if let Some(location) = location {
                    walk.visit(Holder::HyperlinkLocation, RefKind::Formula, own, location)?;
                }
                Ok(true)
            })?;
            let kept: HashSet<&str> = links
                .hyperlinks
                .iter()
                .filter_map(|link| link.r_id.as_deref())
                .collect();
            removed_links.retain(|id| !kept.contains(id.as_str()));
            if removed && links.hyperlinks.is_empty() {
                ws.hyperlinks = None;
            }
        }

        self.retain(&mut ws.opaque, |walk, child| {
            walk.opaque(&mut child.fragment, own)
        })?;
        self.retain(&mut ws.ext_lst, |walk, extension| {
            walk.extension(extension, own)
        })?;
        Ok(())
    }

    fn cell_formula(&mut self, formula: &mut CellFormula, own: Option<usize>) -> Result<()> {
        if let Some(text) = &mut formula.value {
            self.visit(Holder::CellFormula, RefKind::Formula, own, text)?;
        }
        if !self.is_target(own) {
            return Ok(());
        }
        if let Some(range) = &mut formula.reference {
            let holder = match formula.t.as_deref() {
                Some("shared") => Holder::SharedFormulaRange,
                _ => Holder::ArrayRange,
            };
            // A range whose cells are gone went with the cell of the formula.
            self.visit(holder, RefKind::Range, own, range)?;
        }
        for (input, is_deleted) in [
            (&mut formula.r1, &mut formula.del1),
            (&mut formula.r2, &mut formula.del2),
        ] {
            let Some(input) = input.as_deref_mut().filter(|_| *is_deleted != Some(true)) else {
                continue;
            };
            let is_left = self.visit(Holder::DataTableInput, RefKind::Cell, own, input)?;
            if !is_left && self.applies() {
                *is_deleted = Some(true);
            }
        }
        Ok(())
    }

    /// Visit the holders of the target sheet that only name its own cells.
    fn sheet_ranges(&mut self, ws: &mut WorksheetXml, own: Option<usize>) -> Result<()> {
        if let Some(merges) = &mut ws.merge_cells {
            let removed = self.retain(&mut merges.merge_cells, |walk, merge| {
                let range = &mut merge.reference;
                walk.visit(Holder::MergeCell, RefKind::Range, own, range)
            })?;
            merges.cached_coords.clear();
            if removed {
                merges.count = merges.count.map(|_| merges.merge_cells.len() as u32);
                if merges.merge_cells.is_empty() {
                    ws.merge_cells = None;
                }
            }
        }
        if let Some(dimension) = &mut ws.dimension {
            let range = &mut dimension.reference;
            let is_left = self.visit(Holder::Dimension, RefKind::Range, own, range)?;
            if !is_left && self.applies() {
                ws.dimension = None;
            }
        }
        if let Some(filter) = &mut ws.auto_filter {
            let is_left = self.auto_filter(&mut filter.reference, &mut filter.children, own)?;
            if !is_left && self.applies() {
                ws.auto_filter = None;
            }
        }
        for view in ws
            .sheet_views
            .iter_mut()
            .flat_map(|views| &mut views.sheet_views)
        {
            let pane = view.pane.as_mut();
            let pane = pane.and_then(|pane| pane.top_left_cell.as_mut());
            for top_left in view.top_left_cell.iter_mut().chain(pane) {
                self.visit(Holder::ViewTopLeft, RefKind::Cell, own, top_left)?;
            }
            for selection in &mut view.selection {
                if let Some(cell) = &mut selection.active_cell {
                    self.visit(Holder::Selection, RefKind::Cell, own, cell)?;
                }
                if let Some(sqref) = &mut selection.sqref {
                    self.visit(Holder::Selection, RefKind::Sqref, own, sqref)?;
                }
            }
        }
        self.page_breaks(&mut ws.row_breaks, row_band, own)?;
        self.page_breaks(&mut ws.col_breaks, column_band, own)
    }

    /// Visit the page breaks of one axis. A break belongs to the row or column
    /// that follows it.
    fn page_breaks(
        &mut self,
        breaks: &mut Option<RowBreaks>,
        band: fn(u32) -> Option<String>,
        own: Option<usize>,
    ) -> Result<()> {
        let Some(container) = breaks else {
            return Ok(());
        };
        let removed = self.retain(&mut container.brk, |walk, item| {
            let Some(id) = walk.page_break(item.id, band, own)? else {
                return Ok(false);
            };
            if walk.applies() {
                item.id = id;
            }
            Ok(true)
        })?;
        if removed {
            let manual = container.brk.iter().filter(|item| item.man == Some(true));
            let manual = manual.count() as u32;
            container.manual_break_count = container.manual_break_count.map(|_| manual);
            container.count = container.count.map(|_| container.brk.len() as u32);
            if container.brk.is_empty() {
                *breaks = None;
            }
        }
        Ok(())
    }

    /// The new id of the page break `id`, or `None` when it goes with its row or
    /// column.
    fn page_break(
        &mut self,
        id: u32,
        band: fn(u32) -> Option<String>,
        own: Option<usize>,
    ) -> Result<Option<u32>> {
        let Some(following) = id.checked_add(1).and_then(band) else {
            return Ok(Some(id));
        };
        Ok(
            match self.ask(Holder::PageBreak, RefKind::Range, own, &following)? {
                SiteOutcome::Keep => Some(id),
                SiteOutcome::Replace(moved) => {
                    Some(band_number(&moved).map_or(id, |following| following - 1))
                }
                SiteOutcome::RemoveHolder => None,
            },
        )
    }

    /// Visit an auto filter given by its range and children. Returns whether
    /// anything of the range is left.
    fn auto_filter(
        &mut self,
        range: &mut String,
        children: &mut Vec<XmlFragment>,
        own: Option<usize>,
    ) -> Result<bool> {
        let Some(columns) = self.filter_range(range, own)? else {
            return Ok(false);
        };
        self.retain(children, |walk, child| {
            walk.filter_child(child, columns, own)
        })?;
        Ok(true)
    }

    /// Visit the range of an auto filter. Returns its first column before and
    /// after the visit, or `None` when nothing of it is left.
    fn filter_range(
        &mut self,
        range: &mut String,
        own: Option<usize>,
    ) -> Result<Option<(u32, u32)>> {
        let first_column = |range: &str| CellRange::parse(range).map_or(1, |r| r.first_col);
        let before = first_column(range);
        let is_left = self.visit(Holder::AutoFilter, RefKind::Range, own, range)?;
        Ok(is_left.then(|| (before, first_column(range))))
    }

    /// Visit a table. An edit that would leave it without a part that every
    /// table must have is an error. The visitor refuses an insertion that would
    /// push a column of it off the grid.
    fn table(&mut self, table: &mut TableXml, owner: usize) -> Result<()> {
        let own = Some(owner);
        if self.is_target(own) {
            self.table_range(table, own)?;
        }
        for column in &mut table.table_columns.columns {
            let formulas = [
                &mut column.calculated_column_formula,
                &mut column.totals_row_formula,
            ];
            for formula in formulas.into_iter().flatten() {
                let text = &mut formula.formula;
                self.visit(Holder::TableFormula, RefKind::Formula, own, text)?;
            }
        }
        Ok(())
    }

    fn table_range(&mut self, table: &mut TableXml, own: Option<usize>) -> Result<()> {
        let Some(old) = CellRange::parse(&table.reference) else {
            return Ok(());
        };
        let rejection = |reason: &str| {
            Error::InvalidArgument(format!(
                "cannot structurally edit table '{}': {reason}",
                table.name
            ))
        };
        let new = match self.ask(Holder::TableRef, RefKind::Range, own, &table.reference)? {
            SiteOutcome::Keep => None,
            SiteOutcome::Replace(new) => Some(new),
            SiteOutcome::RemoveHolder => {
                return Err(rejection("the edit removes the whole table"));
            }
        };

        let header_rows = table.header_row_count.unwrap_or(1);
        let totals_rows = table.totals_row_count.unwrap_or(0);
        for (count, row, reason) in [
            (
                header_rows,
                old.first_row,
                "the edit removes the header row",
            ),
            (totals_rows, old.last_row, "the edit removes the totals row"),
        ] {
            let Some(band) = row_band(row).filter(|_| count > 0) else {
                continue;
            };
            if self.ask(Holder::TableRow, RefKind::Range, own, &band)? == SiteOutcome::RemoveHolder
            {
                return Err(rejection(reason));
            }
        }
        if let Some(new) = new.as_deref().and_then(CellRange::parse) {
            let required = header_rows.saturating_add(totals_rows).saturating_add(1);
            if new.rows() < old.rows() && new.rows() < required {
                return Err(rejection("the edit removes every data row"));
            }
        }

        let columns = &mut table.table_columns;
        let mut gone = HashSet::new();
        for (index, col) in (old.first_col..=old.last_col).enumerate() {
            let Some(band) = column_band(col).filter(|_| index < columns.columns.len()) else {
                break;
            };
            let outcome = self.ask(Holder::TableColumn, RefKind::Range, own, &band)?;
            if outcome == SiteOutcome::RemoveHolder {
                gone.insert(index);
            }
        }
        if !gone.is_empty() && gone.len() == columns.columns.len() {
            return Err(rejection("the edit removes every table column"));
        }

        if self.applies() {
            if !gone.is_empty() {
                let mut index = 0;
                columns.columns.retain(|_| {
                    index += 1;
                    !gone.contains(&(index - 1))
                });
                columns.count = columns.columns.len() as u32;
            }
            if let Some(new) = new {
                table.reference = new;
            }
        }
        if let Some(filter) = &mut table.auto_filter {
            let is_left = self.auto_filter(&mut filter.reference, &mut filter.children, own)?;
            if !is_left && self.applies() {
                table.auto_filter = None;
            }
        }
        if let Some(sort_state) = &mut table.sort_state {
            if !self.opaque(sort_state, own)? && self.applies() {
                table.sort_state = None;
            }
        }
        Ok(())
    }

    /// Visit the series formulas in the XML of a chart. Returns the new XML when
    /// one changes. A chart that cannot be read is an error for an edit of cells;
    /// a walk over sheet names leaves it as it is.
    fn raw_chart(
        &mut self,
        path: &str,
        raw: &[u8],
        owner: Option<usize>,
    ) -> Result<Option<Vec<u8>>> {
        let had_change = self.changed;
        let patched = super::raw_chart::rewrite_raw_chart_formulas(path, raw, |formula| {
            self.chart_formula(owner, formula)
        });
        match patched {
            // The other error, `InvalidArgument`, tells of a formula that has to
            // change but cannot.
            Err(Error::XmlDeserialize(_)) if self.target.is_none() => {
                self.changed = had_change;
                Ok(None)
            }
            patched => patched,
        }
    }

    /// Visit a chart formula. Returns its new text.
    fn chart_formula(&mut self, owner: Option<usize>, formula: &str) -> Result<String> {
        let outcome = self.ask(Holder::ChartFormula, RefKind::Formula, owner, formula)?;
        Ok(match outcome {
            SiteOutcome::Replace(new) => new,
            SiteOutcome::Keep | SiteOutcome::RemoveHolder => formula.to_string(),
        })
    }
}

/// The thresholds of a conditional formatting rule, whose values can be
/// formulas.
fn rule_thresholds(rule: &mut sheetkit_xml::worksheet::CfRule) -> impl Iterator<Item = &mut CfVo> {
    let scale = rule
        .color_scale
        .iter_mut()
        .flat_map(|scale| &mut scale.cfvos);
    let bar = rule.data_bar.iter_mut().flat_map(|bar| &mut bar.cfvos);
    let icons = rule.icon_set.iter_mut().flat_map(|icons| &mut icons.cfvos);
    scale.chain(bar).chain(icons)
}

/// The formulas of one chart series.
fn series_formulas<'a>(
    name: &'a mut Option<SeriesText>,
    categories: &'a mut Option<CategoryRef>,
    values: impl IntoIterator<Item = &'a mut Option<ValueRef>>,
) -> impl Iterator<Item = &'a mut String> {
    let name = name.iter_mut().filter_map(|name| name.str_ref.as_mut());
    let categories = categories.iter_mut().flat_map(|categories| {
        let text = categories.str_ref.iter_mut().map(|source| &mut source.f);
        text.chain(categories.num_ref.iter_mut().map(|source| &mut source.f))
    });
    let values = values.into_iter().flatten();
    name.map(|source| &mut source.f)
        .chain(categories)
        .chain(values.filter_map(|values| values.num_ref.as_mut().map(|source| &mut source.f)))
}

/// The series formulas of a chart created in this session, the same ones that
/// [`rewrite_raw_chart_formulas`](super::raw_chart::rewrite_raw_chart_formulas)
/// reads.
fn chart_formulas(chart: &mut ChartSpace) -> Vec<&mut String> {
    let mut formulas = Vec::new();
    let plot_area = &mut chart.chart.plot_area;
    macro_rules! add_series {
        ($($group:ident),*) => {$(
            for series in plot_area.$group.iter_mut().flat_map(|chart| &mut chart.series) {
                formulas.extend(series_formulas(&mut series.tx, &mut series.cat, [&mut series.val]));
            }
        )*};
    }
    add_series!(
        bar_chart,
        bar_3d_chart,
        line_chart,
        line_3d_chart,
        pie_chart,
        pie_3d_chart,
        doughnut_chart,
        area_chart,
        area_3d_chart,
        radar_chart,
        stock_chart,
        surface_chart,
        surface_3d_chart,
        of_pie_chart
    );
    for series in plot_area
        .scatter_chart
        .iter_mut()
        .flat_map(|chart| &mut chart.series)
    {
        let values = [&mut series.y_val];
        formulas.extend(series_formulas(&mut series.tx, &mut series.x_val, values));
    }
    for series in plot_area
        .bubble_chart
        .iter_mut()
        .flat_map(|chart| &mut chart.series)
    {
        let values = [&mut series.y_val, &mut series.bubble_size];
        formulas.extend(series_formulas(&mut series.tx, &mut series.x_val, values));
    }
    formulas
}

/// The owner sheet of the chart `raw` in an owner map, or the error that rejects
/// a walk when the chart has none.
///
/// An extended chart may do without: its formulas name their sheet, and earlier
/// releases left such charts behind when they replaced a drawing.
fn chart_owner(
    owners: &HashMap<String, usize>,
    chart_path: &str,
    raw: Option<&[u8]>,
) -> Result<Option<usize>> {
    let owner = owners.get(chart_path).copied();
    if owner.is_some() || raw.is_some_and(raw_chart::is_extended_chart) {
        return Ok(owner);
    }
    Err(Error::InvalidArgument(format!(
        "cannot structurally edit a workbook with an unresolved chart owner '{chart_path}'"
    )))
}

/// Zero-based row and column of a cell reference.
fn note_cell(reference: &str) -> Option<crate::vml::NoteCell> {
    let (col, row) = cell_name_to_coordinates(reference).ok()?;
    Some((row - 1, col - 1))
}

impl Workbook {
    /// Load every part that holds references to the sheet at `target`. Must run
    /// before [`Self::visit_reference_holders`].
    ///
    /// Fails when one of them cannot be read. Loading marks no sheet as dirty,
    /// and a save writes unchanged parts as they were read.
    pub(crate) fn hydrate_reference_holders(&mut self, target: usize) -> Result<()> {
        self.ensure_drawing_relationships_hydratable(target)?;
        self.check_deferred_graph_parts()?;
        for idx in 0..self.worksheets.len() {
            self.ensure_hydrated(idx)?;
        }
        self.hydrate_drawings();
        self.hydrate_tables()?;
        self.hydrate_comments(target)?;
        self.hydrate_threaded_comments()?;
        self.load_linked_controls(Some(target));
        Ok(())
    }

    /// Visit the reference holders of the workbook that belong to the sheet at
    /// `target` or can name it, each one once and in a fixed order.
    ///
    /// With [`Pass::Check`] nothing changes. Run that pass first and
    /// [`Pass::Apply`] only after it succeeded: an error in the second pass would
    /// leave the workbook half changed.
    pub(crate) fn visit_reference_holders(
        &mut self,
        target: usize,
        pass: Pass,
        visitor: &mut dyn RefVisitor,
    ) -> Result<()> {
        self.walk_holders(Some(target), None, pass, visitor)
    }

    /// Visit what belongs to the sheet at `target` or can name it, or, without a
    /// target, everything that can name a sheet. Leaves out the worksheet and the
    /// tables of the sheet at `except`.
    fn walk_holders(
        &mut self,
        target: Option<usize>,
        except: Option<usize>,
        pass: Pass,
        visitor: &mut dyn RefVisitor,
    ) -> Result<()> {
        let names = self.worksheets.iter().map(|(name, _)| name.clone());
        let mut walk = Walk {
            visitor,
            pass,
            target,
            sheet_names: names.collect(),
            changed: false,
        };
        for owner in (0..self.worksheets.len()).filter(|&owner| Some(owner) != except) {
            self.visit_sheet(&mut walk, owner)?;
        }

        if let Some(names) = &mut self.workbook_xml.defined_names {
            for name in &mut names.defined_names {
                let is = |builtin| crate::defined_names::defined_names_equal(&name.name, builtin);
                let holder = if is("_xlnm.Print_Area") {
                    Holder::PrintArea
                } else if is("_xlnm.Print_Titles") {
                    Holder::PrintTitles
                } else {
                    Holder::DefinedName
                };
                let owner = name.local_sheet_id.map(|id| id as usize);
                walk.visit(holder, RefKind::Formula, owner, &mut name.value)?;
            }
        }

        walk.changed = false;
        for (_, table, owner) in &mut self.tables {
            if Some(*owner) != except {
                walk.table(table, *owner)?;
            }
        }
        if walk.take_change() {
            self.deferred_parts.mark_dirty(aux::AuxCategory::Tables);
        }

        self.visit_charts(&mut walk)?;
        self.visit_drawing(&mut walk)?;
        self.visit_comments(&mut walk)
    }

    /// Visit the worksheet part, the loaded sparklines and the form controls of
    /// one sheet.
    fn visit_sheet(&mut self, walk: &mut Walk<'_>, owner: usize) -> Result<()> {
        let is_target = walk.is_target(Some(owner));
        // A walk over sheet names has not loaded the sheets that name none.
        let is_visited = walk.target.is_some() || self.loaded_worksheet(owner).is_some();
        // The kept index tells without a scan that no formula names a sheet.
        let scan_cells =
            is_target || (is_visited && self.shared_formula_index(owner)?.names_a_sheet());
        let mut removed_links = Vec::new();
        walk.changed = false;
        if walk.pass == Pass::Apply {
            self.worksheet_rels.forget_links(owner);
        }
        if let Some(worksheet) = self.worksheets[owner].1.get_mut().filter(|_| is_visited) {
            walk.worksheet(worksheet, owner, scan_cells, &mut removed_links)?;
        }
        if self.loaded_sparklines(owner).is_some() {
            // The extension list holds the same sparklines, moved above.
            walk.retain(&mut self.sheet_sparklines[owner], |walk, sparkline| {
                let own = Some(owner);
                let range = &mut sparkline.data_range;
                walk.visit(Holder::Sparkline, RefKind::Formula, own, range)?;
                let location = &mut sparkline.location;
                walk.visit(Holder::Sparkline, RefKind::Sqref, own, location)
            })?;
        }
        if walk.take_change() {
            self.mark_sheet_dirty(owner);
            if let Some(rels) = self.worksheet_rels.get_mut(&owner) {
                let removed: HashSet<&str> = removed_links.iter().map(String::as_str).collect();
                rels.relationships.retain(|relationship| {
                    relationship.rel_type != rel_types::HYPERLINK
                        || !removed.contains(relationship.id.as_str())
                });
            }
        }
        self.visit_controls(walk, owner)
    }

    /// Visit the series formulas of every chart.
    fn visit_charts(&mut self, walk: &mut Walk<'_>) -> Result<()> {
        if walk.target.is_none() {
            self.visit_deferred_charts(walk)?;
        }
        if self.charts.is_empty() && self.raw_charts.is_empty() {
            return Ok(());
        }
        // The owner decides what a reference without a sheet name means.
        let owners = walk.target.map(|_| self.chart_owners());
        let owner_of = |path: &str, raw: Option<&[u8]>| {
            let owners = owners.as_ref();
            owners.map_or(Ok(None), |owners| chart_owner(owners, path, raw))
        };
        for (path, chart) in &mut self.charts {
            let owner = owner_of(path, None)?;
            walk.changed = false;
            for formula in chart_formulas(chart) {
                walk.visit(Holder::ChartFormula, RefKind::Formula, owner, formula)?;
            }
            let is_clean = !self.dirty_graph_parts.contains(path);
            let clean = is_clean
                .then_some(&mut self.raw_graph_parts)
                .and_then(|parts| parts.get_mut(path));
            let patched = match &clean {
                Some(raw) => walk.raw_chart(path, raw, owner)?,
                None => None,
            };
            if walk.take_change() {
                match (clean, patched) {
                    (Some(raw), Some(patched)) => *raw = patched,
                    _ => {
                        self.dirty_graph_parts.insert(path.clone());
                    }
                }
            }
        }

        let typed: HashSet<&str> = self.charts.iter().map(|(path, _)| path.as_str()).collect();
        for (path, data) in &mut self.raw_charts {
            // Save writes the typed chart for a path that has both.
            if typed.contains(path.as_str()) {
                continue;
            }
            let owner = owner_of(path, Some(data))?;
            let mut retained = self.raw_graph_parts.get_mut(path);
            let raw: &[u8] = match &retained {
                Some(retained) if !self.dirty_graph_parts.contains(path) => retained,
                _ => data,
            };
            let patched = walk.raw_chart(path, raw, owner)?;
            if let Some(patched) = patched.filter(|_| walk.applies()) {
                // A retained clean copy is what save writes; keep both equal.
                if let Some(retained) = &mut retained {
                    retained.clone_from(&patched);
                }
                *data = patched;
            }
        }
        Ok(())
    }

    /// Visit the series formulas of the charts that were not loaded yet. They stay
    /// deferred.
    fn visit_deferred_charts(&mut self, walk: &mut Walk<'_>) -> Result<()> {
        let category = aux::AuxCategory::Charts;
        let mut patched = Vec::new();
        for (path, xml) in self.deferred_parts.entries(category).unwrap_or(&[]) {
            if let Some(xml) = walk.raw_chart(path, xml, None)? {
                patched.push((path.clone(), xml));
            }
        }
        if walk.applies() {
            for (path, xml) in patched {
                self.deferred_parts.remove_path(category, &path);
                self.deferred_parts.insert(path, xml);
            }
        }
        Ok(())
    }

    /// Visit the anchors in the drawing of the target sheet.
    fn visit_drawing(&mut self, walk: &mut Walk<'_>) -> Result<()> {
        let Some(target) = walk.target else {
            return Ok(());
        };
        let Some(&drawing_idx) = self.worksheet_drawings.get(&target) else {
            return Ok(());
        };
        let Some((path, drawing)) = self.drawings.get_mut(drawing_idx) else {
            return Ok(());
        };
        let applies = walk.applies();
        let move_point = |col, row| {
            let (row, col) = walk.corner(Holder::DrawingAnchor, target, row, col)?;
            Ok((col, row))
        };
        if applies {
            drawing.move_markers(path, move_point).map(drop)
        } else {
            drawing.index().check_move(path, move_point)
        }
    }

    /// Visit the notes and threaded comments of the target sheet. The box of a
    /// note moves with it.
    fn visit_comments(&mut self, walk: &mut Walk<'_>) -> Result<()> {
        let Some(target) = walk.target else {
            return Ok(());
        };
        let own = Some(target);
        walk.changed = false;
        let mut moved = HashMap::new();
        if let Some(notes) = &mut self.sheet_comments[target] {
            let notes = &mut notes.comment_list.comments;
            let removed = walk.retain(notes, |walk, note| {
                let before = note_cell(&note.r#ref);
                let is_left = walk.visit(Holder::Comment, RefKind::Cell, own, &mut note.r#ref)?;
                let after = note_cell(&note.r#ref).filter(|_| is_left);
                moved.extend(before.map(|before| (before, after)));
                Ok(is_left)
            })?;
            if removed && notes.is_empty() {
                self.sheet_comments[target] = None;
            }
        }
        if walk.take_change() {
            self.mark_sheet_dirty(target);
            // Save draws a default box for each note without one.
            self.sheet_vml[target] = self.sheet_vml[target].take().and_then(|vml| {
                let new_cell = |cell| moved.get(&cell).copied().unwrap_or(Some(cell));
                crate::vml::move_note_shapes(&vml, new_cell)
                    .or_else(|| crate::vml::strip_vml_comment_shapes_from_vml(&vml))
            });
        }

        if let Some(threads) = &mut self.sheet_threaded_comments[target] {
            let removed = walk.retain(&mut threads.comments, |walk, comment| {
                walk.visit(Holder::Comment, RefKind::Cell, own, &mut comment.cell_ref)
            })?;
            if removed && threads.comments.is_empty() {
                self.sheet_threaded_comments[target] = None;
            }
        }
        if walk.take_change() {
            self.mark_sheet_dirty(target);
            self.deferred_parts
                .mark_dirty(aux::AuxCategory::ThreadedComments);
        }
        Ok(())
    }

    /// Fail when a drawing, a drawing relationship part or a chart that was not
    /// loaded yet cannot be read. The parts stay deferred.
    fn check_deferred_graph_parts(&self) -> Result<()> {
        use aux::AuxCategory;

        let _scope = self.aux_parse_scope();
        let entries = |category| self.deferred_parts.entries(category).unwrap_or(&[]);
        for (path, bytes) in entries(AuxCategory::DrawingRels) {
            aux::parse_aux_xml::<Relationships>(path, bytes)?;
        }
        for (path, bytes) in entries(AuxCategory::Drawings) {
            DrawingIndex::scan(path, bytes)?;
        }
        let charts = entries(AuxCategory::Charts);
        if charts.is_empty() {
            return Ok(());
        }
        let owners = self.chart_owners();
        io::check_element_budget()?;
        for (path, bytes) in charts {
            chart_owner(&owners, path, Some(bytes))?;
            super::raw_chart::rewrite_raw_chart_formulas(path, bytes, |formula| {
                Ok(formula.to_string())
            })?;
        }
        Ok(())
    }

    /// Owner sheet of every chart reachable from the drawing of a sheet, by
    /// resolved chart path, whether or not the drawing is loaded.
    ///
    /// A chart belongs to the lowest-indexed sheet with a drawing
    /// relationship to an existing drawing whose relationships include a
    /// chart relationship to it. One pass over the worksheet relationships;
    /// each drawing's relationships are read once.
    fn chart_owners(&self) -> HashMap<String, usize> {
        use crate::workbook::aux::AuxCategory;

        let mut existing_drawings: HashSet<&str> = self
            .drawings
            .iter()
            .map(|(path, _)| path.as_str())
            .collect();
        if let Some(entries) = self.deferred_parts.entries(AuxCategory::Drawings) {
            existing_drawings.extend(entries.iter().map(|(path, _)| path.as_str()));
        }
        let mut typed_rels: HashMap<&str, &Relationships> = HashMap::new();
        for (drawing_idx, rels) in &self.drawing_rels {
            if let Some((path, _)) = self.drawings.get(*drawing_idx) {
                typed_rels.entry(path.as_str()).or_insert(rels);
            }
        }
        let mut charts_by_drawing: HashMap<String, Vec<String>> = HashMap::new();
        let mut owners: HashMap<String, usize> = HashMap::new();
        for (sheet_idx, worksheet_rels) in &self.worksheet_rels {
            let mut sheet_path: Option<String> = None;
            for relationship in worksheet_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_types::DRAWING)
            {
                let sheet_path = sheet_path.get_or_insert_with(|| self.sheet_part_path(*sheet_idx));
                let drawing_path = resolve_relationship_target(sheet_path, &relationship.target);
                if !existing_drawings.contains(drawing_path.as_str()) {
                    continue;
                }
                let charts =
                    charts_by_drawing
                        .entry(drawing_path)
                        .or_insert_with_key(|drawing_path| {
                            let parsed;
                            let rels = match typed_rels.get(drawing_path.as_str()) {
                                Some(rels) => Some(*rels),
                                None => {
                                    parsed = self
                                        .deferred_parts
                                        .get_path(
                                            AuxCategory::DrawingRels,
                                            &relationship_part_path(drawing_path),
                                        )
                                        .and_then(|bytes| {
                                            super::io::xml_from_reader::<_, Relationships>(bytes)
                                                .ok()
                                        });
                                    parsed.as_ref()
                                }
                            };
                            rels.map(|rels| {
                                rels.relationships
                                    .iter()
                                    .filter(|relationship| {
                                        raw_chart::is_chart_relationship(&relationship.rel_type)
                                    })
                                    .map(|relationship| {
                                        resolve_relationship_target(
                                            drawing_path,
                                            &relationship.target,
                                        )
                                    })
                                    .collect()
                            })
                            .unwrap_or_default()
                        });
                for chart_path in charts.iter() {
                    owners
                        .entry(chart_path.clone())
                        .and_modify(|owner| *owner = (*owner).min(*sheet_idx))
                        .or_insert(*sheet_idx);
                }
            }
        }
        owners
    }
}
