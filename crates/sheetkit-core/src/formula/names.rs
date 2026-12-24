//! Defined names, structured references, and references to several sheets.
//!
//! [`Names::resolve`] puts what they stand for in their place in a parsed
//! formula, so that the evaluator, the order of the calculation, and the
//! classification of formulas see references, constants, and operators only.

use std::cell::{Cell, OnceCell};
use std::collections::{HashMap, HashSet};
use std::sync::Arc;

use sheetkit_xml::table::TableXml;
use sheetkit_xml::workbook::DefinedName;

use super::ast::{
    CellReference, Expr, ReferenceOperator, ReleaseOnDrop, TableReference, TableRows,
};
use super::budget::FormulaBudget;
use super::eval::CellArea;
use super::functions::{resolve_function, strip_function_prefix};
use super::parser::{is_name, parse_formula_with_budget};
use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::utils::cell_ref::{
    cell_name_to_coordinates, column_name_to_number, column_number_to_name,
};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

/// The cell whose formula is resolved. Its sheet decides which names of a sheet
/// it sees, and the cell where relative references in a name lead.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Position {
    /// The index of the sheet in the workbook.
    pub(crate) sheet: usize,
    pub(crate) col: u32,
    pub(crate) row: u32,
}

/// The cells and columns of a table.
pub(crate) struct TableArea {
    name: String,
    sheet: usize,
    area: CellArea,
    header_rows: u32,
    totals_rows: u32,
    /// The columns by their folded names, counted from 0.
    columns: HashMap<String, u32>,
}

impl TableArea {
    /// The table `xml` on the sheet with the index `sheet`, or `None` when its
    /// range names no cells.
    pub(crate) fn new(xml: &TableXml, sheet: usize) -> Option<Self> {
        let (start, end) = xml
            .reference
            .split_once(':')
            .unwrap_or((&xml.reference, &xml.reference));
        let (start_col, start_row) = cell_name_to_coordinates(start).ok()?;
        let (end_col, end_row) = cell_name_to_coordinates(end).ok()?;
        let mut columns = HashMap::new();
        for (column, index) in xml.table_columns.columns.iter().zip(0..) {
            columns.entry(name_key(&column.name)).or_insert(index);
        }
        Some(Self {
            name: name_key(&xml.display_name),
            sheet,
            area: CellArea {
                min_col: start_col.min(end_col),
                min_row: start_row.min(end_row),
                max_col: start_col.max(end_col),
                max_row: start_row.max(end_row),
            },
            header_rows: xml.header_row_count.unwrap_or(1),
            totals_rows: xml.totals_row_count.unwrap_or(0),
            columns,
        })
    }

    fn contains(&self, at: Position) -> bool {
        self.sheet == at.sheet && self.area.contains(at.col, at.row)
    }

    /// The first and the last of `rows`, or the error that Excel gives. `None`
    /// when it is not known what Excel gives.
    fn rows(&self, rows: TableRows, at: Position) -> Option<std::result::Result<(u32, u32), &str>> {
        let (first, last) = (self.area.min_row, self.area.max_row);
        let data = (
            first.checked_add(self.header_rows)?,
            last.checked_sub(self.totals_rows)?,
        );
        if data.0 > data.1 {
            return None;
        }
        Some(Ok(match rows {
            TableRows::All => (first, last),
            TableRows::Data => data,
            TableRows::Headers | TableRows::HeadersAndData if self.header_rows == 0 => return None,
            TableRows::Headers => (first, data.0 - 1),
            TableRows::HeadersAndData => (first, data.1),
            TableRows::Totals | TableRows::DataAndTotals if self.totals_rows == 0 => {
                return Some(Err("#REF!"))
            }
            TableRows::Totals => (data.1 + 1, last),
            TableRows::DataAndTotals => (data.0, last),
            TableRows::ThisRow if (data.0..=data.1).contains(&at.row) => (at.row, at.row),
            TableRows::ThisRow => return Some(Err("#VALUE!")),
        }))
    }

    /// The number of the column `name`, or `None` when the table has none.
    fn column(&self, name: &str) -> Option<u32> {
        let index = self.columns.get(&name_key(name))?;
        self.area.min_col.checked_add(*index)
    }
}

/// The formula of a defined name.
struct Definition<'a> {
    text: &'a str,
    /// The parsed text, once it was needed. `None` when it cannot be parsed.
    tree: OnceCell<Option<DefinitionTree>>,
}

struct DefinitionTree {
    expr: ReleaseOnDrop<Expr>,
    nodes: u64,
    depth: u64,
    binary_chain: u64,
    /// Bytes of the texts and names that a copy of the tree holds.
    text_bytes: u64,
}

/// The names, tables, and sheets of a workbook.
pub(crate) struct Names<'a> {
    sheets: Arc<[String]>,
    sheet_indexes: HashMap<String, usize>,
    definitions: Vec<Definition<'a>>,
    /// The definitions by their sheet, `None` for the workbook, and folded name.
    names: HashMap<(Option<usize>, String), usize>,
    tables: Vec<TableArea>,
    table_indexes: HashMap<String, usize>,
    /// The last cell that was looked for in `tables`, and the table around it.
    around: Cell<Option<(Position, Option<usize>)>>,
}

/// Where [`Names::resolve`] meets an expression.
#[derive(Clone, Copy)]
struct Place {
    /// The sheet whose names come before those of the workbook.
    /// `None` in the formula of a name, which uses those of the workbook even when
    /// it is a name of a sheet.
    scope: Option<usize>,
    depth: u64,
    binary_chain: u64,
}

/// The first character of the name by which a lambda that a defined name stands for
/// calls itself. The index of the definition follows. No name in a formula begins
/// with it.
pub(crate) const OWN_NAME: char = '\u{1}';

/// The name by which the lambda of the definition `index` calls itself.
fn own_name(index: usize) -> Expr {
    Expr::Name(format!("{OWN_NAME}{index}"))
}

/// The arguments of `expr` when it is a call of LAMBDA.
fn lambda_arguments(expr: &mut Expr) -> Option<&mut Vec<Expr>> {
    match expr {
        Expr::Function { name, args } if strip_function_prefix(name) == "LAMBDA" => Some(args),
        _ => None,
    }
}

/// What [`Names::resolve`] does next.
enum Step<'e> {
    Enter(&'e mut Expr, Place),
    /// The formula of the definition with this index is resolved.
    Leave(usize),
}

impl<'a> Names<'a> {
    /// The names of a workbook with these `sheets`, in their order.
    pub(crate) fn new(
        sheets: Arc<[String]>,
        names: &'a [DefinedName],
        tables: Vec<TableArea>,
    ) -> Self {
        let mut sheet_indexes = HashMap::new();
        for (index, sheet) in sheets.iter().enumerate() {
            sheet_indexes.entry(folded(sheet)).or_insert(index);
        }
        let mut definitions = Vec::new();
        let mut by_name = HashMap::new();
        for name in names {
            let scope = name.local_sheet_id.map(|index| index as usize);
            by_name
                .entry((scope, name_key(&name.name)))
                .or_insert(definitions.len());
            definitions.push(Definition {
                text: &name.value,
                tree: OnceCell::new(),
            });
        }
        let mut table_indexes = HashMap::new();
        for (index, table) in tables.iter().enumerate() {
            table_indexes.entry(table.name.clone()).or_insert(index);
        }
        Self {
            sheets,
            sheet_indexes,
            definitions,
            names: by_name,
            tables,
            table_indexes,
            around: Cell::new(None),
        }
    }

    /// Puts what they stand for in place of the names, structured references,
    /// and references to several sheets in `expr`, the formula at `at`, and
    /// returns whether there was any.
    ///
    /// A name gives its formula, in which names are resolved again. What the
    /// workbook does not have and a name in its own formula stay as they are; see
    /// [`unresolved_as_errors`]. A name whose formula cannot be parsed, as with a
    /// reference to another workbook, gives a node that is never calculated.
    ///
    /// A call of a function that Excel does not have but that is a name becomes a
    /// call of what the name stands for. A name whose formula is a LAMBDA may occur
    /// in that formula: the LAMBDA gets one more first parameter, which begins with
    /// [`OWN_NAME`] and stands for the lambda itself, and the name in its formula
    /// becomes that parameter.
    ///
    /// The formulas put in count as nodes of the formula and of the calculation
    /// that `budget` limits, and their texts as text that it parsed. After an error
    /// `expr` is of no use.
    pub(crate) fn resolve(
        &self,
        expr: &mut Expr,
        at: Position,
        budget: &FormulaBudget,
    ) -> Result<bool> {
        let mut is_changed = false;
        let mut nodes = 0_u64;
        let mut open = HashSet::new();
        let place = Place {
            scope: Some(at.sheet),
            depth: 1,
            binary_chain: 0,
        };
        let mut stack = vec![Step::Enter(expr, place)];
        while let Some(step) = stack.pop() {
            let (expr, place) = match step {
                Step::Enter(expr, place) => (expr, place),
                Step::Leave(definition) => {
                    open.remove(&definition);
                    continue;
                }
            };
            if let Expr::Function { name, args } = expr {
                if resolve_function(name).is_none() && self.find(name, place.scope).is_some() {
                    *expr = Expr::Call {
                        callee: Box::new(Expr::Name(std::mem::take(name))),
                        args: std::mem::take(args),
                    };
                    is_changed = true;
                }
            }
            if let Expr::Name(name) = expr {
                let Some(index) = self.find(name, place.scope) else {
                    continue;
                };
                if open.contains(&index) {
                    if self.is_lambda(index) {
                        *expr = own_name(index);
                        is_changed = true;
                    }
                    continue;
                }
                let Some(tree) = self.tree(index, budget)? else {
                    *expr = uncalculable(name);
                    is_changed = true;
                    continue;
                };
                nodes = nodes.saturating_add(tree.nodes);
                budget.check_nodes(nodes)?;
                budget.charge_ast(
                    tree.nodes,
                    place.depth.saturating_add(tree.depth),
                    place.binary_chain.saturating_add(tree.binary_chain),
                )?;
                budget.charge_lexical(tree.text_bytes, 0)?;
                *expr = match &*tree.expr {
                    // One reference or value is the same in every place.
                    Expr::Number(_)
                    | Expr::String(_)
                    | Expr::Bool(_)
                    | Expr::Error(_)
                    | Expr::Name(_)
                    | Expr::CellRef(_)
                    | Expr::Range { .. }
                    | Expr::TableRef(_)
                    | Expr::SheetSpan(_) => moved_copy(&tree.expr, at),
                    formula => {
                        let mut copy = moved_copy(formula, at);
                        if let Some(args) = lambda_arguments(&mut copy) {
                            args.insert(0, own_name(index));
                        }
                        Expr::NameValue(Box::new(copy))
                    }
                };
                is_changed = true;
                open.insert(index);
                stack.push(Step::Leave(index));
                let place = Place {
                    scope: None,
                    ..place
                };
                stack.push(Step::Enter(expr, place));
                continue;
            }
            is_changed |= self.resolve_node(expr, at);
            push_operands(expr, place, &mut stack);
        }
        Ok(is_changed)
    }

    /// The cells that `name` stands for in a text that INDIRECT reads for a formula
    /// on the sheet with the index `sheet`. A relative reference stays as it is seen
    /// from A1.
    ///
    /// `None` when there is no such name or its formula is more than one reference to
    /// cells or a table, even when that gives cells, as another name does.
    pub(crate) fn cells_of(
        &self,
        name: &str,
        sheet: usize,
        budget: &FormulaBudget,
    ) -> Result<Option<Expr>> {
        let Some(index) = self.find(name, Some(sheet)) else {
            return Ok(None);
        };
        let Some(tree) = self.tree(index, budget)? else {
            return Ok(None);
        };
        let mut expr = match &*tree.expr {
            Expr::CellRef(_) | Expr::Range { .. } | Expr::TableRef(_) => (*tree.expr).clone(),
            _ => return Ok(None),
        };
        let at = Position {
            sheet,
            col: 1,
            row: 1,
        };
        self.resolve_node(&mut expr, at);
        Ok(Some(expr))
    }

    /// Whether the formula of the definition `index`, which is parsed, is a call of
    /// LAMBDA.
    fn is_lambda(&self, index: usize) -> bool {
        let definition = self.definitions.get(index);
        let tree = definition.and_then(|definition| definition.tree.get()?.as_ref());
        tree.is_some_and(|tree| {
            matches!(&*tree.expr, Expr::Function { name, .. }
                if strip_function_prefix(name) == "LAMBDA")
        })
    }

    /// Resolves `expr` itself when it is a structured reference or a reference to
    /// several sheets, and returns whether it did.
    fn resolve_node(&self, expr: &mut Expr, at: Position) -> bool {
        let resolved = match expr {
            Expr::TableRef(reference) => self.table_cells(reference, at),
            Expr::SheetSpan(span) if span.sheets().is_none() => {
                let first = self.sheet_index(&span.first);
                let last = self.sheet_index(&span.last);
                match (first, last) {
                    (Some(first), Some(last)) if first == last => {
                        let mut start = span.start.clone();
                        start.sheet = self.sheets.get(first).cloned();
                        Some(cells(start, span.end.clone()))
                    }
                    (Some(first), Some(last)) => {
                        let range = first.min(last)..first.max(last) + 1;
                        span.resolve(self.sheets.clone(), range);
                        return true;
                    }
                    // A range from a name to a cell, as in `Rate:Sheet1!B3`, even
                    // when there is no such name.
                    (None, Some(last)) if is_name(&span.first) => {
                        let mut start = span.start.clone();
                        start.sheet = self.sheets.get(last).cloned();
                        Some(Expr::ReferenceOp {
                            op: ReferenceOperator::Range,
                            left: Box::new(Expr::Name(span.first.clone())),
                            right: Box::new(cells(start, span.end.clone())),
                        })
                    }
                    _ => None,
                }
            }
            _ => None,
        };
        let is_resolved = resolved.is_some();
        if let Some(resolved) = resolved {
            *expr = resolved;
        }
        is_resolved
    }

    /// The cells that `reference` names in the formula at `at`, or `None` when
    /// the workbook has no such table or column, or it is not known what Excel
    /// gives.
    fn table_cells(&self, reference: &TableReference, at: Position) -> Option<Expr> {
        let table = match &reference.table {
            Some(name) => {
                let index = self.table_indexes.get(&name_key(name))?;
                self.tables.get(*index)?
            }
            None => self.table_around(at)?,
        };
        let (first_col, last_col) = match &reference.columns {
            None => (table.area.min_col, table.area.max_col),
            Some((first, last)) => {
                let (first, last) = (table.column(first)?, table.column(last)?);
                (first.min(last), first.max(last))
            }
        };
        let (first_row, last_row) = match table.rows(reference.rows, at)? {
            Ok(rows) => rows,
            Err(code) => return Some(error(code)),
        };
        let corner = |col: u32, row: u32, sheet: Option<String>| {
            let col = column_number_to_name(col).ok()?;
            Some(CellReference {
                col,
                row,
                abs_col: true,
                abs_row: true,
                sheet,
            })
        };
        let sheet = self.sheets.get(table.sheet).cloned();
        Some(cells(
            corner(first_col, first_row, sheet)?,
            corner(last_col, last_row, None)?,
        ))
    }

    fn sheet_index(&self, name: &str) -> Option<usize> {
        self.sheet_indexes.get(&folded(name)).copied()
    }

    /// The table that holds the cell `at`.
    fn table_around(&self, at: Position) -> Option<&TableArea> {
        let index = match self.around.get() {
            Some((last, index)) if last == at => index,
            _ => {
                let index = self.tables.iter().position(|table| table.contains(at));
                self.around.set(Some((at, index)));
                index
            }
        };
        self.tables.get(index?)
    }

    /// Looks up `name` as it is written in a formula, where the names of the sheet
    /// `scope` come before those of the workbook. Returns the index of the
    /// definition.
    fn find(&self, name: &str, scope: Option<usize>) -> Option<usize> {
        let (scope, name) = match split_qualifier(name) {
            (None, name) => (scope, name),
            (Some(qualifier), name) => match qualifier.strip_prefix('[') {
                Some("0]") => (None, name),
                Some(_) => return None,
                None => (Some(self.sheet_index(&qualifier)?), name),
            },
        };
        let name = name_key(name);
        let named = |scope: Option<usize>| self.names.get(&(scope, name.clone())).copied();
        scope
            .and_then(|sheet| named(Some(sheet)))
            .or_else(|| named(None))
    }

    /// The tree of the definition with the index `index`, or `None` when its
    /// text cannot be parsed.
    fn tree(&self, index: usize, budget: &FormulaBudget) -> Result<Option<&DefinitionTree>> {
        let Some(definition) = self.definitions.get(index) else {
            return Ok(None);
        };
        if let Some(tree) = definition.tree.get() {
            return Ok(tree.as_ref());
        }
        let tree = match parse_formula_with_budget(definition.text, budget) {
            Ok(mut expr) => {
                let (nodes, depth, binary_chain) = expr.structural_metrics();
                let text_bytes = text_bytes(&mut expr);
                Some(DefinitionTree {
                    expr: ReleaseOnDrop(expr),
                    nodes,
                    depth,
                    binary_chain,
                    text_bytes,
                })
            }
            Err(error @ Error::ResourceLimitExceeded(_)) => return Err(error),
            Err(_) => None,
        };
        Ok(definition.tree.get_or_init(|| tree).as_ref())
    }
}

/// Puts the error that Excel gives for them in place of the names and references
/// that [`Names::resolve`] left in `expr`, and returns whether there was any. The
/// parameters of LET and LAMBDA stay.
///
/// This is for a formula without a stored result. One that has a stored result
/// keeps it, because the program that wrote it knew what the name means.
pub(crate) fn unresolved_as_errors(expr: &mut Expr) -> bool {
    let mut is_changed = false;
    let mut stack = vec![(expr, false)];
    while let Some((expr, has_parameters)) = stack.pop() {
        let code = match expr {
            Expr::Name(_) if has_parameters => continue,
            Expr::Name(_) => "#NAME?",
            Expr::TableRef(_) => "#REF!",
            Expr::SheetSpan(span) if span.sheets().is_none() => "#REF!",
            Expr::NameValue(value) if matches!(**value, Expr::TableRef(_)) => continue,
            Expr::Function { name, args } => {
                let has_parameters =
                    has_parameters || matches!(strip_function_prefix(name), "LAMBDA" | "LET");
                stack.extend(args.iter_mut().map(|arg| (arg, has_parameters)));
                continue;
            }
            Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. } => {
                stack.push((left, has_parameters));
                stack.push((right, has_parameters));
                continue;
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) | Expr::NameValue(operand) => {
                stack.push((operand, has_parameters));
                continue;
            }
            Expr::Call { callee, args } => {
                stack.push((callee, has_parameters));
                stack.extend(args.iter_mut().map(|arg| (arg, has_parameters)));
                continue;
            }
            _ => continue,
        };
        *expr = error(code);
        is_changed = true;
    }
    is_changed
}

fn error(code: &str) -> Expr {
    Expr::Error(code.to_string())
}

/// The node for the name `name`, whose formula cannot be parsed: a structured reference
/// that stands for a whole formula, which no name that is resolved gives. A formula with
/// it keeps its stored result.
fn uncalculable(name: &str) -> Expr {
    Expr::NameValue(Box::new(Expr::TableRef(Box::new(TableReference {
        table: Some(name.to_string()),
        rows: TableRows::Data,
        columns: None,
    }))))
}

/// Bytes of the name of the sheet of `cell`.
fn sheet_bytes(cell: &CellReference) -> usize {
    cell.sheet.as_ref().map_or(0, String::len)
}

/// Bytes of the texts and names in `expr`, which [`moved_copy`] copies.
fn text_bytes(expr: &mut Expr) -> u64 {
    let root = Place {
        scope: None,
        depth: 0,
        binary_chain: 0,
    };
    let mut bytes = 0;
    let mut stack = vec![Step::Enter(expr, root)];
    while let Some(Step::Enter(expr, place)) = stack.pop() {
        bytes += match expr {
            Expr::String(text) | Expr::Name(text) => text.len(),
            Expr::Function { name, .. } => name.len(),
            Expr::CellRef(cell) => sheet_bytes(cell),
            Expr::Range { start, end } => sheet_bytes(start) + sheet_bytes(end),
            Expr::SheetSpan(span) => span.first.len() + span.last.len(),
            Expr::TableRef(reference) => {
                let columns = reference.columns.as_ref();
                let columns = columns.map_or(0, |(first, last)| first.len() + last.len());
                columns + reference.table.as_ref().map_or(0, String::len)
            }
            Expr::Array(array) => {
                let texts = array.values().iter().map(|value| match value {
                    CellValue::String(text) => text.len(),
                    _ => 0,
                });
                texts.sum()
            }
            _ => 0,
        };
        push_operands(expr, place, &mut stack);
    }
    bytes as u64
}

/// The form in which sheet names are compared.
fn folded(name: &str) -> String {
    name.to_lowercase()
}

/// The form in which the names of names, tables, and columns are compared.
fn name_key(name: &str) -> String {
    super::eval::folded(name).collect()
}

/// The range from `start` to `end`, or the cell when both are the same.
fn cells(start: CellReference, end: CellReference) -> Expr {
    if start.col == end.col && start.row == end.row {
        Expr::CellRef(start)
    } else {
        Expr::Range { start, end }
    }
}

/// Splits `name` into the sheet or the `[number]` of the workbook before its `!`
/// and the name itself.
fn split_qualifier(name: &str) -> (Option<String>, &str) {
    match name.rsplit_once('!') {
        None => (None, name),
        Some((qualifier, name)) => {
            let quoted = qualifier
                .strip_prefix('\'')
                .and_then(|text| text.strip_suffix('\''));
            let qualifier = match quoted {
                Some(text) => text.replace("''", "'"),
                None => qualifier.to_string(),
            };
            (Some(qualifier), name)
        }
    }
}

/// Pushes the operands of `expr`, which is at `place`.
fn push_operands<'e>(expr: &'e mut Expr, place: Place, stack: &mut Vec<Step<'e>>) {
    let inner = Place {
        depth: place.depth.saturating_add(1),
        binary_chain: 0,
        ..place
    };
    match expr {
        Expr::Function { args, .. } => {
            stack.extend(args.iter_mut().map(|arg| Step::Enter(arg, inner)));
        }
        Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. } => {
            let first = Place {
                binary_chain: place.binary_chain.saturating_add(1),
                ..place
            };
            let second = Place {
                binary_chain: 0,
                ..place
            };
            stack.push(Step::Enter(right, second));
            stack.push(Step::Enter(left, first));
        }
        Expr::UnaryOp { operand, .. } | Expr::Paren(operand) | Expr::NameValue(operand) => {
            stack.push(Step::Enter(operand, inner));
        }
        Expr::Call { callee, args } => {
            stack.extend(args.iter_mut().map(|arg| Step::Enter(arg, inner)));
            stack.push(Step::Enter(callee, inner));
        }
        _ => {}
    }
}

/// A copy of `tree`, the formula of a name, for the cell at `at`. A name is
/// stored as the formula of the cell A1, so its relative references move from
/// there and go on at the other side of the sheet behind its edge.
///
/// A loop instead of recursion, which a deep tree would exhaust.
pub(crate) fn moved_copy(tree: &Expr, at: Position) -> Expr {
    let mut copy = Expr::Missing;
    let mut stack = vec![(tree, &mut copy)];
    while let Some((from, to)) = stack.pop() {
        *to = match from {
            Expr::Function { name, args } => Expr::Function {
                name: name.clone(),
                args: args.iter().map(|_| Expr::Missing).collect(),
            },
            Expr::BinaryOp { op, .. } => Expr::BinaryOp {
                op: *op,
                left: Box::new(Expr::Missing),
                right: Box::new(Expr::Missing),
            },
            Expr::ReferenceOp { op, .. } => Expr::ReferenceOp {
                op: *op,
                left: Box::new(Expr::Missing),
                right: Box::new(Expr::Missing),
            },
            Expr::UnaryOp { op, .. } => Expr::UnaryOp {
                op: *op,
                operand: Box::new(Expr::Missing),
            },
            Expr::Paren(_) => Expr::Paren(Box::new(Expr::Missing)),
            Expr::Call { args, .. } => Expr::Call {
                callee: Box::new(Expr::Missing),
                args: args.iter().map(|_| Expr::Missing).collect(),
            },
            Expr::CellRef(cell) => Expr::CellRef(moved(cell, at, true, true)),
            Expr::Range { start, end } => {
                let (start, end) = moved_range(start, end, at);
                Expr::Range { start, end }
            }
            Expr::SheetSpan(span) => {
                let mut span = span.clone();
                (span.start, span.end) = moved_range(&span.start, &span.end, at);
                Expr::SheetSpan(span)
            }
            leaf => leaf.clone(),
        };
        match (from, to) {
            (Expr::Function { args: from, .. }, Expr::Function { args: to, .. }) => {
                stack.extend(from.iter().zip(to));
            }
            (
                Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. },
                Expr::BinaryOp {
                    left: to_left,
                    right: to_right,
                    ..
                }
                | Expr::ReferenceOp {
                    left: to_left,
                    right: to_right,
                    ..
                },
            ) => {
                stack.push((left, to_left));
                stack.push((right, to_right));
            }
            (
                Expr::UnaryOp { operand, .. } | Expr::Paren(operand),
                Expr::UnaryOp {
                    operand: to_operand,
                    ..
                }
                | Expr::Paren(to_operand),
            ) => stack.push((operand, to_operand)),
            (
                Expr::Call { callee, args },
                Expr::Call {
                    callee: to_callee,
                    args: to_args,
                },
            ) => {
                stack.push((callee, to_callee));
                stack.extend(args.iter().zip(to_args));
            }
            _ => {}
        }
    }
    copy
}

/// The first and the last cell of a range of a name in the formula of the cell at
/// `at`. Whole columns keep their rows, and whole rows their columns.
fn moved_range(
    start: &CellReference,
    end: &CellReference,
    at: Position,
) -> (CellReference, CellReference) {
    let is_columns = start.row == 1 && end.row == MAX_ROWS;
    let is_rows = start.col == "A" && end.col == "XFD";
    let mut start = moved(start, at, !is_rows, !is_columns);
    let mut end = moved(end, at, !is_rows, !is_columns);
    if start.row > end.row {
        std::mem::swap(&mut start.row, &mut end.row);
        std::mem::swap(&mut start.abs_row, &mut end.abs_row);
    }
    if column_name_to_number(&start.col).ok() > column_name_to_number(&end.col).ok() {
        std::mem::swap(&mut start.col, &mut end.col);
        std::mem::swap(&mut start.abs_col, &mut end.abs_col);
    }
    (start, end)
}

/// `cell` with the relative parts among its column and row, as far as those may
/// move, moved from A1 to `at`.
fn moved(cell: &CellReference, at: Position, moves_col: bool, moves_row: bool) -> CellReference {
    // Both numbers are on the grid, so the sum of the two offsets cannot
    // overflow.
    let around = |number: u32, by: u32, count: u32| {
        (number.saturating_sub(1) + by.saturating_sub(1) % count) % count + 1
    };
    let mut cell = cell.clone();
    if moves_row && !cell.abs_row {
        cell.row = around(cell.row, at.row, MAX_ROWS);
    }
    if moves_col && !cell.abs_col {
        let col = column_name_to_number(&cell.col).ok();
        let col = col.map(|col| around(col, at.col, MAX_COLUMNS));
        if let Some(name) = col.and_then(|col| column_number_to_name(col).ok()) {
            cell.col = name;
        }
    }
    cell
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::budget::FormulaLimits;
    use crate::formula::eval::{CellSnapshot, Evaluator};
    use crate::formula::parser::parse_formula;
    use crate::formula::value::{Mode, ARRAY_STEPS};

    const AT: Position = Position {
        sheet: 1,
        col: 3,
        row: 2,
    };

    fn defined(names: &[(&str, Option<u32>, &str)]) -> Vec<DefinedName> {
        let name = |(name, sheet, value): &(&str, Option<u32>, &str)| DefinedName {
            name: name.to_string(),
            local_sheet_id: *sheet,
            value: value.to_string(),
            ..DefinedName::default()
        };
        names.iter().map(name).collect()
    }

    fn sheets() -> Arc<[String]> {
        ["D", "C", "My Sheet"].map(str::to_string).into()
    }

    /// Resolves `formula` in the cell [`AT`] with a new budget.
    fn resolved(names: &Names, formula: &str) -> Result<Expr> {
        let budget = FormulaBudget::for_calculation(FormulaLimits::secure_default())?;
        let mut expr = parse_formula(formula)?;
        match names.resolve(&mut expr, AT, &budget) {
            Ok(_) => Ok(expr),
            Err(error) => {
                expr.release();
                Err(error)
            }
        }
    }

    /// Runs `test` on a thread with a small stack, as WebAssembly has.
    fn on_small_stack(test: impl FnOnce() + Send + 'static) {
        let thread = std::thread::Builder::new().stack_size(256 * 1024);
        thread.spawn(test).unwrap().join().unwrap();
    }

    fn dimension(result: Result<Expr>) -> Option<&'static str> {
        let error = result.map(Expr::release).unwrap_err();
        error.resource_metadata().map(|data| data.dimension_code())
    }

    #[test]
    fn relative_references_move_from_the_first_cell() {
        let names = defined(&[
            ("Here", None, "D!A1"),
            ("Above", None, "D!A1048576"),
            ("Before", None, "D!XFD$1"),
            ("Column", None, "D!A:B"),
            ("Row", None, "D!$3:4"),
            ("Fixed", None, "D!$A$1:B$2"),
            ("Around", None, "D!$A1048575:$A1048576"),
            ("Formula", None, "Here+{1,2}"),
        ]);
        let names = Names::new(sheets(), &names, Vec::new());
        for (name, expected) in [
            ("Here", "D!C2"),
            ("Above", "D!C1"),
            ("Before", "D!B$1"),
            ("Column", "D!C:D"),
            ("Row", "D!$3:5"),
            ("Fixed", "D!$A$1:D$2"),
            ("Around", "D!$A1:$A1048576"),
        ] {
            let expected = parse_formula(expected).unwrap();
            assert_eq!(resolved(&names, name).unwrap(), expected, "{name}");
        }
        let formula = parse_formula("D!C2+{1,2}").unwrap();
        assert_eq!(
            resolved(&names, "SUM(formula)").unwrap(),
            Expr::Function {
                name: "SUM".to_string(),
                args: vec![Expr::NameValue(Box::new(formula))],
            }
        );
    }

    #[test]
    fn unknown_names_and_names_of_other_workbooks() {
        let names = defined(&[
            ("Rate", None, "D!$A$1"),
            ("Broken", None, "1 2"),
            ("Other", None, "[1]!Rate"),
            ("Quoted", None, "'[1]D'!Rate"),
            ("Cell", None, "[1]D!A1"),
            ("Table", None, "[1]!T[Qty]"),
            ("Local", Some(0), "2"),
            ("Uses", None, "Local"),
        ]);
        let names = Names::new(sheets(), &names, Vec::new());
        for (unchanged, as_error) in [
            ("Nope", "#NAME?"),
            ("Local", "#NAME?"),
            // A name of the workbook does not see those of a sheet.
            ("Uses", "#NAME?"),
            ("Nowhere!Rate", "#NAME?"),
            ("Jan:Mar!A1", "#REF!"),
            ("SUM([Qty],-Sales[Qty])", "SUM(#REF!,-#REF!)"),
            ("LET(_xlpm.x,1,_xlpm.x+1)", "LET(_xlpm.x,1,_xlpm.x+1)"),
            (
                "_xlfn.LAMBDA(a,b,a+b)(Nope)",
                "_xlfn.LAMBDA(a,b,a+b)(#NAME?)",
            ),
        ] {
            let mut expr = resolved(&names, unchanged).unwrap();
            if unchanged != "Uses" {
                assert_eq!(expr, parse_formula(unchanged).unwrap());
            }
            unresolved_as_errors(&mut expr);
            assert_eq!(expr, parse_formula(as_error).unwrap(), "{unchanged}");
        }
        for (name, expected) in [
            ("D!Local", "2"),
            ("[0]!Rate", "D!$A$1"),
            ("'My Sheet'!Rate", "D!$A$1"),
        ] {
            let expected = parse_formula(expected).unwrap();
            assert_eq!(resolved(&names, name).unwrap(), expected, "{name}");
        }
        // Nobody knows what these are, so no error value takes their place.
        for name in ["Broken", "Other", "Quoted", "Cell", "Table"] {
            let mut expr = resolved(&names, name).unwrap();
            assert_eq!(expr, uncalculable(name));
            assert!(!unresolved_as_errors(&mut expr), "{name}");
        }
    }

    #[test]
    fn tables_give_the_cells_of_their_parts() {
        let table = |header_rows, totals_rows| TableArea {
            name: name_key("Sales"),
            sheet: 1,
            area: CellArea {
                min_col: 2,
                min_row: 1,
                max_col: 4,
                max_row: 5,
            },
            header_rows,
            totals_rows,
            columns: ["Name", "Qty", "a#b"]
                .map(name_key)
                .into_iter()
                .zip(0..)
                .collect(),
        };
        let full = Names::new(sheets(), &[], vec![table(1, 1)]);
        for (reference, expected) in [
            ("Sales[]", "C!$B$2:$D$4"),
            ("sales[qty]", "C!$C$2:$C$4"),
            ("Sales[#All]", "C!$B$1:$D$5"),
            ("Sales[[#Headers],[Qty]]", "C!$C$1"),
            ("Sales[[#Headers],[#Data],[a'#b]:[Qty]]", "C!$C$1:$D$4"),
            ("Sales[[#Data],[#Totals],[Name]]", "C!$B$2:$B$5"),
            ("Sales[#Totals]", "C!$B$5:$D$5"),
            ("[@Qty]", "C!$C$2"),
            ("[Qty]", "C!$C$2:$C$4"),
            ("Sales[Nope]", "Sales[Nope]"),
        ] {
            let expected = parse_formula(expected).unwrap();
            assert_eq!(resolved(&full, reference).unwrap(), expected, "{reference}");
        }
        let plain = Names::new(sheets(), &[], vec![table(0, 0)]);
        let data = parse_formula("C!$B$1:$D$5").unwrap();
        assert_eq!(resolved(&plain, "Sales[]").unwrap(), data);
        assert_eq!(resolved(&plain, "Sales[#Totals]").unwrap(), error("#REF!"));
        // Excel's result was not measured.
        let headers = parse_formula("Sales[#Headers]").unwrap();
        assert_eq!(resolved(&plain, "Sales[#Headers]").unwrap(), headers);
    }

    #[test]
    fn a_name_in_its_own_formula_stays() {
        let names = defined(&[
            ("Own", None, "Own+1"),
            ("First", None, "Second"),
            ("Second", None, "ABS(First)"),
            ("Twice", None, "Rate+Rate"),
            ("Rate", None, "2"),
        ]);
        let names = Names::new(sheets(), &names, Vec::new());
        let name_value = |formula: &str| Expr::NameValue(Box::new(parse_formula(formula).unwrap()));
        assert_eq!(resolved(&names, "Own").unwrap(), name_value("Own+1"));
        assert_eq!(resolved(&names, "First").unwrap(), name_value("ABS(First)"));
        assert_eq!(resolved(&names, "Twice").unwrap(), name_value("2+2"));
    }

    #[test]
    fn indirect_reads_only_names_of_one_reference() {
        let names = defined(&[
            ("Three", None, "D!$A$1:$A$3"),
            ("Chain", None, "Three"),
            ("Row", None, "D!$A1"),
            ("In", None, "(D!$A$1:$A$3)"),
            ("Loc", None, "D!$A$3"),
            ("Loc", Some(1), "C!$A$3"),
        ]);
        let names = Names::new(sheets(), &names, Vec::new());
        let budget = FormulaBudget::for_calculation(FormulaLimits::secure_default()).unwrap();
        for (name, sheet, text) in [
            ("three", 0, Some("D!$A$1:$A$3")),
            ("Row", 0, Some("D!$A1")),
            ("Loc", 0, Some("D!$A$3")),
            ("Loc", 1, Some("C!$A$3")),
            ("C!Loc", 0, Some("C!$A$3")),
            ("Chain", 0, None),
            ("In", 0, None),
            ("Nothing", 0, None),
        ] {
            let cells = names.cells_of(name, sheet, &budget).unwrap();
            assert_eq!(
                cells,
                text.map(|text| parse_formula(text).unwrap()),
                "{name}"
            );
        }
    }

    #[test]
    fn calls_of_names_call_their_formulas() {
        let names = defined(&[
            ("Inc", None, "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)"),
            (
                "Fac",
                None,
                "_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n<2,1,_xlpm.n*Fac(_xlpm.n-1)))",
            ),
            ("Ping", None, "_xlfn.LAMBDA(_xlpm.n,Pong(_xlpm.n-1))"),
            ("Pong", None, "_xlfn.LAMBDA(_xlpm.n,Ping(_xlpm.n-1))"),
        ]);
        let names = Names::new(sheets(), &names, Vec::new());
        for (formula, name) in [("Inc(2)", "INC"), ("Fac(5)", "FAC"), ("Ping(3)", "PING")] {
            let expr = resolved(&names, formula).unwrap();
            let Expr::Call { callee, args } = &expr else {
                panic!("{formula} is no call of an expression");
            };
            assert!(matches!(&**callee, Expr::NameValue(_)), "{formula}");
            assert_eq!(args.len(), 1);
            assert!(!format!("{expr:?}").contains(name), "{expr:?}");
        }
        let unknown = parse_formula("Dec(2)+SUM(1)").unwrap();
        assert_eq!(resolved(&names, "Dec(2)+SUM(1)").unwrap(), unknown);
    }

    #[test]
    fn long_chains_and_growing_names_stay_within_the_limits() {
        on_small_stack(|| {
            let chain = |count: usize, formula: &dyn Fn(String) -> String| {
                let name = |index: usize, value: String| DefinedName {
                    name: format!("Name_{index}"),
                    value,
                    ..DefinedName::default()
                };
                let mut names: Vec<_> = (0..count)
                    .map(|index| name(index, formula(format!("Name_{}", index + 1))))
                    .collect();
                names.push(name(count, "7".to_string()));
                names
            };
            let resolve = |names: &[DefinedName]| {
                resolved(&Names::new(sheets(), names, Vec::new()), "Name_0")
            };
            let links = chain(8_000, &|next| next);
            assert_eq!(resolve(&links).unwrap(), Expr::Number(7.0));
            let growing = chain(60, &|next| format!("{next}+{next}"));
            assert_eq!(dimension(resolve(&growing)), Some("node_count"));
            let nested = chain(200, &|next| format!("ABS({next})"));
            assert_eq!(dimension(resolve(&nested)), Some("nesting_depth"));
            let long = format!("1{}", "+1".repeat(500));
            resolve(&chain(1, &|_| long.clone())).unwrap().release();
        });
    }

    /// The texts of a name are copied into every formula that uses it.
    #[test]
    fn texts_of_names_count_each_time_they_are_copied() {
        let text = "x".repeat(1_000);
        let quoted = format!("\"{text}\"");
        let array = format!("{{1,\"{text}\"}}");
        let sheet = format!("'{text}'!$A$1");
        let function = format!("{text}(1)");
        let column = format!("Sales[{text}]*1");
        let names = defined(&[
            ("Text", None, &quoted),
            ("Array", None, &array),
            ("Sheet", None, &sheet),
            ("Function", None, &function),
            ("Column", None, &column),
            ("Plain", None, "D!$A$1+1"),
        ]);
        let names = Names::new(sheets(), &names, Vec::new());
        let limits = FormulaLimits {
            operation_input_bytes: 20_000,
            ..FormulaLimits::secure_default()
        };
        let count = |name: &str| {
            let budget = FormulaBudget::for_calculation(limits).unwrap();
            let resolve = |_: &usize| {
                let mut expr = Expr::Name(name.to_string());
                names.resolve(&mut expr, AT, &budget).is_ok()
            };
            (0..1_000).take_while(resolve).count()
        };
        // The formula of the name, which is parsed once, counts too.
        for name in ["Text", "Array", "Sheet", "Function"] {
            assert!((18..=20).contains(&count(name)), "{name}: {}", count(name));
        }
        // The tree holds the first and the last column.
        assert!((9..=10).contains(&count("Column")));
        assert_eq!(count("Plain"), 1_000);
    }

    #[test]
    fn a_nested_call_evaluates_each_argument_once() {
        let steps = |depth: usize| {
            let formula = format!("{}{{1,2}}{}", "SUM(1,".repeat(depth), ")".repeat(depth));
            let expr = parse_formula(&formula).unwrap();
            let provider = CellSnapshot::new("C".to_string());
            ARRAY_STEPS.set(0);
            let value = Evaluator::new(&provider).eval_array_formula(&expr, Mode::Cell);
            assert_eq!(value.unwrap(), CellValue::Number(3.0 + depth as f64));
            ARRAY_STEPS.get()
        };
        assert_eq!(steps(30) - steps(20), steps(20) - steps(10));
    }
}
