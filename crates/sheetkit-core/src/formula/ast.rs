//! AST types for parsed Excel formulas.

use std::ops::{Deref, DerefMut, Range};
use std::sync::Arc;

use crate::cell::CellValue;
use crate::formula::value::ArrayValue;

/// A parsed Excel formula expression.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum Expr {
    /// Numeric literal (e.g., 42, 3.14)
    Number(f64),
    /// String literal (e.g., "hello")
    String(String),
    /// Boolean literal (TRUE/FALSE)
    Bool(bool),
    /// Error literal (#N/A, #VALUE!, #REF!, #DIV/0!, #NUM!, #NAME?, #NULL!)
    Error(String),
    /// Defined name as written, with its sheet (e.g., Rate, Sheet1!Rate). The
    /// evaluator does not resolve names: the value is `#NAME?`.
    Name(String),
    /// Omitted function argument (e.g., the second argument in `IF(A1,,1)`)
    Missing,
    /// Cell reference (e.g., A1, $B$2)
    CellRef(CellReference),
    /// Range reference (e.g., A1:B10)
    Range {
        start: CellReference,
        end: CellReference,
    },
    /// Function call (e.g., SUM(A1:A10))
    Function { name: String, args: Vec<Expr> },
    /// Binary operation (e.g., A1 + B1)
    BinaryOp {
        op: BinaryOperator,
        left: Box<Expr>,
        right: Box<Expr>,
    },
    /// Unary operation (e.g., -A1, +5)
    UnaryOp {
        op: UnaryOperator,
        operand: Box<Expr>,
    },
    /// Parenthesized expression
    Paren(Box<Expr>),
    /// Array constant (e.g., {1,2;3,4})
    Array(ArrayConstant),
    /// Operator that combines references into a reference
    /// (e.g., A1:INDEX(B:B,2), A1:C3 B2:D4)
    ReferenceOp {
        op: ReferenceOperator,
        left: Box<Expr>,
        right: Box<Expr>,
    },
    /// Call of the function that an expression gives
    /// (e.g., LAMBDA(x,x+1)(2), Sheet1!Name(2))
    Call { callee: Box<Expr>, args: Vec<Expr> },
    /// Structured reference to the cells of a table
    /// (e.g., `Sales[Qty]`, `[@Qty]`, `Sales[[#Totals],[Qty]:[Price]]`)
    TableRef(Box<TableReference>),
    /// Reference to the same cells of several sheets (e.g., Jan:Mar!A1:B2)
    SheetSpan(Box<SheetSpan>),
    /// The formula that a defined name stands for, unless that is a single
    /// reference or constant. Excel calculates it as an array formula. The parser
    /// does not make this node.
    NameValue(Box<Expr>),
}

impl Expr {
    /// The error that stands in place of a reference: the code of an error
    /// literal, or `#NAME?` for a defined name.
    pub(crate) fn error_code(&self) -> Option<&str> {
        match self {
            Self::Error(code) => Some(code),
            Self::Name(_) => Some("#NAME?"),
            _ => None,
        }
    }

    /// Return `(nodes, nesting depth, binary-chain depth)` iteratively.
    ///
    /// Binary branches are tracked independently because the parser builds
    /// them as chains, those of reference operators too; function, call,
    /// unary, and parenthesized nodes consume the parser's nesting budget.
    /// Every element of an array constant counts as a node.
    pub(crate) fn structural_metrics(&self) -> (u64, u64, u64) {
        let mut nodes = 0_u64;
        let mut max_depth = 0_u64;
        let mut max_binary_chain = 0_u64;
        let mut stack = InlineStack::new((self, 0_u64, 0_u64));
        stack.push((self, 1_u64, 0_u64));

        while let Some((expr, depth, parent_binary_chain)) = stack.pop() {
            nodes = nodes.saturating_add(1);
            max_depth = max_depth.max(depth);
            match expr {
                Self::Function { args, .. } => {
                    for arg in args.iter().rev() {
                        stack.push((arg, depth.saturating_add(1), 0));
                    }
                }
                Self::BinaryOp { left, right, .. } => {
                    let chain = parent_binary_chain.saturating_add(1);
                    max_binary_chain = max_binary_chain.max(chain);
                    stack.push((right, depth, 0));
                    stack.push((left, depth, chain));
                }
                Self::UnaryOp { operand, .. } | Self::Paren(operand) | Self::NameValue(operand) => {
                    stack.push((operand, depth.saturating_add(1), 0));
                }
                Self::ReferenceOp { left, right, .. } => {
                    let chain = parent_binary_chain.saturating_add(1);
                    max_binary_chain = max_binary_chain.max(chain);
                    stack.push((right, depth, 0));
                    stack.push((left, depth, chain));
                }
                Self::Call { callee, args } => {
                    for arg in args.iter().rev() {
                        stack.push((arg, depth.saturating_add(1), 0));
                    }
                    stack.push((callee, depth.saturating_add(1), 0));
                }
                Self::Array(array) => {
                    nodes = nodes.saturating_add(array.values().len() as u64);
                }
                _ => {}
            }
        }

        (nodes, max_depth, max_binary_chain)
    }

    /// The number of nodes on the longest path from this one to a leaf, counted with a
    /// loop. It is how deep a recursive walk goes.
    pub(crate) fn levels(&self) -> u64 {
        let mut levels = 0;
        let mut stack = vec![(self, 1)];
        while let Some((expr, level)) = stack.pop() {
            levels = levels.max(level);
            let inner = level + 1;
            match expr {
                Self::Function { args, .. } => stack.extend(args.iter().map(|arg| (arg, inner))),
                Self::Call { callee, args } => {
                    stack.push((callee, inner));
                    stack.extend(args.iter().map(|arg| (arg, inner)));
                }
                Self::BinaryOp { left, right, .. } | Self::ReferenceOp { left, right, .. } => {
                    stack.push((left, inner));
                    stack.push((right, inner));
                }
                Self::UnaryOp { operand, .. } | Self::Paren(operand) | Self::NameValue(operand) => {
                    stack.push((operand, inner));
                }
                _ => {}
            }
        }
        levels
    }

    /// What this node is when SheetKit parses but does not calculate it, or
    /// `None` for any other node.
    pub(crate) fn uncalculated_node(&self) -> Option<&'static str> {
        match self {
            Self::Array(_) => Some("an array constant"),
            Self::ReferenceOp { .. } => Some("an operator between references"),
            Self::Call { .. } => Some("a call of an expression"),
            Self::TableRef(_) => Some("a structured reference"),
            Self::SheetSpan(_) => Some("a reference to several sheets"),
            Self::NameValue(_) => Some("the formula of a defined name"),
            _ => None,
        }
    }

    /// Drops the tree with a loop instead of the recursive drop glue.
    ///
    /// The glue recurses once per level, and a long `1+1+...` chain nests
    /// thousands of levels through its left operands; on WebAssembly that
    /// recursion runs on the engine's native stack, which can be far smaller
    /// than the trees the parser accepts. Operands that own no expressions
    /// are dropped in place, so a typical formula allocates nothing here.
    pub(crate) fn release(self) {
        let mut pending = Vec::new();
        let mut next = Some(self);
        while let Some(mut expr) = next.take().or_else(|| pending.pop()) {
            match &mut expr {
                Self::BinaryOp { left, right, .. } | Self::ReferenceOp { left, right, .. } => {
                    if owns_subtrees(right) {
                        pending.push(take_boxed(right));
                    }
                    next = Some(take_boxed(left));
                }
                Self::UnaryOp { operand, .. } | Self::Paren(operand) | Self::NameValue(operand) => {
                    next = Some(take_boxed(operand));
                }
                Self::Function { args, .. } if args.iter().any(owns_subtrees) => {
                    pending.append(args);
                }
                Self::Call { callee, args } => {
                    pending.append(args);
                    next = Some(take_boxed(callee));
                }
                _ => {}
            }
        }
    }
}

/// Whether dropping `expr` would recurse more than one level.
fn owns_subtrees(expr: &Expr) -> bool {
    match expr {
        Expr::BinaryOp { .. }
        | Expr::UnaryOp { .. }
        | Expr::Paren(_)
        | Expr::ReferenceOp { .. }
        | Expr::Call { .. }
        | Expr::NameValue(_) => true,
        Expr::Function { args, .. } => args.iter().any(|arg| {
            matches!(
                arg,
                Expr::BinaryOp { .. }
                    | Expr::UnaryOp { .. }
                    | Expr::Paren(_)
                    | Expr::Function { .. }
                    | Expr::ReferenceOp { .. }
                    | Expr::Call { .. }
                    | Expr::NameValue(_)
            )
        }),
        _ => false,
    }
}

/// Moves the expression out of `boxed`, leaving [`Expr::Missing`].
fn take_boxed(boxed: &mut Box<Expr>) -> Expr {
    std::mem::replace(&mut **boxed, Expr::Missing)
}

/// Values that own parsed expressions and can drop them without recursion.
pub(crate) trait ReleaseExprs {
    /// Releases every expression `self` owns with [`Expr::release`].
    fn release_exprs(&mut self);
}

impl ReleaseExprs for Expr {
    fn release_exprs(&mut self) {
        std::mem::replace(self, Expr::Missing).release();
    }
}

impl ReleaseExprs for Vec<Expr> {
    fn release_exprs(&mut self) {
        for expr in self.drain(..) {
            expr.release();
        }
    }
}

impl<K> ReleaseExprs for Vec<(K, Expr)> {
    fn release_exprs(&mut self) {
        for (_, expr) in self.drain(..) {
            expr.release();
        }
    }
}

/// Owner of parsed expressions that releases them with [`Expr::release`]
/// when dropped, on early returns too.
pub(crate) struct ReleaseOnDrop<T: ReleaseExprs>(pub(crate) T);

impl<T: ReleaseExprs> Deref for ReleaseOnDrop<T> {
    type Target = T;

    fn deref(&self) -> &T {
        &self.0
    }
}

impl<T: ReleaseExprs> DerefMut for ReleaseOnDrop<T> {
    fn deref_mut(&mut self) -> &mut T {
        &mut self.0
    }
}

impl<T: ReleaseExprs> Drop for ReleaseOnDrop<T> {
    fn drop(&mut self) {
        self.0.release_exprs();
    }
}

/// Entries an [`InlineStack`] holds before it spills to the heap.
const INLINE_STACK_ENTRIES: usize = 16;

/// LIFO work stack for iterative walks over an [`Expr`] that keeps typical
/// formulas off the heap and spills deeper traversals to a `Vec`.
pub(crate) struct InlineStack<T: Copy> {
    inline: [T; INLINE_STACK_ENTRIES],
    len: usize,
    spill: Vec<T>,
}

impl<T: Copy> InlineStack<T> {
    /// Returns an empty stack; `filler` only initializes unused slots.
    pub(crate) fn new(filler: T) -> Self {
        Self {
            inline: [filler; INLINE_STACK_ENTRIES],
            len: 0,
            spill: Vec::new(),
        }
    }

    pub(crate) fn push(&mut self, entry: T) {
        if self.spill.is_empty() && self.len < INLINE_STACK_ENTRIES {
            self.inline[self.len] = entry;
            self.len += 1;
        } else {
            self.spill.push(entry);
        }
    }

    pub(crate) fn pop(&mut self) -> Option<T> {
        if let Some(entry) = self.spill.pop() {
            return Some(entry);
        }
        if self.len == 0 {
            return None;
        }
        self.len -= 1;
        Some(self.inline[self.len])
    }
}

/// A cell reference with optional absolute markers.
#[derive(Debug, Clone, PartialEq)]
pub struct CellReference {
    /// Column name (e.g., "A", "AB")
    pub col: String,
    /// Row number (1-based)
    pub row: u32,
    /// True if column is absolute ($A)
    pub abs_col: bool,
    /// True if row is absolute ($1)
    pub abs_row: bool,
    /// Optional sheet name (e.g., Sheet1!A1)
    pub sheet: Option<String>,
}

/// A structured reference to the cells of a table.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub struct TableReference {
    /// The name of the table, or `None` for the table that holds the formula.
    pub table: Option<String>,
    /// The rows of the table.
    pub rows: TableRows,
    /// The first and the last column, the same for one column, or `None` for
    /// every column. The names are without the apostrophes that escape them.
    pub columns: Option<(String, String)>,
}

/// The rows of a table that a [`TableReference`] names.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum TableRows {
    /// The whole table (#All)
    All,
    /// The rows between the headers and the totals (#Data, or none named)
    Data,
    /// The header row (#Headers)
    Headers,
    /// The totals row (#Totals)
    Totals,
    /// The headers and the data
    HeadersAndData,
    /// The data and the totals
    DataAndTotals,
    /// The row of the formula (#This Row, @)
    ThisRow,
}

/// A reference to the same cells of every sheet from one to another.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct SheetSpan {
    /// The sheet written first.
    pub first: String,
    /// The sheet written last.
    pub last: String,
    /// The first cell on each sheet. It names no sheet itself.
    pub start: CellReference,
    /// The last cell on each sheet, which is `start` for one cell.
    pub end: CellReference,
    /// The sheets of the workbook and which of them are in the span.
    sheets: Option<(Arc<[String]>, Range<usize>)>,
}

impl SheetSpan {
    pub(crate) fn new(
        first: String,
        last: String,
        start: CellReference,
        end: CellReference,
    ) -> Self {
        Self {
            first,
            last,
            start,
            end,
            sheets: None,
        }
    }

    /// Records that the span consists of `range` of `sheets`, the sheets of the
    /// workbook in their order.
    pub(crate) fn resolve(&mut self, sheets: Arc<[String]>, range: Range<usize>) {
        self.sheets = Some((sheets, range));
    }

    /// The sheets of the span in the order of the workbook, or `None` before
    /// they are looked up there.
    pub(crate) fn sheets(&self) -> Option<&[String]> {
        let (sheets, range) = self.sheets.as_ref()?;
        sheets.get(range.clone())
    }
}

/// Binary operators.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BinaryOperator {
    /// Addition (+)
    Add,
    /// Subtraction (-)
    Sub,
    /// Multiplication (*)
    Mul,
    /// Division (/)
    Div,
    /// Exponentiation (^)
    Pow,
    /// Concatenation (&)
    Concat,
    /// Equal (=)
    Eq,
    /// Not equal (<>)
    Ne,
    /// Less than (<)
    Lt,
    /// Less than or equal (<=)
    Le,
    /// Greater than (>)
    Gt,
    /// Greater than or equal (>=)
    Ge,
}

/// Unary operators.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum UnaryOperator {
    /// Negation (-)
    Neg,
    /// Positive (+)
    Pos,
    /// Percent (%)
    Percent,
}

/// Operators between references whose result is a reference, from the one that
/// binds tightest.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum ReferenceOperator {
    /// The smallest range that holds both operands (:)
    Range,
    /// The cells that both operands share (space)
    Intersection,
    /// The areas of both operands (, outside the arguments of a call)
    Union,
}

/// An array constant: numbers, text, logical values, and error values in rows
/// of equal length. It holds at least one value.
#[derive(Debug, Clone, PartialEq)]
pub struct ArrayConstant(ArrayValue);

impl ArrayConstant {
    /// Returns the array of `values`, row by row, or `None` when they do not
    /// fill rows of `columns` values or there are none.
    pub(crate) fn new(columns: usize, values: Vec<CellValue>) -> Option<Self> {
        let rows = values.len().checked_div(columns)?;
        ArrayValue::new(rows, columns, values).map(Self)
    }

    /// The constant that stands for `array`, an argument that the evaluator has
    /// calculated.
    pub(crate) fn of(array: ArrayValue) -> Self {
        Self(array)
    }

    pub(crate) fn value(&self) -> &ArrayValue {
        &self.0
    }

    /// The number of rows.
    pub fn rows(&self) -> usize {
        self.0.rows()
    }

    /// The number of columns.
    pub fn columns(&self) -> usize {
        self.0.columns()
    }

    /// The values, row by row: [`CellValue::Number`], [`CellValue::String`],
    /// [`CellValue::Bool`], or [`CellValue::Error`].
    pub fn values(&self) -> &[CellValue] {
        self.0.values()
    }
}
