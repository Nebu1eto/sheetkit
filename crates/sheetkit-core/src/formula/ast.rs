//! AST types for parsed Excel formulas.

use std::ops::{Deref, DerefMut};

/// A parsed Excel formula expression.
#[derive(Debug, Clone, PartialEq)]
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
    /// them as chains; function, unary, and parenthesized nodes consume the
    /// parser's nesting budget.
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
                Self::UnaryOp { operand, .. } | Self::Paren(operand) => {
                    stack.push((operand, depth.saturating_add(1), 0));
                }
                _ => {}
            }
        }

        (nodes, max_depth, max_binary_chain)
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
                Self::BinaryOp { left, right, .. } => {
                    if owns_subtrees(right) {
                        pending.push(take_boxed(right));
                    }
                    next = Some(take_boxed(left));
                }
                Self::UnaryOp { operand, .. } | Self::Paren(operand) => {
                    next = Some(take_boxed(operand));
                }
                Self::Function { args, .. } if args.iter().any(owns_subtrees) => {
                    pending.append(args);
                }
                _ => {}
            }
        }
    }
}

/// Whether dropping `expr` would recurse more than one level.
fn owns_subtrees(expr: &Expr) -> bool {
    match expr {
        Expr::BinaryOp { .. } | Expr::UnaryOp { .. } | Expr::Paren(_) => true,
        Expr::Function { args, .. } => args.iter().any(|arg| {
            matches!(
                arg,
                Expr::BinaryOp { .. }
                    | Expr::UnaryOp { .. }
                    | Expr::Paren(_)
                    | Expr::Function { .. }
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
