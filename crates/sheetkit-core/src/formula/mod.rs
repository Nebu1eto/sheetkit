//! Excel formula parser and evaluation engine.
//!
//! Parses formula strings into an AST representation and evaluates them
//! against cell data.

pub mod ast;
pub mod budget;
#[cfg(test)]
mod dependency_differential;
pub mod eval;
pub(crate) mod filled_cells;
pub mod functions;
pub(crate) mod names;
pub mod parser;
#[cfg(test)]
mod range_differential;
pub(crate) mod shared;
pub(crate) mod stored_names;
pub(crate) mod text_order;
pub(crate) mod value;

pub use ast::{BinaryOperator, CellReference, Expr, UnaryOperator};
pub use budget::{FormulaBudget, FormulaLimits};
pub use eval::{
    build_dependency_graph, evaluate, CellArea, CellCoord, CellDataProvider, CellSnapshot,
    Evaluator, OccupiedCells,
};
pub use parser::parse_formula;
