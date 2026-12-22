//! Workbook data features: pivot tables, sparklines, formula calculation,
//! document properties and slicers, one child module per family.

use super::*;

mod calc;
mod doc_props;
mod pivot;
mod slicer;
mod sparkline;
#[cfg(test)]
mod tests;
