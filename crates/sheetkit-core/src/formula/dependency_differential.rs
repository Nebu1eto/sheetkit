//! Checks the calculation order against the evaluator: a formula must follow
//! every cell that evaluating it reads, whichever function reads the cell.

use std::cell::RefCell;
use std::collections::BTreeSet;

use crate::cell::CellValue;
use crate::error::Error;
use crate::formula::ast::Expr;
use crate::formula::budget::FormulaBudget;
use crate::formula::eval::{
    build_dependency_graph_from_parsed_with_budget, CellCoord, CellDataProvider, Evaluator,
};
use crate::formula::functions;
use crate::formula::parser::parse_formula;

/// Column, row, and whether the cell is on the other sheet.
type Cell = (bool, u32, u32);

/// Records every read and answers it with a value made from the seed and the
/// position.
struct Recorder {
    seed: u64,
    reads: RefCell<BTreeSet<Cell>>,
}

impl CellDataProvider for Recorder {
    fn get_cell(&self, sheet: &str, col: u32, row: u32) -> CellValue {
        let cell = (sheet == "Other", col, row);
        self.reads.borrow_mut().insert(cell);
        let mut rng = Rng(self.seed ^ u64::from(row * 64 + col * 2 + u32::from(cell.0)));
        match rng.below(12) {
            0 => CellValue::Empty,
            1 => CellValue::Bool(rng.below(2) == 1),
            2 => CellValue::String("1".to_string()),
            3 => CellValue::String("a".to_string()),
            4 => CellValue::Number(45_000.0),
            _ => CellValue::Number(rng.below(6) as f64),
        }
    }

    fn current_sheet(&self) -> &str {
        "Sheet1"
    }
}

/// splitmix64.
struct Rng(u64);

impl Rng {
    fn below(&mut self, bound: u64) -> u64 {
        self.0 = self.0.wrapping_add(0x9e37_79b9_7f4a_7c15);
        let mut mixed = self.0;
        mixed = (mixed ^ (mixed >> 30)).wrapping_mul(0xbf58_476d_1ce4_e5b9);
        mixed = (mixed ^ (mixed >> 27)).wrapping_mul(0x94d0_49bb_1331_11eb);
        (mixed ^ (mixed >> 31)) % bound
    }

    fn cell(&mut self) -> String {
        let sheet = ["", "", "", "Other!"][self.below(4) as usize];
        format!("{sheet}{}{}", self.column(), 1 + self.below(6))
    }

    fn column(&mut self) -> char {
        ['A', 'B', 'C', 'D', 'E'][self.below(5) as usize]
    }

    fn range(&mut self) -> String {
        format!("{}:{}{}", self.cell(), self.column(), 1 + self.below(6))
    }

    /// An argument that is a reference: a cell, a range or an INDEX call.
    fn reference(&mut self) -> String {
        match self.below(6) {
            0 | 1 => self.cell(),
            2 | 3 => self.range(),
            4 => format!(
                "INDEX({},{},{})",
                self.range(),
                self.below(3),
                self.below(3)
            ),
            _ => format!("INDEX(INDEX({},0,1),{})", self.range(), self.cell()),
        }
    }

    fn argument(&mut self, names: &[&str], depth: u32) -> String {
        match self.below(if depth == 0 { 14 } else { 17 }) {
            0..=6 => self.reference(),
            7 => self.below(4).to_string(),
            8 => ["\">1\"", "TRUE", "", "#N/A", "Rate"][self.below(5) as usize].to_string(),
            9 => format!("({})", self.reference()),
            10 => format!("-{}", self.cell()),
            11 => format!(
                "IF({},{},{})",
                self.cell(),
                self.reference(),
                self.reference()
            ),
            12 => format!(
                "CHOOSE({},{},{})",
                1 + self.below(2),
                self.range(),
                self.cell()
            ),
            13 => format!("{}&{}", self.cell(), self.range()),
            _ => self.call(names, depth - 1),
        }
    }

    fn call(&mut self, names: &[&str], depth: u32) -> String {
        let name = names[self.below(names.len() as u64) as usize];
        let count = self.below(7);
        self.call_of(name, count, |rng| rng.argument(names, depth))
    }

    fn call_of(
        &mut self,
        name: &str,
        count: u64,
        mut argument: impl FnMut(&mut Self) -> String,
    ) -> String {
        let args: Vec<String> = (0..count).map(|_| argument(self)).collect();
        format!("{name}({})", args.join(","))
    }
}

/// The names of all built-in functions, from the table that resolves them.
fn function_names() -> Vec<&'static str> {
    let names: Vec<&str> = include_str!("functions/mod.rs")
        .lines()
        .filter_map(|line| {
            let (name, rest) = line.trim().strip_prefix('"')?.split_once('"')?;
            rest.starts_with(" => Some(").then_some(name)
        })
        .collect();
    assert!(names.len() > 150, "{}", names.len());
    for name in &names {
        assert!(functions::builtin(name).is_some(), "{name}");
    }
    names
}

/// The cells that must be calculated before a formula on Sheet1.
fn ordered_cells(expr: &Expr) -> BTreeSet<Cell> {
    let own = CellCoord {
        sheet: "Sheet1".to_string(),
        col: 9,
        row: 9,
    };
    let budget = FormulaBudget::secure_calculation();
    let graph =
        build_dependency_graph_from_parsed_with_budget(&[(own.clone(), expr.clone())], &budget)
            .unwrap();
    graph[&own]
        .iter()
        .map(|cell| (cell.sheet == "Other", cell.col, cell.row))
        .collect()
}

/// The cells that evaluating `expr` reads, over the values of `seed`.
fn read_cells(expr: &Expr, seed: u64) -> BTreeSet<Cell> {
    let provider = Recorder {
        seed,
        reads: RefCell::default(),
    };
    let mut evaluator = Evaluator::new(&provider);
    evaluator.set_position(3, 3);
    match evaluator.eval_expr(expr) {
        Ok(_) | Err(Error::ResourceLimitExceeded(_)) => {}
        Err(error) => panic!("{expr:?}: {error}"),
    }
    provider.reads.into_inner()
}

/// Whether `expr` holds a SUMIF or AVERAGEIF call whose value range depends on
/// the numbers of an INDEX call.
fn selects_a_value_range(expr: &Expr) -> bool {
    match expr {
        Expr::Function { name, args } => {
            let selected = |index| functions::lookup::is_selected_range(&args[index]);
            matches!(name.as_str(), "AVERAGEIF" | "SUMIF")
                && args.len() == 3
                && (selected(0) || selected(2))
                || args.iter().any(selects_a_value_range)
        }
        Expr::BinaryOp { left, right, .. } => {
            selects_a_value_range(left) || selects_a_value_range(right)
        }
        Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => selects_a_value_range(operand),
        _ => false,
    }
}

fn seeds() -> u64 {
    std::env::var("SHEETKIT_DIFF_CASES")
        .ok()
        .and_then(|value| value.parse().ok())
        .unwrap_or(25)
}

#[test]
fn formulas_follow_every_cell_that_a_function_reads() {
    let names = function_names();
    let mut failures = Vec::new();
    let mut reads = 0;
    for seed in 0..seeds() {
        for (index, name) in names.iter().enumerate() {
            for count in 0..=6 {
                let mut rng = Rng(seed * 10_000 + index as u64 * 10 + count);
                let formula = rng.call_of(name, count, |rng| match rng.below(2) {
                    0 => rng.reference(),
                    _ => rng.argument(&names, 1),
                });
                let expr = parse_formula(&formula).unwrap();
                let read = read_cells(&expr, seed);
                reads += read.len() as u64;
                let ordered = ordered_cells(&expr);
                if !read.is_subset(&ordered) && !selects_a_value_range(&expr) {
                    let missed: Vec<_> = read.difference(&ordered).collect();
                    failures.push(format!("{formula} reads {missed:?}"));
                }
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
    assert!(reads > 100 * seeds(), "{reads}");
}

/// A cell that is never read would only make cycles of formulas without one.
/// Functions that can stop early, such as IF, and those that take one value
/// may list more cells than one evaluation reads.
#[test]
fn functions_over_ranges_follow_no_other_cells() {
    let mut calls: Vec<(&str, u64)> = vec![
        ("AVERAGEIF", 2),
        ("AVERAGEIF", 3),
        ("AVERAGEIFS", 3),
        ("COLUMN", 1),
        ("COLUMNS", 1),
        ("COUNTIF", 2),
        ("COUNTIFS", 4),
        ("ROW", 1),
        ("ROWS", 1),
        ("SUMIF", 2),
        ("SUMIF", 3),
        ("SUMIFS", 5),
    ];
    for name in [
        "AND",
        "AVERAGE",
        "COUNT",
        "COUNTA",
        "COUNTBLANK",
        "MAX",
        "MEDIAN",
        "MIN",
        "MODE",
        "OR",
        "PRODUCT",
        "SUM",
        "XOR",
    ] {
        calls.push((name, 1));
    }
    for (index, (name, count)) in calls.into_iter().enumerate() {
        for case in 0..seeds() {
            let mut rng = Rng(case * 1_000 + index as u64);
            let position = matches!(name, "COLUMN" | "COLUMNS" | "ROW" | "ROWS");
            let formula = rng.call_of(name, count, |rng| match rng.below(2) {
                _ if position => rng.reference(),
                0 => rng.cell(),
                _ => rng.range(),
            });
            let expr = parse_formula(&formula).unwrap();
            let mut unread = ordered_cells(&expr);
            for seed in 0..20 {
                let read = read_cells(&expr, seed);
                unread.retain(|cell| !read.contains(cell));
            }
            assert!(unread.is_empty(), "{formula} does not read {unread:?}");
        }
    }
}
