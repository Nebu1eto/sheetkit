//! Checks the calculation order against the evaluator: a formula must follow
//! every cell that evaluating it reads, whichever function reads the cell.

use std::cell::RefCell;
use std::collections::BTreeSet;

use crate::cell::CellValue;
use crate::error::Error;
use crate::formula::ast::Expr;
use crate::formula::budget::FormulaBudget;
use crate::formula::eval::{
    build_dependency_graph_from_parsed_with_budget, coerce_to_number, Calculation, CellCoord,
    CellDataProvider, Evaluator,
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

    /// An argument that is a reference: a cell, a range or an INDEX call, whose
    /// row and column numbers are constants or come from cells.
    fn reference(&mut self) -> String {
        match self.below(7) {
            0 | 1 => self.cell(),
            2 | 3 => self.range(),
            4 => self.fixed_selection(),
            5 => {
                let table = self.range();
                self.selection(&table)
            }
            _ => {
                let table = self.range();
                let inner = self.selection(&table);
                self.selection(&inner)
            }
        }
    }

    /// An INDEX call with constants.
    fn fixed_selection(&mut self) -> String {
        let table = self.range();
        let (row, col) = (self.below(3), self.below(3));
        match self.below(4) {
            0 => format!("INDEX({table},{row})"),
            1 => format!("INDEX(INDEX({table},0,{col}),{row},)"),
            _ => format!("INDEX({table},{row},{col})"),
        }
    }

    /// An OFFSET call with constants, alone or as the end of a range.
    fn fixed_offset(&mut self) -> String {
        let base = match self.below(4) {
            0 => self.range(),
            1 => self.fixed_selection(),
            _ => format!("B{}", 1 + self.below(6)),
        };
        let number = |rng: &mut Self| {
            ["0", "1", "-1", "1.9", "-0.5", "TRUE", ""][rng.below(7) as usize].to_string()
        };
        let (rows, cols) = (number(self), number(self));
        let size = |rng: &mut Self| ["", "1", "2", "-2", "0.5", "0"][rng.below(6) as usize];
        let offset = match self.below(3) {
            0 => format!("OFFSET({base},{rows},{cols})"),
            1 => format!("OFFSET({base},{rows},{cols},{})", size(self)),
            _ => format!("OFFSET({base},{rows},{cols},{},{})", size(self), size(self)),
        };
        match self.below(4) {
            0 => format!("(A1:OFFSET(B2,{rows},{cols}))"),
            1 => format!("OFFSET({offset},1,0)"),
            _ => offset,
        }
    }

    /// An INDEX call over `table` with any numbers.
    fn selection(&mut self, table: &str) -> String {
        let first = self.index_number();
        match self.below(3) {
            0 => format!("INDEX({table},{first})"),
            _ => format!("INDEX({table},{first},{})", self.index_number()),
        }
    }

    fn index_number(&mut self) -> String {
        match self.below(9) {
            0..=2 => self.below(4).to_string(),
            3 => ["", "-1", "-0.5", "(+2)", "TRUE", "\"1\""][self.below(6) as usize].to_string(),
            4 | 5 => self.cell(),
            6 => format!("{}+1", self.cell()),
            7 => "ROW(A2)".to_string(),
            _ => format!("ROWS({})-1", self.range()),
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

    /// An argument that only the array calculation evaluates.
    fn array_argument(&mut self, names: &[&str], depth: u32) -> String {
        match self.below(if depth == 0 { 10 } else { 13 }) {
            0 => "{1,2;3,1}".to_string(),
            1 => format!("({},{})", self.range(), self.reference()),
            2 => format!("({} {})", self.range(), self.range()),
            // Both ends on one sheet.
            3 => format!("A1:INDEX(A1:C6,{},2)", self.index_number()),
            4 => format!("({}:INDEX(B2:D5,{}))", "A2", self.cell()),
            5 => format!("{}*{}", self.range(), self.range()),
            6 => format!("IF({}>1,{})", self.range(), self.reference()),
            7 => format!("({})", self.range()),
            8 => self.reference(),
            9 => self.fixed_offset(),
            _ => {
                let name = names[self.below(names.len() as u64) as usize];
                let count = 1 + self.below(4);
                self.call_of(name, count, |rng| rng.array_argument(names, depth - 1))
            }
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
    let names: Vec<&str> = include_str!("functions/table.rs")
        .lines()
        .filter_map(|line| {
            let (name, rest) = line.trim().strip_prefix('"')?.split_once('"')?;
            rest.starts_with(" => ").then_some(name)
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

/// The value of `expr` over the values of `seed`, or `None` past a limit, and
/// the cells that evaluating it reads.
fn evaluate(expr: &Expr, seed: u64) -> (Option<CellValue>, BTreeSet<Cell>) {
    evaluate_as(expr, Calculation::Scalar, seed)
}

/// [`evaluate`] for a formula that is calculated as `calculation` tells.
fn evaluate_as(
    expr: &Expr,
    calculation: Calculation,
    seed: u64,
) -> (Option<CellValue>, BTreeSet<Cell>) {
    let provider = Recorder {
        seed,
        reads: RefCell::default(),
    };
    let mut evaluator = Evaluator::new(&provider);
    evaluator.set_position(3, 3);
    let value = match evaluator.eval_formula(expr, calculation) {
        Ok(value) => Some(value),
        Err(Error::ResourceLimitExceeded(_)) => None,
        Err(error) => panic!("{expr:?}: {error}"),
    };
    (value, provider.reads.into_inner())
}

/// Whether `expr` holds a SUMIF, AVERAGEIF, or LOOKUP call with an INDEX call of
/// which a row or column number is no constant and 0 over the values of `seed`.
/// Only such a number may select a larger shape than the order expects.
fn computes_a_whole_line(expr: &Expr, seed: u64) -> bool {
    let is_computed_zero = |number: &Expr| {
        functions::reads::constant(number).is_none()
            && evaluate(number, seed).0.is_some_and(|value| {
                coerce_to_number(&value).is_ok_and(|number| number.trunc() == 0.0)
            })
    };
    let selects = |mut arg: &Expr| {
        while let Some(args) = functions::lookup::index_arguments(arg) {
            if args[1..].iter().any(is_computed_zero) {
                return true;
            }
            arg = &args[0];
        }
        false
    };
    match expr {
        Expr::Function { name, args } => {
            let shape = match name.as_str() {
                "AVERAGEIF" | "SUMIF" => 0,
                "LOOKUP" => 1,
                _ => usize::MAX,
            };
            args.len() == 3 && shape < 3 && (selects(&args[shape]) || selects(&args[2]))
                || args.iter().any(|arg| computes_a_whole_line(arg, seed))
        }
        Expr::BinaryOp { left, right, .. } => {
            computes_a_whole_line(left, seed) || computes_a_whole_line(right, seed)
        }
        Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => {
            computes_a_whole_line(operand, seed)
        }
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
    let mut whole_lines = 0;
    for seed in 0..seeds() {
        for (index, name) in names.iter().enumerate() {
            for count in 0..=6 {
                let mut rng = Rng(seed * 10_000 + index as u64 * 10 + count);
                let formula = rng.call_of(name, count, |rng| match rng.below(2) {
                    0 => rng.reference(),
                    _ => rng.argument(&names, 1),
                });
                let expr = parse_formula(&formula).unwrap();
                let read = evaluate(&expr, seed).1;
                reads += read.len() as u64;
                let ordered = ordered_cells(&expr);
                if !read.is_subset(&ordered) {
                    // `calculate_all` calculates those cells when they are read.
                    if computes_a_whole_line(&expr, seed) {
                        whole_lines += 1;
                        continue;
                    }
                    let missed: Vec<_> = read.difference(&ordered).collect();
                    failures.push(format!("{formula} reads {missed:?}"));
                }
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
    assert!(reads > 100 * seeds(), "{reads}");
    assert!(whole_lines < seeds(), "{whole_lines}");
}

/// Whether `expr` holds a SUMIF, AVERAGEIF, or LOOKUP call in which a range that
/// is neither written out nor an INDEX call gives or takes a shape.
fn shapes_a_calculated_range(expr: &Expr) -> bool {
    let is_calculated = |arg: &Expr| {
        !matches!(arg, Expr::Range { .. } | Expr::CellRef(_))
            && functions::lookup::index_arguments(arg).is_none()
    };
    match expr {
        Expr::Function { name, args } => {
            let shape = match name.as_str() {
                "AVERAGEIF" | "SUMIF" => Some(0),
                "LOOKUP" => Some(1),
                _ => None,
            };
            shape.is_some_and(|shape| {
                args.len() == 3 && (is_calculated(&args[shape]) || is_calculated(&args[2]))
            }) || args.iter().any(shapes_a_calculated_range)
        }
        Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. } => {
            shapes_a_calculated_range(left) || shapes_a_calculated_range(right)
        }
        Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => shapes_a_calculated_range(operand),
        _ => false,
    }
}

/// The same for the array calculation, of every formula that takes it.
#[test]
fn array_calculations_follow_every_cell_that_they_read() {
    let names = function_names();
    let mut failures = Vec::new();
    let (mut arrays, mut whole_lines) = (0, 0);
    for seed in 0..seeds() {
        for (index, name) in names.iter().enumerate() {
            for count in 1..=4 {
                let mut rng = Rng(seed * 20_000 + index as u64 * 10 + count);
                let formula = rng.call_of(name, count, |rng| rng.array_argument(&names, 1));
                let expr = parse_formula(&formula).unwrap();
                for is_array in [false, true] {
                    let Some(calculation) = Calculation::of(&expr, is_array) else {
                        continue;
                    };
                    arrays += u64::from(calculation != Calculation::Scalar);
                    let read = evaluate_as(&expr, calculation, seed).1;
                    let ordered = ordered_cells(&expr);
                    if read.is_subset(&ordered) || shapes_a_calculated_range(&expr) {
                        continue;
                    }
                    if computes_a_whole_line(&expr, seed) {
                        whole_lines += 1;
                        continue;
                    }
                    let missed: Vec<_> = read.difference(&ordered).collect();
                    failures.push(format!("{formula} reads {missed:?}"));
                }
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
    assert!(arrays > 100 * seeds(), "{arrays}");
    assert!(whole_lines < 5 * seeds(), "{whole_lines}");
}

/// OFFSET with constants names its cells, and its first argument is not read.
#[test]
fn constant_offsets_follow_the_cells_that_they_give() {
    for case in 0..40 * seeds() {
        let mut rng = Rng(case);
        let offset = rng.fixed_offset();
        for name in ["SUM", "ROWS"] {
            let formula = format!("{name}({offset})");
            let expr = parse_formula(&formula).unwrap();
            let calculation = Calculation::of(&expr, false).unwrap();
            let mut read = BTreeSet::new();
            for seed in 0..10 {
                read.extend(evaluate_as(&expr, calculation, seed).1);
            }
            assert_eq!(read, ordered_cells(&expr), "{formula}");
        }
    }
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
            let formula = rng.call_of(name, count, |rng| match rng.below(3) {
                _ if position => rng.reference(),
                0 => rng.cell(),
                1 => rng.fixed_selection(),
                _ => rng.range(),
            });
            let expr = parse_formula(&formula).unwrap();
            let mut unread = ordered_cells(&expr);
            let mut fails = true;
            for seed in 0..20 {
                let (value, read) = evaluate(&expr, seed);
                fails &= matches!(value, Some(CellValue::Error(code)) if code != "#DIV/0!");
                unread.retain(|cell| !read.contains(cell));
            }
            // A constant outside the table of INDEX ends the call early.
            assert!(
                unread.is_empty() || fails,
                "{formula} does not read {unread:?}"
            );
        }
    }
}
