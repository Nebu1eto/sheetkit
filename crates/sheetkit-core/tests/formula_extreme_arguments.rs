//! Every built-in function with numbers at the ends of the range: each call has to end
//! soon, without a panic, and with numbers that a cell can hold.

use std::panic::{catch_unwind, AssertUnwindSafe};
use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::{Arc, Mutex};
use std::thread;
use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;

const SHEET: &str = "Sheet1";

/// How long one call may take: far more than any needs, also without optimization and
/// on a busy machine.
const LONGEST_CALL: Duration = Duration::from_secs(10);

/// Threads that evaluate.
const WORKERS: usize = 4;

/// The numbers for every position. Loops that count up to [`LARGE_COUNT`] end, but not
/// soon.
const EXTREMES: [&str; 26] = [
    "0",
    "-0",
    "5E-324",
    "-5E-324",
    "1E-307",
    "-1E-307",
    "1E-300",
    "-1E-300",
    "1E-16",
    "-1E-16",
    "0.5",
    "-0.5",
    "1",
    "-1",
    "2",
    "-2",
    "1E15",
    "-1E15",
    "1E300",
    "-1E300",
    "1.79E308",
    "-1.79E308",
    LARGE_COUNT,
    "-2147483648",
    "9007199254740992",
    "-9007199254740992",
];

/// The most that a counter of 32 bits holds, and one more.
const LARGE_COUNT: &str = "2147483648";

/// Calls with ordinary arguments, in which every number is replaced in turn, for
/// functions with more than three parameters, lists, or dates.
const CALLS: &[&str] = &[
    "ACCRINT(39508,39691,39569,0.1,1000,2,0,1)",
    "ACCRINTM(39539,39614,0.1,1000,3)",
    "ADDRESS(2,3,1,1)",
    "AGGREGATE(14,6,{1,2,3},2)",
    "AMORDEGRC(2400,39679,39813,300,1,0.15,1)",
    "AMORLINC(2400,39679,39813,300,1,0.15,1)",
    "BETA.DIST(2,8,10,1,1,3)",
    "BETA.INV(0.685,8,10,1,3)",
    "BETADIST(2,8,10,1,3)",
    "BINOM.DIST(6,10,0.5,1)",
    "BINOM.DIST(60,1000,0.05,0)",
    "BINOM.DIST.RANGE(60,0.75,45,50)",
    "BINOM.INV(100,0.5,0.4)",
    "BITLSHIFT(4,2)",
    "CEILING.MATH(24.3,5,1)",
    "CHISQ.DIST(6,30,1)",
    "CHISQ.INV(0.4,30)",
    "CHISQ.TEST({1,2;3,4},{2,2;3,3})",
    "CHOOSE(2,1,2,3)",
    "CHOOSECOLS({1,2;3,4},1,2)",
    "CHOOSEROWS({1,2;3,4},1,2)",
    "COMPLEX(3,4)",
    "CONVERT(1,\"m\",\"ft\")",
    "CONVERT(1,\"Ym\",\"yin\")",
    "CORREL({1,2,3},{3,4,6})",
    "COUPDAYS(39107,39767,2,1)",
    "COUPNCD(39107,39767,2,1)",
    "COUPNUM(39107,39767,2,1)",
    "COUPPCD(39107,39767,2,1)",
    "CUMIPMT(0.01,12,1000,1,12,0)",
    "CUMPRINC(0.01,12,1000,1,12,0)",
    "DATE(2024,2,29)",
    "DATEDIF(39107,39767,\"md\")",
    "DAYS360(39107,39767,1)",
    "DB(1000,100,6,2,7)",
    "DDB(1000,100,6,2,2)",
    "DISC(39107,39248,97.975,100,1)",
    "DROP({1,2;3,4},1,1)",
    "DURATION(44197,46023,0.05,0.06,2,1)",
    "EXPAND({1,2},3,3,0)",
    "F.DIST(15,6,40,1)",
    "F.INV(0.01,6,40)",
    "F.TEST({1,2,3},{3,4,6})",
    "FIXED(1234.567,2,0)",
    "FLOOR.MATH(24.3,5,1)",
    "FORECAST(3,{1,2,3},{3,4,6})",
    "FORECAST.LINEAR(3,{1,2,3},{3,4,6})",
    "FREQUENCY({1,2,3},{1,2})",
    "FV(0.01,10,-100,-1000,1)",
    "FVSCHEDULE(1,{0.09,0.11,0.1})",
    "GAMMA.DIST(10,90,2,1)",
    "GAMMA.INV(0.07,90,2)",
    "GROWTH({1,2,4},{1,2,3},{4,5},1)",
    "HLOOKUP(2,{1,2;3,4},2,1)",
    "HYPGEOM.DIST(1,4,8,20,1)",
    "HYPGEOM.DIST(100,400,800,2000,1)",
    "HYPGEOMDIST(1,4,8,20)",
    "INDEX({1,2;3,4},1,2)",
    "INTERCEPT({1,2,3},{3,4,6})",
    "INTRATE(39493,39583,1000000,1014420,2)",
    "IPMT(0.1,1,3,800,0,1)",
    "IRR({-100,60,70},0.1)",
    "ISPMT(0.1,1,3,800)",
    "LARGE({3,1,2},2)",
    "LINEST({1,2,4},{1,2,3},1,1)",
    "LOGEST({1,2,4},{1,2,3},1,1)",
    "LOGNORM.DIST(4,3.5,1.2,1)",
    "LOOKUP(2,{1,2,3},{4,5,6})",
    "MATCH(2,{1,2,3},1)",
    "MDETERM({1,2;3,4})",
    "MDURATION(44197,46023,0.05,0.06,2,1)",
    "MINVERSE({1,2;3,4})",
    "MIRR({-100,60,70},0.1,0.12)",
    "MMULT({1,2;3,4},{1,2;3,4})",
    "MODE.MULT({1,2,2,3,3})",
    "MUNIT(2)",
    "NEGBINOM.DIST(100,5,0.25,1)",
    "NETWORKDAYS(39107,39767,39110)",
    "NETWORKDAYS.INTL(39107,39767,11,{39110})",
    "NORM.DIST(42,40,1.5,1)",
    "NPER(0.01,-100,1000,0,1)",
    "NPV(0.1,-100,60,70)",
    "ODDFPRICE(39763,44256,39736,39873,0.0785,0.0625,100,2,1)",
    "ODDFYIELD(39763,44256,39736,39873,0.0575,84.5,100,2,0)",
    "ODDLPRICE(39485,39614,39370,0.0375,0.0405,100,2,0)",
    "ODDLYIELD(39558,39614,39440,0.0375,99.875,100,2,0)",
    "PEARSON({1,2,3},{3,4,6})",
    "PERCENTILE({3,1,2},0.3)",
    "PERCENTILE.EXC({3,1,2},0.3)",
    "PERCENTRANK({1,2,3},2,3)",
    "PERCENTRANK.EXC({1,2,3},2,3)",
    "PMT(0.01,10,1000,0,1)",
    "POISSON.DIST(20,50,1)",
    "PPMT(0.1,1,3,800,0,1)",
    "PRICE(44197,46023,0.05,0.06,100,2,1)",
    "PRICEDISC(39493,39508,0.0525,100,2)",
    "PRICEMAT(39493,39551,39399,0.061,0.061,0)",
    "PROB({0,1,2,3},{0.2,0.3,0.1,0.4},1,3)",
    "PV(0.01,10,-100,1000,1)",
    "RANDARRAY(2,2,0,1,1)",
    "RANK.AVG(2,Z1:Z3,1)",
    "RATE(10,-100,800,0,0,0.1)",
    "RECEIVED(39493,39583,1000000,0.0575,2)",
    "REPLACE(\"abc\",1,1,\"x\")",
    "RSQ({1,2,3},{3,4,6})",
    "SEQUENCE(2,2,1,1)",
    "SERIESSUM(2,0,2,{1,2,3})",
    "SLOPE({1,2,3},{3,4,6})",
    "SMALL({3,1,2},2)",
    "SORT({3,1,2},1,1,1)",
    "SORTBY({3,1,2},{1,2,3},1)",
    "STDEV({1,2,3})",
    "STEYX({1,2,3},{3,4,7})",
    "SUBSTITUTE(\"aaa\",\"a\",\"b\",2)",
    "SUBTOTAL(9,Z1:Z3)",
    "SUMPRODUCT({1,2,3},{3,4,6})",
    "SUMX2MY2({1,2,3},{3,4,6})",
    "SUMXMY2({1,2,3},{3,4,6})",
    "SYD(30000,7500,10,2)",
    "T.DIST(2,60,1)",
    "T.INV(0.3,60)",
    "T.TEST({1,2,3},{3,4,6},2,1)",
    "T.TEST({1,2,3},{3,4,6},2,3)",
    "TAKE({1,2;3,4},1,1)",
    "TBILLEQ(39538,39600,0.0914)",
    "TBILLPRICE(39538,39600,0.09)",
    "TBILLYIELD(39538,39600,98.45)",
    "TDIST(2,60,2)",
    "TEXT(1234.567,\"# ?/?\")",
    "TEXT(1234.567,\"# ????/????\")",
    "TEXT(1234.567,\"0 1/????\")",
    "TEXT(1234.567,\"#,##0.00;[Red]-0%;0.0E+0\")",
    "TEXT(1234.567,\"##0.0E+0\")",
    "TEXT(1234.567,\"yyyy-mm-dd hh:mm:ss.000\")",
    "TEXT(1234.567,\"[h]:mm:ss\")",
    "TEXT(1234.567,\"[ss].00\")",
    "TEXT(1234.567,\"General\")",
    "TIME(12,30,15)",
    "TREND({1,2,4},{1,2,3},{4,5},1)",
    "TRIMMEAN({1,2,3,4,5},0.4)",
    "TRUNC(1234.567,-2)",
    "UNIQUE({1,2,2},1,1)",
    "VDB(2400,300,10,0.5,3,1.5,0)",
    "VDB(2400,300,10,0.5,3,1.5,1)",
    "VLOOKUP(2,{1,2;3,4},2,1)",
    "WEEKNUM(39107,21)",
    "WEIBULL.DIST(105,20,100,1)",
    "WORKDAY(39107,30,39110)",
    "WORKDAY.INTL(39107,30,11,{39110})",
    "WRAPCOLS({1,2,3},2,0)",
    "WRAPROWS({1,2,3},2,0)",
    "XIRR({-100,60,70},{39107,39207,39307},0.1)",
    "XLOOKUP(2,{1,2,3},{4,5,6},0,1,1)",
    "XMATCH(2,{1,2,3},1,1)",
    "XNPV(0.1,{-100,60,70},{39107,39207,39307})",
    "YEARFRAC(39107,39767,1)",
    "YIELD(44197,46023,0.05,95,100,2,1)",
    "YIELD(44197,44297,0.05,95,100,2,1)",
    "YIELDDISC(39493,39508,99.795,100,2)",
    "YIELDMAT(39522,39755,39394,0.0625,100.0123,0)",
    "Z.TEST({1,2,3},2,1)",
];

/// The names in the function tables, read from their source.
fn function_names() -> Vec<String> {
    let directory = concat!(env!("CARGO_MANIFEST_DIR"), "/src/formula/functions");
    let mut names = Vec::new();
    for entry in std::fs::read_dir(directory).unwrap() {
        let path = entry.unwrap().path();
        if path.extension().is_none_or(|extension| extension != "rs") {
            continue;
        }
        for line in std::fs::read_to_string(&path).unwrap().lines() {
            let arm = line.trim_start().strip_prefix('"');
            let Some((name, rest)) = arm.and_then(|arm| arm.split_once('"')) else {
                continue;
            };
            let is_name = name.starts_with(|c: char| c.is_ascii_uppercase())
                && name
                    .chars()
                    .all(|c| c.is_ascii_uppercase() || c.is_ascii_digit() || c == '.');
            if is_name && rest.trim_start().starts_with("=>") {
                names.push(name.to_string());
            }
        }
    }
    names.sort();
    names.dedup();
    names
}

/// The calls of the function `name` with one to three arguments. Those with two hold every
/// pair of numbers, and those with three every pair in every two positions.
fn calls_of(name: &str) -> Vec<String> {
    let mut calls = Vec::new();
    let count = EXTREMES.len();
    for (row, x) in EXTREMES.iter().enumerate() {
        calls.push(format!("{name}({x})"));
        // Column A holds the numbers.
        calls.push(format!("{name}(A{})", row + 1));
        calls.push(format!("{name}({{1,{x};3,4}})"));
        for (column, y) in EXTREMES.iter().enumerate() {
            let z = EXTREMES[(row + column) % count];
            calls.push(format!("{name}({x},{y})"));
            calls.push(format!("{name}({x},{y},{z})"));
            if (row + column) % 5 == 0 {
                calls.push(format!("{name}({{1,{x},{z}}},{y})"));
                calls.push(format!("{name}({y},{{1,{x},{z}}})"));
                calls.push(format!("{name}({{{x},2,{y}}},{{3,{z},4}})"));
            }
        }
    }
    calls
}

/// The places of the numbers in `call`, without those in names, cells, and texts.
fn numbers_in(call: &str) -> Vec<std::ops::Range<usize>> {
    let bytes = call.as_bytes();
    let mut places = Vec::new();
    let mut in_text = false;
    let mut at = 0;
    while at < bytes.len() {
        in_text ^= bytes[at] == b'"';
        let is_start = !in_text && matches!(bytes[at], b'(' | b',' | b';' | b'{');
        at += 1;
        let length = call[at..]
            .bytes()
            .take_while(|byte| matches!(byte, b'0'..=b'9' | b'.' | b'-'))
            .count();
        if is_start && length > 0 {
            places.push(at..at + length);
            at += length;
        }
    }
    places
}

/// `call` with every number replaced in turn, and with every two of them replaced.
fn variants(call: &str) -> Vec<String> {
    let places = numbers_in(call);
    assert!(!places.is_empty(), "{call}");
    let mut calls = vec![call.to_string()];
    for (index, second) in places.iter().enumerate() {
        for (row, x) in EXTREMES.iter().enumerate() {
            let mut one = call.to_string();
            one.replace_range(second.clone(), x);
            for (other, first) in places[..index].iter().enumerate() {
                let y = EXTREMES[(row * 7 + other * 3 + index) % EXTREMES.len()];
                let mut two = one.clone();
                two.replace_range(first.clone(), y);
                calls.push(two);
            }
            calls.push(one);
        }
    }
    calls
}

/// A workbook with the numbers in column A and 1, 2, 3 in Z1:Z3.
fn workbook() -> Workbook {
    let mut workbook = Workbook::new();
    for (row, number) in (1..).zip(EXTREMES) {
        let number: f64 = number.parse().unwrap();
        workbook
            .set_cell_value(SHEET, &format!("A{row}"), number)
            .unwrap();
    }
    for row in 1..=3 {
        workbook
            .set_cell_value(SHEET, &format!("Z{row}"), f64::from(row))
            .unwrap();
    }
    workbook
}

/// What is wrong with the result of `formula`, if anything.
///
/// A new workbook has no limits, so that a loop which only a limit ends runs on here.
/// Only the calls that count up to 2^31 get one.
fn problem(workbook: &Workbook, formula: &str) -> Option<String> {
    let result = if formula.contains(LARGE_COUNT) {
        let limits = FormulaLimits {
            operation_evaluation_steps: 1 << 16,
            ..FormulaLimits::secure_default()
        };
        workbook.evaluate_formula_array_with_limits(SHEET, formula, limits)
    } else {
        workbook.evaluate_formula_array(SHEET, formula)
    };
    let rows = match result {
        Ok(rows) => rows,
        // A limit, or a formula that keeps its stored result.
        Err(Error::ResourceLimitExceeded(_)) => return None,
        Err(error) if error.to_string().contains("SheetKit does not calculate") => return None,
        Err(error) => return Some(error.to_string()),
    };
    rows.iter().flatten().find_map(|value| match value {
        CellValue::Number(number) | CellValue::Date(number) if !number.is_finite() => {
            Some(format!("gives {number}"))
        }
        CellValue::String(text) if text.contains("NaN") || text.contains("inf") => {
            Some(format!("gives the text {text}"))
        }
        _ => None,
    })
}

/// What a worker evaluates, and since when.
type Running = Arc<Mutex<Option<(String, Instant)>>>;

/// Evaluates `formulas` in several threads and gives the problems. Panics with the
/// formula that does not end: its thread cannot be stopped.
fn problems(formulas: Vec<String>) -> Vec<String> {
    let formulas = Arc::new(formulas);
    let next = Arc::new(AtomicUsize::new(0));
    let found = Arc::new(Mutex::new(Vec::new()));
    let slowest = Arc::new(Mutex::new((Duration::ZERO, String::new())));
    let running: Vec<Running> = (0..WORKERS).map(|_| Running::default()).collect();
    let workers: Vec<_> = running
        .iter()
        .map(|running| {
            let (formulas, next, found) = (formulas.clone(), next.clone(), found.clone());
            let (running, slowest) = (running.clone(), slowest.clone());
            thread::spawn(move || {
                let workbook = workbook();
                while let Some(formula) = formulas.get(next.fetch_add(1, Ordering::Relaxed)) {
                    let start = Instant::now();
                    *running.lock().unwrap() = Some((formula.clone(), start));
                    let result = catch_unwind(AssertUnwindSafe(|| problem(&workbook, formula)));
                    let elapsed = start.elapsed();
                    *running.lock().unwrap() = None;
                    if elapsed > slowest.lock().unwrap().0 {
                        *slowest.lock().unwrap() = (elapsed, formula.clone());
                    }
                    if let Some(problem) = result.unwrap_or(Some("panics".to_string())) {
                        found.lock().unwrap().push(format!("{formula}: {problem}"));
                    }
                }
            })
        })
        .collect();
    while !workers.iter().all(thread::JoinHandle::is_finished) {
        thread::sleep(Duration::from_millis(50));
        for running in &running {
            let current = running.lock().unwrap().clone();
            if let Some((formula, start)) = current {
                assert!(start.elapsed() < LONGEST_CALL, "{formula} does not end");
            }
        }
    }
    let (time, formula) = slowest.lock().unwrap().clone();
    println!("{} calls, the slowest {time:?}: {formula}", formulas.len());
    let found = found.lock().unwrap();
    found.clone()
}

/// The first of many `problems` and their number.
fn assert_none(problems: &[String]) {
    let first = &problems[..problems.len().min(20)];
    assert!(
        problems.is_empty(),
        "{} problems: {first:#?}",
        problems.len()
    );
}

#[test]
fn functions_end_with_extreme_arguments() {
    let names = function_names();
    assert!(names.len() > 300, "{} names", names.len());
    let calls = names.iter().flat_map(|name| calls_of(name)).collect();
    assert_none(&problems(calls));
}

#[test]
fn every_number_of_longer_calls_may_be_extreme() {
    let names = function_names();
    for call in CALLS {
        let name = call.split('(').next().unwrap_or_default();
        assert!(names.iter().any(|known| known == name), "{call}");
    }
    let calls = CALLS.iter().flat_map(|call| variants(call)).collect();
    assert_none(&problems(calls));
}

/// The series inside functions are work, so that a limit ends many of them.
#[test]
fn series_count_as_evaluation_steps() {
    let workbook = Workbook::new();
    let limits = FormulaLimits {
        operation_evaluation_steps: 40_000,
        ..FormulaLimits::secure_default()
    };
    let evaluate = |formula: &str| workbook.evaluate_formula_with_limits(SHEET, formula, limits);
    let result = evaluate("SUM(LN(SEQUENCE(5000)))");
    assert!(matches!(result, Ok(CellValue::Number(_))), "{result:?}");
    for call in [
        "BESSELI(SEQUENCE(5000)/10,5)",
        "BESSELJ(SEQUENCE(5000)/10,1)",
        "BESSELK(SEQUENCE(5000)/10,1)",
        "BESSELY(SEQUENCE(5000)/10,1)",
        "GAMMA.DIST(SEQUENCE(5000),90,2,TRUE)",
        "BETA.DIST(SEQUENCE(5000)/5001,90,80,TRUE)",
    ] {
        let result = evaluate(&format!("SUM({call})"));
        assert!(
            matches!(result, Err(Error::ResourceLimitExceeded(_))),
            "{call}: {result:?}"
        );
    }
}

/// The name above a column of criteria is looked up once, not for every condition.
#[test]
fn a_long_field_name_is_compared_once() {
    let mut workbook = Workbook::new();
    let name = "x".repeat(30_000);
    for (cell, last) in [("A1", "a"), ("B1", "b"), ("D1", "B")] {
        workbook
            .set_cell_value(SHEET, cell, format!("{name}{last}"))
            .unwrap();
    }
    workbook.set_cell_value(SHEET, "A2", 1.0).unwrap();
    workbook.set_cell_value(SHEET, "B2", 5.0).unwrap();
    for row in 2..=1_000 {
        workbook
            .set_cell_value(SHEET, &format!("D{row}"), f64::from(row))
            .unwrap();
    }
    let limits = FormulaLimits {
        operation_match_work: 1 << 18,
        ..FormulaLimits::secure_default()
    };
    let result = workbook.evaluate_formula_with_limits(SHEET, "DSUM(A1:B2,2,D1:D1000)", limits);
    assert_eq!(result.unwrap(), CellValue::Number(5.0));
}

/// Loops over so many periods that adding 1 to the counter changes nothing. Excel does
/// not end them either, so the stored result stays.
#[test]
fn depreciation_over_too_many_periods_is_not_calculated() {
    let workbook = Workbook::new();
    for formula in [
        "VDB(100,0,1E17,1E16,2E16,2,TRUE)",
        "VDB(100,0,1E17,1E16,2E16)",
        "AMORDEGRC(100,1,1,0,1E17,1E-18)",
        "DB(100,1,1E9,3E8)",
    ] {
        let result = workbook.evaluate_formula(SHEET, formula);
        assert!(result.is_err(), "{formula}: {result:?}");
    }
    let formula = "VDB(100,0,1E17,0,1)";
    let result = workbook.evaluate_formula(SHEET, formula).unwrap();
    assert_eq!(result, CellValue::Number(2e-15), "{formula}");
}
