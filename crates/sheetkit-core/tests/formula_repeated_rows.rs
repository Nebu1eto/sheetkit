//! Arrays hold the blank rows of a whole column once. Functions give the same
//! results for them as for arrays that hold every row, without writing the rows out,
//! and what they do with long texts is charged.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;
use support::package::{part_text, with_part};

const SHEET: &str = "Sheet1";

/// Numbers in A1:A6, the rest of the sheet is blank.
fn workbook() -> Workbook {
    let mut workbook = Workbook::new();
    for (row, value) in [5.0, 1.0, 3.0, 1.0, 9.0, 2.0].into_iter().enumerate() {
        let cell = format!("A{}", row + 1);
        workbook.set_cell_value(SHEET, &cell, value).unwrap();
    }
    workbook
}

/// The one value of the array formula `formula`.
fn value_of(workbook: &Workbook, formula: &str, limits: FormulaLimits) -> Result<CellValue> {
    let rows = workbook.evaluate_formula_array_with_limits(SHEET, formula, limits)?;
    assert_eq!((rows.len(), rows[0].len()), (1, 1), "{formula}");
    Ok(rows[0][0].clone())
}

fn is_limit<T>(result: &Result<T>) -> bool {
    matches!(result, Err(Error::ResourceLimitExceeded(_)))
}

/// Calls in which X is an array whose last rows are equal.
const CALLS: &[&str] = &[
    "SUM(X)",
    "SUM(X,0.1,X)",
    "AVERAGE(X)",
    "AVERAGE(X/10)",
    "PRODUCT(X/2)",
    "MIN(X)",
    "MAX(X,X)",
    "COUNT(X)",
    "COUNTA(X,X)",
    "SUMSQ(X)",
    "GCD(X)",
    "LCM(X)",
    "MULTINOMIAL(X*0)",
    "MEDIAN(X)",
    "MEDIAN(X,X,1,1,1)",
    "LARGE(X,1)",
    "LARGE(X,4)",
    "LARGE(X,300)",
    "LARGE(X,301)",
    "SMALL(X,1)",
    "SMALL(X,3)",
    "SMALL(X,150.5)",
    "PERCENTILE(X,0)",
    "PERCENTILE(X,0.005)",
    "PERCENTILE(X,0.99)",
    "PERCENTILE(X,1)",
    "_xlfn.PERCENTILE.EXC(X,0.004)",
    "QUARTILE(X,3)",
    "_xlfn.QUARTILE.EXC(X,1)",
    "TRIMMEAN(X,0)",
    "TRIMMEAN(X,0.01)",
    "TRIMMEAN(X,0.03)",
    "TRIMMEAN(X,0.99)",
    "PERCENTRANK(X,2)",
    "PERCENTRANK(X,4)",
    "PERCENTRANK(X,1)",
    "PERCENTRANK(X,9)",
    "PERCENTRANK(X,10)",
    "_xlfn.PERCENTRANK.EXC(X,2.5,5)",
    "MODE(X)",
    "MODE(X,1,1)",
    "SUM(_xlfn.MODE.MULT(X))",
    "SUM(FREQUENCY(X,{1,2,3})*{1;10;100;1000})",
    "SUM(FREQUENCY({1,2,3},X))",
    "STDEV(X)",
    "VARP(X)",
    "DEVSQ(X)",
    "AVEDEV(X)",
    "KURT(X)",
    "SKEW(X)",
    "GEOMEAN(X)",
    "HARMEAN(X)",
    "AVERAGEA(X)",
    "STDEVPA(X)",
    "MAXA(X)",
    "SUMPRODUCT(X,X,X)",
    "SUMPRODUCT(X,ROW(A1:A300))",
    "SUMXMY2(X,ROW(A1:A300))",
    "CORREL(X,ROW(A1:A300))",
    "COVAR(ROW(A1:A300),X)",
    "SLOPE(ROW(A1:A300),X)",
    "PROB(X,X/SUM(X),2)",
    "SUM(MMULT(TRANSPOSE(X),X))",
    "SUM(LINEST(ROW(A1:A300),X))",
    "NPV(0.1,X)",
    "IRR(X-2)",
    "AND(X>1)",
    "XOR(X>1)",
    "_xlfn.CONCAT(X)",
    "_xlfn.TEXTJOIN(X,TRUE,X)",
    "MATCH(2,X,0)",
    "MATCH(2.5,X,1)",
    "MATCH(1,X,-1)",
    "SUM(_xlfn.XMATCH(X,X,0,-1))",
    "LOOKUP(9,X)",
    "VLOOKUP(9,X,1,FALSE)",
    "INDEX(X,300)",
    "_xlfn.AGGREGATE(14,6,X,2)",
    "SUM(_xlfn.TEXTSPLIT(\"1-2-3\",\"-\",X))",
    "ROWS(_xlfn.UNIQUE(X))",
    "SUM(_xlfn.SORT(X)*ROW(A1:A300))",
    "SUM(_xlfn.TOROW(X,1)*COLUMN(A1:KN1))",
    "FVSCHEDULE(1,X/1000)",
    "TTEST(X,X/2,2,3)",
];

#[test]
fn repeated_rows_give_the_results_of_all_rows() {
    let workbook = workbook();
    // The last value is a number, a text, and a blank.
    let arrays = ["A1:A300+2", "A1:A300*1", "IF(A1:A300>0,A1:A300,\"x\")"];
    for array in arrays {
        for call in CALLS {
            let result = |x: &str| {
                let call = call.replace("MAX", "M#").replace("XOR", "#OR");
                let call = call.replace("_xlfn.X", "_xlfn.#").replace('X', "_xlpm.x");
                let call = call.replace("M#", "MAX").replace('#', "X");
                let formula = format!("_xlfn.LET(_xlpm.x,{x},{call})");
                let result = workbook.evaluate_formula_array(SHEET, &formula);
                (format!("{result:?}"), formula)
            };
            let (repeated, formula) = result(array);
            let (written_out, _) =
                result(&format!("_xlfn.CHOOSEROWS({array},_xlfn.SEQUENCE(300))"));
            assert_eq!(repeated, written_out, "{formula}");
        }
    }
}

/// 5,242,880 equal numbers are more than an array may store.
#[test]
fn statistics_do_not_write_the_repeated_rows_out() {
    let workbook = Workbook::new();
    let calls = [
        "MODE(@)",
        "MODE(@,@)",
        "MEDIAN(@)",
        "LARGE(@,5000000)",
        "SMALL(@,2)",
        "PERCENTILE(@,0.3)",
        "QUARTILE(@,1)",
        "TRIMMEAN(@,0.5)",
        "PERCENTRANK(@,1)+1",
        "AVERAGE(@)",
        "GCD(@)",
    ];
    for call in calls {
        let formula = call.replace('@', "A1:E1048576+1");
        let result = value_of(&workbook, &formula, FormulaLimits::secure_default());
        assert_eq!(result.unwrap(), CellValue::Number(1.0), "{formula}");
    }
    // Pairs and matrices are held one by one.
    for call in [
        "CORREL(@,@)",
        "SUMXMY2(@,@)",
        "MMULT(@,@)",
        "IRR(@)",
        "MIRR(@,1,1)",
        "SERIESSUM(1,1,1,@)",
        "FREQUENCY(1,@)",
    ] {
        let formula = call.replace('@', "A1:E1048576+1");
        let result = value_of(&workbook, &formula, FormulaLimits::secure_default());
        assert!(is_limit(&result), "{formula}: {result:?}");
    }
}

/// The repeated numbers cost little to read, but a deviation goes through them again.
#[test]
fn statistics_charge_the_repeated_numbers_again() {
    let workbook = Workbook::new();
    let limits = FormulaLimits {
        operation_match_work: 1 << 22,
        ..FormulaLimits::secure_default()
    };
    let array = "A1:B1000000+1";
    let sum = value_of(&workbook, &format!("SUM({array})"), limits);
    assert_eq!(sum.unwrap(), CellValue::Number(2_000_000.0));
    for name in ["STDEV", "KURT", "GEOMEAN", "AVEDEV"] {
        let result = value_of(&workbook, &format!("{name}({array})"), limits);
        assert!(is_limit(&result), "{name}: {result:?}");
    }
}

/// A distribution with high parameters takes up to 10 microseconds for an element.
#[test]
fn distributions_charge_high_parameters() {
    let workbook = Workbook::new();
    let limits = FormulaLimits {
        operation_evaluation_steps: 18_000,
        ..FormulaLimits::secure_default()
    };
    let calls = [
        "_xlfn.BETA.DIST(X,@,@,TRUE)",
        "_xlfn.F.DIST.RT(X,@,@)",
        "_xlfn.T.DIST.2T(X,@)",
        "_xlfn.CHISQ.DIST.RT(X*@,@)",
        "_xlfn.GAMMA.DIST(X*@,@,1,TRUE)",
        "_xlfn.BINOM.DIST(X*@,2*@,0.5,TRUE)",
    ];
    for call in calls {
        let with = |parameter: &str| {
            let call = call
                .replace('X', "(ROW(A1:A1000)/1001)")
                .replace('@', parameter);
            value_of(&workbook, &format!("SUMPRODUCT({call})"), limits)
        };
        let low = with("10");
        assert!(matches!(low, Ok(CellValue::Number(_))), "{call}: {low:?}");
        let high = with("1000000");
        assert!(is_limit(&high), "{call}: {high:?}");
    }
}

#[test]
fn sums_of_products_charge_every_factor() {
    let workbook = Workbook::new();
    let limits = FormulaLimits {
        operation_match_work: 1 << 20,
        ..FormulaLimits::secure_default()
    };
    let product = |factors: usize, factor: &str| {
        let factors = [factor].repeat(factors).join(",");
        let formula = format!("SUMPRODUCT(A1:A10000+1,{factors})");
        value_of(&workbook, &formula, limits)
    };
    assert_eq!(
        product(10, "A1:A10000+1").unwrap(),
        CellValue::Number(10_000.0)
    );
    let many = product(200, "A1:A10000+1");
    assert!(is_limit(&many), "{many:?}");
    // A factor without a number ends the calculation at once, but not before an error
    // or a wrong shape.
    assert_eq!(product(254, "B1:B10000").unwrap(), CellValue::Number(0.0));
    for (factors, code) in [
        ("B1:B10000,B1:B9", "#VALUE!"),
        ("B1:B10000,1/B1:B10000", "#DIV/0!"),
    ] {
        let result = product(1, factors).unwrap();
        assert_eq!(result, CellValue::Error(code.to_string()), "{factors}");
    }
}

/// Comparing long texts costs work, most of all when they have characters outside
/// ASCII, for which 32,767 of them took 14 ms.
#[test]
fn comparisons_of_long_texts_are_charged() {
    let mut workbook = Workbook::new();
    let long = "é".repeat(16_000);
    for row in 1..=8 {
        let text = format!("{long}{}", char::from(b'a' + row));
        workbook
            .set_cell_value(SHEET, &format!("A{row}"), text)
            .unwrap();
    }
    let limits = FormulaLimits {
        operation_match_work: 1 << 23,
        ..FormulaLimits::secure_default()
    };
    // T is a text like those in A1:A8 in the other case, and C a count of 2 or 200.
    let calls = [
        "SUMPRODUCT(--(IF(C,T)=LOWER(T)))",
        "SUMPRODUCT(MATCH(T&\"e\",A1:A8,IF(C,1)))",
        "SUMPRODUCT(MATCH(T&\"e\",A1:A8,IF(C,0)))",
        "SUMPRODUCT(MATCH(T&\"b\",A1:A8,IF(C,-1)))",
        "SUMPRODUCT(_xlfn.XMATCH(T&\"e\",A1:A8,0,IF(C,1)))",
        "SUMPRODUCT(_xlfn.XMATCH(T&\"e\",A1:A8,0,IF(C,2)))",
        "SUMPRODUCT(COUNTIF(A1:A8,IF(C,T&\"e\")))",
        "ROWS(_xlfn.SORT(IF(MOD(C,2),T,LOWER(T))&C))",
        "ROWS(_xlfn.UNIQUE(IF(MOD(C,2),T,LOWER(T))&C))",
        "SUMPRODUCT(_xlfn.SWITCH(IF(C,T),LOWER(T),1,2))",
    ];
    for call in calls {
        let with = |count: u32| {
            let call = call.replace("(C,", "(_xlpm.c,").replace("&C)", "&_xlpm.c)");
            let call = call.replace("(T", "(_xlpm.t").replace(",T", ",_xlpm.t");
            let formula = format!(
                "_xlfn.LET(_xlpm.c,_xlfn.SEQUENCE({count}),_xlpm.t,REPT(\"É\",16000),{call})"
            );
            value_of(&workbook, &formula, limits)
        };
        let few = with(1);
        assert!(matches!(few, Ok(CellValue::Number(_))), "{call}: {few:?}");
        let many = with(200);
        assert!(is_limit(&many), "{call}: {many:?}");
    }
}

/// The nearest value is compared with others of the same length.
#[test]
fn the_nearest_of_long_texts_is_charged() {
    let workbook = Workbook::new();
    let limits = FormulaLimits {
        operation_match_work: 1 << 21,
        ..FormulaLimits::secure_default()
    };
    let formula = "_xlfn.LET(_xlpm.a,REPT(\"a\",32000)&(1000-_xlfn.SEQUENCE(500)),\
                   SUMPRODUCT(_xlfn.XMATCH(\"z\",_xlpm.a,_xlfn.SEQUENCE(9)*0-1)))";
    let result = value_of(&workbook, formula, limits);
    assert!(is_limit(&result), "{result:?}");
}

/// A sort key that comes again is not compared again.
#[test]
fn equal_sort_keys_count_once() {
    let workbook = workbook();
    let sorted = |keys: &str| {
        let formula = format!("_xlfn.SORT(A1:B6,{keys})");
        workbook.evaluate_formula_array(SHEET, &formula).unwrap()
    };
    assert_eq!(sorted("{1,1},{-1,1}"), sorted("1,-1"));
    // 100 lines with the same long text in the first column.
    let formula = "_xlfn.LET(_xlpm.c,_xlfn.SEQUENCE(100,1000),\
                   _xlpm.a,IF(MOD(_xlpm.c,1000)=1,REPT(\"É\",32000),1),\
                   ROWS(_xlfn.SORT(_xlpm.a,IF(_xlfn.SEQUENCE(1,1000),1))))";
    let limits = FormulaLimits {
        operation_match_work: 1 << 30,
        ..FormulaLimits::secure_default()
    };
    let result = value_of(&workbook, formula, limits);
    assert_eq!(result.unwrap(), CellValue::Number(100.0));
}

/// A million copies of a long text that an array holds once: only the first ones are
/// read.
#[test]
fn joining_ends_when_the_text_is_too_long() {
    let workbook = Workbook::new();
    let copies = "IF(A1:P1048576=\"\",REPT(\"é\",32767))";
    let error = CellValue::Error("#VALUE!".to_string());
    for formula in [
        format!("_xlfn.CONCAT({copies})"),
        format!("_xlfn.TEXTJOIN({copies},TRUE,1,2,3)"),
        format!("_xlfn.TEXTJOIN(\"\",TRUE,{copies})"),
    ] {
        let result = workbook.evaluate_formula_array(SHEET, &formula).unwrap();
        assert_eq!(result, [[error.clone()]], "{formula}");
    }
    // Equal delimiters count once.
    let formula = "COLUMNS(_xlfn.TEXTSPLIT(\"abc\",IF(A1:P1048576=\"\",\"b\")))";
    let result = workbook.evaluate_formula_array(SHEET, formula).unwrap();
    assert_eq!(result, [[CellValue::Number(2.0)]]);
}

/// Every row has random numbers of its own.
#[test]
fn randarray_fills_equal_rows_with_different_numbers() {
    let bytes = Workbook::new().save_to_buffer().unwrap();
    let formula = "<row r='1'><c r='C1'><f t='array' ref='C1:C300'>\
                   _xlfn.RANDARRAY(A1:A300+1)</f></c></row>";
    let sheet = "xl/worksheets/sheet1.xml";
    let xml = part_text(&bytes, sheet).replace("<sheetData/>", "<sheetData></sheetData>");
    let xml = xml.replace("</sheetData>", &format!("{formula}</sheetData>"));
    let mut workbook = Workbook::open_from_buffer(&with_part(&bytes, sheet, xml)).unwrap();
    workbook.calculate_all().unwrap();
    let mut numbers = Vec::new();
    for row in 1..=300 {
        let value = workbook.get_cell_value(SHEET, &format!("C{row}")).unwrap();
        numbers.push(format!("{value:?}"));
    }
    numbers.sort();
    numbers.dedup();
    assert!(numbers.len() > 290, "{}", numbers.len());
}

/// Whole arrays that a function copies count as output, also when it gives only their
/// size.
#[test]
fn copies_of_long_texts_are_charged() {
    let workbook = Workbook::new();
    let limits = FormulaLimits {
        operation_output_bytes: 1 << 24,
        ..FormulaLimits::secure_default()
    };
    let calls = [
        "ROWS(INDEX(_xlpm.a,0,1))",
        "ROWS(HYPERLINK(\"x\",_xlpm.a))",
        "ROWS(TRANSPOSE(_xlpm.a))",
        "ROWS(+_xlpm.a)",
        "ROWS(_xlfn.MAP(_xlpm.a,_xlfn.LAMBDA(_xlpm.z,1)))",
        "ROWS(_xlfn.BYCOL(_xlpm.a,_xlfn.LAMBDA(_xlpm.z,1)))",
        "ROWS(_xlfn.TEXTSPLIT(\"a\",_xlpm.a))",
        "ROWS(IFERROR(_xlfn.ARRAYTOTEXT(_xlpm.a),1))",
    ];
    for call in calls {
        // The array has 40 texts of 30,000 characters.
        let times = |count: u32| {
            let formula = format!(
                "_xlfn.LET(_xlpm.a,IF(_xlfn.SEQUENCE(40),REPT(\"1\",30000)&_xlfn.SEQUENCE(40)),\
                 SUM(_xlfn.MAP(_xlfn.SEQUENCE({count}),_xlfn.LAMBDA(_xlpm.i,{call}))))"
            );
            value_of(&workbook, &formula, limits)
        };
        let once = times(1);
        assert!(matches!(once, Ok(CellValue::Number(_))), "{call}: {once:?}");
        let often = times(1000);
        assert!(is_limit(&often), "{call}: {often:?}");
    }
}

/// A search for the nearest value compares twice, and one that ends early costs less.
#[test]
fn lookups_charge_the_values_that_they_visit() {
    let workbook = Workbook::new();
    let limits = FormulaLimits {
        operation_match_work: 3_000_000,
        ..FormulaLimits::secure_default()
    };
    let search = |value: &str, mode: i32| {
        let formula = format!(
            "SUM(_xlfn.XMATCH(IF(_xlfn.SEQUENCE(100),{value}),_xlfn.SEQUENCE(10000),{mode}))"
        );
        value_of(&workbook, &formula, limits)
    };
    assert_eq!(search("10000", 0).unwrap(), CellValue::Number(1_000_000.0));
    assert_eq!(search("5", -1).unwrap(), CellValue::Number(500.0));
    let nearest = search("20000", -1);
    assert!(is_limit(&nearest), "{nearest:?}");
}

/// SWITCH and IFS go through all their pairs for every element.
#[test]
fn choices_charge_every_pair() {
    let workbook = Workbook::new();
    let limits = FormulaLimits {
        operation_match_work: 1 << 21,
        ..FormulaLimits::secure_default()
    };
    let choice = |pairs: usize| {
        let pairs: String = (0..pairs).map(|pair| format!("-{pair},1,")).collect();
        let formula = format!("SUMPRODUCT(_xlfn.SWITCH(_xlfn.SEQUENCE(20000),{pairs}2))");
        value_of(&workbook, &formula, limits)
    };
    assert_eq!(choice(10).unwrap(), CellValue::Number(40_000.0));
    let many = choice(100);
    assert!(is_limit(&many), "{many:?}");
}
