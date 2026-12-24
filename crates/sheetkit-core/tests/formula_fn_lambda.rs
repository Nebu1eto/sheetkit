//! LET, LAMBDA and the functions that take a lambda, compared with results that were
//! measured in Excel, and the limits of recursion and of growing values.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;
use sheetkit_core::ResourceDimension;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "lambda.tsv",
    text: include_str!("data/excel/lambda.tsv"),
};

/// The workbook of the measurements.
fn workbook() -> Workbook {
    EXCEL.section("cases").workbook()
}

fn evaluate(workbook: &Workbook, formula: &str) -> CellValue {
    workbook
        .evaluate_formula("D", formula)
        .unwrap_or_else(|error| panic!("{formula}: {error}"))
}

fn text(text: &str) -> CellValue {
    CellValue::String(text.to_string())
}

/// The dimension of the limit that stops `formula`.
fn limit_of(workbook: &Workbook, formula: &str, limits: FormulaLimits) -> ResourceDimension {
    match workbook.evaluate_formula_with_limits("D", formula, limits) {
        Err(Error::ResourceLimitExceeded(error)) => error.dimension(),
        result => panic!("{formula}: {result:?}"),
    }
}

/// The body of a lambda and the values of LET are calculated in the way of the place
/// where they are written: one cell of a range in an ordinary formula, all of them in
/// an array formula and in a defined name.
#[test]
fn bodies_are_calculated_as_the_place_where_they_are_written() {
    EXCEL.check("places", 1e-14);
}

/// #CALC! is #VALUE! here, as in the file: Excel adds a reference to its metadata, which
/// the comparison does not read.
#[test]
fn formulas_give_the_results_of_excel() {
    EXCEL.check("cases", 1e-14);
}

/// Excel's ERROR.TYPE gives 14, the number of #CALC!, for the first and for cells with
/// either, and that of a lambda itself is #N/A.
#[test]
fn lambdas_and_arrays_that_no_cell_can_hold_are_calc_errors() {
    let workbook = workbook();
    for formula in [
        "MAP(A1:A3,LAMBDA(a,{1,2}))",
        "LAMBDA(x,x)",
        "Inc",
        "Z1",
        "Z2",
    ] {
        assert_eq!(
            evaluate(&workbook, formula),
            CellValue::Error("#CALC!".to_string()),
            "{formula}"
        );
    }
}

/// Formulas that keep their stored results, with Excel's results.
#[test]
fn formulas_of_unknown_classes_keep_their_results() {
    EXCEL.check("kept", 1e-14);
}

#[test]
fn evaluate_formula_takes_local_names_as_they_are_typed() {
    let workbook = workbook();
    for (formula, expected) in [
        ("LET(x,1,x+1)", 2.0),
        ("let(X,1,x+1)", 2.0),
        // A local name comes before the defined name Kurs, which is D!B2.
        ("LET(Kurs,3,Kurs+1)", 4.0),
        ("LET(x,3,Kurs+x)", 23.0),
        ("LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1)", 1.0),
        ("LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1,2)", 3.0),
        ("SUM(BYROW(D!A1:B3,SUM))", 66.0),
        ("Inc(2)", 3.0),
        ("inc(2)", 3.0),
        ("Fac(5)", 120.0),
    ] {
        assert_eq!(
            evaluate(&workbook, formula),
            CellValue::Number(expected),
            "{formula}"
        );
    }
}

#[test]
fn evaluate_formula_array_gives_every_element() {
    let rows = workbook()
        .evaluate_formula_array("D", "MAP(A1:B2,LAMBDA(a,a*2))")
        .unwrap();
    let number = CellValue::Number;
    assert_eq!(
        rows,
        [[number(2.0), number(20.0)], [number(4.0), number(40.0)]]
    );
}

/// Local names of another formula, whose cell is read inside a lambda, do not mix
/// with those around the reference.
#[test]
fn a_cell_that_a_lambda_reads_has_its_own_names() {
    let mut workbook = workbook();
    let formula = "LET(x,100,MAP(A1:A3,LAMBDA(a,a+x)))";
    workbook.set_cell_formula("D", "P1", formula).unwrap();
    workbook
        .set_cell_formula("D", "P2", "LET(x,1,a,2,SUM(P1,x,a))")
        .unwrap();
    assert_eq!(
        evaluate(&workbook, "LET(x,5,LAMBDA(a,P2+a+x)(1000))"),
        CellValue::Number(101.0 + 3.0 + 1005.0)
    );
}

#[test]
fn recursion_reaches_the_depth_that_excel_was_measured_at() {
    let workbook = workbook();
    for (formula, expected) in [
        ("Cnt(1000)", 1000.0),
        ("Cnt(5000)", 5000.0),
        ("Two(5000,0)", 5000.0),
        ("Fib(15)", 610.0),
    ] {
        assert_eq!(
            evaluate(&workbook, formula),
            CellValue::Number(expected),
            "{formula}"
        );
    }
}

/// The functions that choose among their arguments do not limit the depth.
#[test]
fn recursion_through_branches_is_as_deep() {
    let mut workbook = workbook();
    for (name, value) in [
        ("InIfs", "LAMBDA(n,IFS(n=0,0,TRUE,1+InIfs(n-1)))"),
        ("InSwitch", "LAMBDA(n,SWITCH(n,0,0,1+InSwitch(n-1)))"),
        ("InCase", "LAMBDA(n,SWITCH(TRUE,n>0,1+InCase(n-1),n=0,0))"),
        (
            "InChoose",
            "LAMBDA(n,CHOOSE(IF(n=0,1,2),0,1+InChoose(n-1)))",
        ),
        (
            "InIferror",
            "LAMBDA(n,IFERROR(IF(n=0,0,1+InIferror(n-1)),-1))",
        ),
        (
            "InFallback",
            "LAMBDA(n,IFNA(IF(n=0,0,NA()),1+InFallback(n-1)))",
        ),
        (
            "InLet",
            "LAMBDA(n,LET(m,n-1,IF(n=0,0,LET(r,InLet(m),r+1))))",
        ),
        ("InArgument", "LAMBDA(n,IF(n=0,0,SUM(1,InArgument(n-1))))"),
    ] {
        workbook.set_defined_name(name, value, None, None).unwrap();
        assert_eq!(
            evaluate(&workbook, &format!("{name}(4000)")),
            CellValue::Number(4000.0),
            "{name}"
        );
    }
}

/// Functions that choose among their arguments give the same in the body of a lambda
/// that calls another one as they do elsewhere.
#[test]
fn branches_around_calls_give_what_they_give_elsewhere() {
    let workbook = workbook();
    for formula in [
        "IFS(@>5,1,@>1,2)",
        "IFS(@>5,1,@>6,2)",
        "IFS(1/0,1,TRUE,@)",
        "IFS(\"a\",1,TRUE,@)",
        "SWITCH(@,1,\"a\",2,\"b\")",
        "SWITCH(@,1,\"a\",3,\"c\")",
        "SWITCH(@,1,\"a\",3,\"c\",\"d\")",
        "SWITCH(@,1/0,\"a\",2,\"b\")",
        "SWITCH(1/0,1,@)",
        "CHOOSE(@,\"a\",\"b\")",
        "CHOOSE(@+1,\"a\",\"b\")",
        "CHOOSE(\"x\",@)",
        "IFERROR(@/0,\"e\")",
        "IFERROR(@,\"e\")",
        "IFERROR(1/0,@)",
        "IFNA(@/0,\"e\")",
        "IFNA(NA(),@)",
        "SUM(IFERROR(@/{0,1},10))",
        "SUM(IFERROR({1,2}*@,10))",
        "SUM(CHOOSE(@,1,D!A1:A3))",
        "SUM(IFS(@=2,D!A1:A3))",
        "IF(@>1,)",
        "IF(@>5,1)",
        "-@%",
        "(@)",
        "@&\"q\"",
        "ROUND(@,,)",
    ] {
        // Identity is called for its argument, 2, inside a lambda.
        let called = formula.replace('@', "Same(v)");
        let plain = formula.replace('@', "v");
        assert_eq!(
            evaluate(&workbook, &format!("LAMBDA(v,{called})(2)")),
            evaluate(&workbook, &format!("LAMBDA(v,{plain})(2)")),
            "{formula}"
        );
    }
}

/// Excel gives #NUM! for Cnt(10000). Where between 5,001 and 10,001 calls it stops was
/// not measured.
#[test]
fn deeper_recursion_keeps_the_stored_result_and_the_calculation_goes_on() {
    let mut workbook = workbook();
    // Calls in the functions that fill arrays, and in REDUCE, nest on the native stack.
    let endless = [
        ("Endless", "LAMBDA(n,Endless(n+1))"),
        ("InMap", "LAMBDA(n,SUM(MAP(n+1,LAMBDA(a,InMap(a)))))"),
        ("InError", "LAMBDA(n,IFERROR(InError(n+1),0))"),
        (
            "InReduce",
            "LAMBDA(n,REDUCE(n,{1,2},LAMBDA(a,b,ABS(-(1+InReduce(a))))))",
        ),
        (
            "InRow",
            "LAMBDA(n,SUM(BYROW({1,2},LAMBDA(r,CHOOSE(1,SWITCH(1,1,InRow(n+1)))))))",
        ),
    ];
    for (name, value) in endless {
        workbook.set_defined_name(name, value, None, None).unwrap();
    }
    let mut formulas = vec!["1+1".to_string(), "Cnt(10000)".to_string()];
    formulas.extend(endless.map(|(name, _)| format!("{name}(1)")));
    for (row, formula) in formulas.iter().enumerate() {
        let cell = CellValue::Formula {
            expr: formula.clone(),
            result: Some(Box::new(CellValue::Number(7.0))),
        };
        workbook
            .set_cell_value("D", &format!("P{}", row + 1), cell)
            .unwrap();
    }
    let workbook = Workbook::open_from_buffer(&workbook.save_to_buffer().unwrap());
    let mut workbook = workbook.unwrap();
    workbook.calculate_all().unwrap();
    for (row, formula) in formulas.iter().enumerate() {
        let expected = if row == 0 { 2.0 } else { 7.0 };
        let value = workbook
            .get_cell_value("D", &format!("P{}", row + 1))
            .unwrap();
        let CellValue::Formula { result, .. } = value else {
            panic!("{formula}: {value:?}");
        };
        let expected = Some(Box::new(CellValue::Number(expected)));
        assert_eq!(result, expected, "{formula}");
        assert_eq!(
            workbook.evaluate_formula("D", formula).is_err(),
            row > 0,
            "{formula}"
        );
    }
    assert_eq!(evaluate(&workbook, "Cnt(10)"), CellValue::Number(10.0));
}

/// Every waiting call holds an array, or a text, of its own.
#[test]
fn values_held_by_waiting_calls_are_limited() {
    let mut workbook = workbook();
    let holds_array = "_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n=0,0,\
        _xlfn.LET(_xlpm.a,_xlfn.SEQUENCE(1000)+_xlpm.n,HoldsArray(_xlpm.n-1)+SUM(_xlpm.a))))";
    let holds_text = "_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n=0,0,\
        _xlfn.LET(_xlpm.a,REPT(\"x\",32000)&_xlpm.n,HoldsText(_xlpm.n-1)+LEN(_xlpm.a))))";
    for (name, value) in [("HoldsArray", holds_array), ("HoldsText", holds_text)] {
        workbook.set_defined_name(name, value, None, None).unwrap();
    }
    assert!(matches!(
        evaluate(&workbook, "HoldsArray(100)"),
        CellValue::Number(_)
    ));
    let limits = FormulaLimits::default();
    // 4,900 arrays of 1,000 elements are more than a calculation may hold at a time.
    let dimension = limit_of(&workbook, "HoldsArray(4900)", limits);
    assert_eq!(dimension, ResourceDimension::RangeCellCount);
    let limits = FormulaLimits {
        operation_output_bytes: 16 * 1024 * 1024,
        ..limits
    };
    let dimension = limit_of(&workbook, "HoldsText(4900)", limits);
    assert_eq!(dimension, ResourceDimension::OutputBytes);
}

#[test]
fn growing_accumulators_are_limited() {
    let workbook = workbook();
    let limits = FormulaLimits::default();
    // A cell holds 32,767 characters, and so does every text of a formula.
    let doubled = "REDUCE(\"x\",SEQUENCE(40),LAMBDA(a,b,a&a))";
    assert_eq!(
        evaluate(&workbook, &format!("LEN({doubled})")),
        CellValue::Number(32_767.0)
    );
    let small = FormulaLimits {
        operation_output_bytes: 100_000,
        ..limits
    };
    assert_eq!(
        limit_of(&workbook, doubled, small),
        ResourceDimension::OutputBytes
    );
    assert_eq!(
        limit_of(
            &workbook,
            "ROWS(REDUCE(1,SEQUENCE(40),LAMBDA(a,b,IF(ISODD(b),HSTACK(a,a),VSTACK(a,a)))))",
            limits
        ),
        ResourceDimension::RangeCellCount
    );
}

#[test]
fn iterations_are_evaluation_steps() {
    let limits = FormulaLimits {
        operation_evaluation_steps: 10_000,
        ..FormulaLimits::default()
    };
    let workbook = workbook();
    for formula in [
        "SUM(MAP(SEQUENCE(20000),LAMBDA(a,1)))",
        "SUM(MAKEARRAY(20000,1,LAMBDA(r,c,1)))",
        "SUM(SCAN(0,SEQUENCE(20000),LAMBDA(a,b,1)))",
        "SUM(BYROW(SEQUENCE(20000),LAMBDA(r,1)))",
        "REDUCE(0,SEQUENCE(20000),LAMBDA(a,b,1))",
    ] {
        assert_eq!(
            limit_of(&workbook, formula, limits),
            ResourceDimension::OperationCount,
            "{formula}"
        );
    }
}

/// Each lambda holds the one before it. Freeing them must not recurse.
#[test]
fn long_chains_of_lambdas_are_freed_without_recursion() {
    let formula = "LET(f,REDUCE(LAMBDA(x,x),SEQUENCE(100000),\
        LAMBDA(a,b,LAMBDA(x,a(x)+b))),TYPE(f))";
    assert_eq!(evaluate(&workbook(), formula), CellValue::Number(128.0));
}

#[test]
fn a_local_name_used_often_does_not_copy_its_array() {
    let formula = "LET(x,SEQUENCE(20000)*2,SUM(MAP(SEQUENCE(20000),LAMBDA(i,INDEX(x,i)))))";
    assert_eq!(
        evaluate(&workbook(), formula),
        CellValue::Number(400_020_000.0)
    );
}

#[test]
fn a_text_that_a_recursion_builds() {
    assert_eq!(evaluate(&workbook(), "Rev(\"abc\")"), text("cba"));
}

/// White space before the parentheses of a call, as Excel takes it when it is typed.
#[test]
fn a_call_with_white_space_is_a_call() {
    for formula in ["LET(f,LAMBDA(a,a+1),f (1))", "SUM (1,1)", "LET(a,1,a+1)"] {
        assert_eq!(
            evaluate(&workbook(), formula),
            CellValue::Number(2.0),
            "{formula}"
        );
    }
}
