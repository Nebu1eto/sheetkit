//! What a calculation holds in memory at a time, and which cells it takes for read.

use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::workbook::Workbook;

const SHEET: &str = "Sheet1";

/// Limits under which the texts in arrays take 4 MiB at a time.
fn limits() -> FormulaLimits {
    FormulaLimits {
        operation_output_bytes: 16 << 20,
        ..FormulaLimits::secure_default()
    }
}

fn is_limit<T>(result: &Result<T, Error>) -> bool {
    matches!(result, Err(Error::ResourceLimitExceeded(_)))
}

fn result_of(workbook: &Workbook, cell: &str) -> Option<CellValue> {
    match workbook.get_cell_value(SHEET, cell).unwrap() {
        CellValue::Formula { result, .. } => result.map(|value| *value),
        value => Some(value),
    }
}

/// Every function that copies a text into the elements of an array. 1,000 copies of
/// 16,000 characters are more than the arrays may hold, and 10 are not.
#[test]
fn copies_of_a_text_in_arrays_stop_at_the_limit() {
    let formulas = [
        "HYPERLINK(N,T)",
        "IF(N>0,T,0)",
        "IFERROR(N/0,T)",
        "CHOOSE(N/N,T,1)",
        "_xlfn.SWITCH(N,0,1,T)",
        "_xlfn.IFS(N>0,T)",
        "_xlfn.XLOOKUP(N,{0},{1},T)",
        "INDEX(T,N/N)",
        "SUBSTITUTE(T,N,\"b\")",
        "N&T",
        "_xlfn.VSTACK(N,IF(N>0,T))",
        "_xlfn.HSTACK(N,IF(N>0,T))",
        "_xlfn.TOCOL(IF(N>0,T))",
        "_xlfn.TOROW(IF(N>0,T))",
        "_xlfn.WRAPROWS(_xlfn.TOROW(IF(N>0,T)),2)",
        "TRANSPOSE(IF(N>0,T))",
        "_xlfn.TAKE(IF(N>0,T),-ROWS(N))",
        "_xlfn.SORT(IF(N>0,T))",
        "_xlfn.UNIQUE(IF(N>0,N&T))",
        "_xlfn.FILTER(IF(N>0,T),N>0)",
        "_xlfn.MAKEARRAY(ROWS(N),1,_xlfn.LAMBDA(_xlpm.r,_xlpm.c,T))",
        "_xlfn.MAP(N,_xlfn.LAMBDA(_xlpm.x,T))",
        "_xlfn.BYROW(N,_xlfn.LAMBDA(_xlpm.x,T))",
        "_xlfn.SCAN(0,N,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,T))",
        "_xlfn.REDUCE(0,N,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlfn.VSTACK(_xlpm.a,T)))",
    ];
    let workbook = Workbook::new();
    for formula in formulas {
        let with = |count: u32| {
            // The formula has the names N and T once more than functions such as INT.
            let formula = formula
                .replace("(N", "(_xlpm.n")
                .replace(",N", ",_xlpm.n")
                .replace("N&T", "_xlpm.n&T")
                .replace(",T", ",_xlpm.t")
                .replace("(T,", "(_xlpm.t,")
                .replace("&T", "&_xlpm.t")
                .replace("/N", "/_xlpm.n");
            let formula = format!(
                "_xlfn.LET(_xlpm.n,_xlfn.SEQUENCE({count}),_xlpm.t,REPT(\"a\",16000),{formula})"
            );
            workbook.evaluate_formula_array_with_limits(SHEET, &formula, limits())
        };
        let few = with(10);
        assert!(few.is_ok(), "{formula}: {few:?}");
        let many = with(1_000);
        assert!(is_limit(&many), "{formula}: {many:?}");
    }
}

/// A changed copy of an array counts like the array.
#[test]
fn changed_copies_of_an_array_count() {
    let workbook = Workbook::new();
    let names = |count: usize| {
        let copies: String = (0..count)
            .map(|index| format!("_xlpm.a{index},-_xlpm.x,"))
            .collect();
        let formula = format!("_xlfn.LET(_xlpm.x,_xlfn.SEQUENCE(900000),{copies}ROWS(_xlpm.a0))");
        workbook.evaluate_formula_array(SHEET, &formula)
    };
    assert_eq!(names(3).unwrap(), [[CellValue::Number(900_000.0)]]);
    let many = names(4);
    assert!(is_limit(&many), "{many:?}");
}

/// The rows that an array stores once are not written out with their texts.
#[test]
fn totals_copy_no_text() {
    let workbook = Workbook::new();
    let formula = "_xlfn.AGGREGATE(14,6,A1:A262144&REPT(\"x\",1024),1)";
    let value = workbook.evaluate_formula_with_limits(SHEET, formula, limits());
    assert_eq!(value.unwrap(), CellValue::Error("#NUM!".to_string()));
}

/// Rows with the same arguments have random numbers of their own.
#[test]
fn blank_rows_have_random_numbers_of_their_own() {
    let workbook = Workbook::new();
    let formula = "ROWS(_xlfn.UNIQUE(RANDBETWEEN(A1:A300+1,1000000000)))";
    let rows = workbook.evaluate_formula_array(SHEET, formula).unwrap();
    let CellValue::Number(count) = rows[0][0] else {
        panic!("{rows:?}");
    };
    assert!(count > 290.0, "{count}");
}

/// Formulas that name their own cell without reading it, and those that read only what
/// two ranges share. calculate_all and evaluate_formula agree.
#[test]
fn cells_that_are_not_read_make_no_cycle() {
    for (formula, expected) in [
        ("SUM(A1:A2 A2:A3)", 5.0),
        ("SUM((A1:A2) (A2:A3))", 5.0),
        ("SUM(OFFSET(A1,0,0,2) A2:A3)", 5.0),
        ("SUM(INDIRECT(\"A1:A2\") A2:A3)", 5.0),
        ("ROW(INDEX((A1:A2),1))", 1.0),
        ("ROW(INDEX(OFFSET(A1,0,0,2),1))", 1.0),
        ("ROW((A1:A2 A1:B1))", 1.0),
        ("ROWS(INDEX((A1:A2),0))", 2.0),
    ] {
        let mut workbook = Workbook::new();
        workbook.set_cell_value(SHEET, "A2", 5.0).unwrap();
        let evaluated = workbook.evaluate_formula(SHEET, formula);
        let evaluated = evaluated.unwrap_or_else(|error| panic!("{formula}: {error}"));
        assert_eq!(evaluated, CellValue::Number(expected), "{formula}");
        workbook.set_cell_formula(SHEET, "A1", formula).unwrap();
        workbook
            .calculate_all()
            .unwrap_or_else(|error| panic!("{formula}: {error}"));
        assert_eq!(
            result_of(&workbook, "A1"),
            Some(CellValue::Number(expected)),
            "{formula}"
        );
    }
    let mut workbook = Workbook::new();
    workbook
        .set_cell_formula(SHEET, "A2", "SUM(A1:A2 A2:A3)")
        .unwrap();
    let result = workbook.calculate_all();
    assert!(
        matches!(result, Err(Error::CircularReference { .. })),
        "{result:?}"
    );
}

/// A limit that ends the expansion of a name is an error, not a reason to keep the
/// stored result.
#[test]
fn a_limit_inside_a_name_stays_an_error() {
    let mut workbook = Workbook::new();
    workbook
        .set_defined_name("Rate", "1+2", None, None)
        .unwrap();
    let formula = CellValue::Formula {
        expr: "Rate".to_string(),
        result: Some(Box::new(CellValue::Number(9.0))),
    };
    workbook.set_cell_value(SHEET, "A1", formula).unwrap();
    let limits = FormulaLimits {
        per_formula_ast_nodes: 1,
        ..FormulaLimits::secure_default()
    };
    let result = workbook.calculate_all_with_limits(limits);
    assert!(is_limit(&result), "{result:?}");
    assert_eq!(result_of(&workbook, "A1"), Some(CellValue::Number(9.0)));
    workbook.calculate_all().unwrap();
    assert_eq!(result_of(&workbook, "A1"), Some(CellValue::Number(3.0)));
}

/// The limit of the output counts a formula as it is stored, with the name of its table
/// and the functions of its operators.
#[test]
fn stored_formulas_count_with_what_is_added_to_them() {
    let mut workbook = Workbook::new();
    let column = |name: &str| TableColumn {
        name: name.to_string(),
        totals_row_function: None,
        totals_row_label: None,
    };
    let config = TableConfig {
        name: "T".repeat(200),
        display_name: "T".repeat(200),
        range: "A1:B9".to_string(),
        columns: vec![column("Qty"), column("Sum")],
        ..TableConfig::default()
    };
    workbook.add_table(SHEET, &config).unwrap();
    let limits = FormulaLimits {
        operation_output_bytes: 100,
        ..FormulaLimits::secure_default()
    };
    for (formula, is_right) in [
        ("SUM(D1:D9)", true),
        ("SUM([Qty])", false),
        ("@D1:D9", true),
        ("@D1:D9+@D1:D9+@D1:D9+@D1:D9+@D1:D9+@D1:D9", false),
    ] {
        let result = workbook.set_cell_formula_with_limits(SHEET, "B2", formula, limits);
        assert_eq!(result.is_ok(), is_right, "{formula}: {result:?}");
        assert!(is_right || is_limit(&result), "{formula}: {result:?}");
    }
}

/// The text in the body of a lambda is copied with it.
#[test]
fn bodies_of_lambdas_count_their_text() {
    let workbook = Workbook::new();
    let chain = |count: u32| {
        let text = "a".repeat(8_000);
        let formula = format!(
            "TYPE(_xlfn.REDUCE(0,_xlfn.SEQUENCE({count}),_xlfn.LAMBDA(_xlpm.a,_xlpm.v,\
             _xlfn.LAMBDA(_xlpm.x,IF(_xlpm.x,_xlpm.a,\"{text}\")))))"
        );
        workbook.evaluate_formula_array_with_limits(SHEET, &formula, limits())
    };
    assert_eq!(chain(10).unwrap(), [[CellValue::Number(128.0)]]);
    let many = chain(2_000);
    assert!(is_limit(&many), "{many:?}");
}

/// An array that a function gets by its name is not copied.
#[test]
fn functions_with_names_share_their_arrays() {
    let workbook = Workbook::new();
    let formula = "_xlfn.LET(_xlpm.f,_xleta.ROWS,_xlpm.a,IF(_xlfn.SEQUENCE(200)>0,\
                   REPT(\"a\",16000)),_xlpm.f(_xlpm.a))";
    let rows = workbook.evaluate_formula_array_with_limits(SHEET, formula, limits());
    assert_eq!(rows.unwrap(), [[CellValue::Number(200.0)]]);
}

/// A formula that gives a name to a union of 16,384 areas, and then `result`.
fn with_many_areas(result: &str) -> String {
    let mut formula = "_xlfn.LET(_xlpm.u0,(A1,B2),".to_string();
    for index in 1..14 {
        let before = index - 1;
        formula.push_str(&format!(
            "_xlpm.u{index},(_xlpm.u{before},_xlpm.u{before}),"
        ));
    }
    formula + result + ")"
}

/// The areas of references count like the elements of arrays.
#[test]
fn areas_of_references_count() {
    let workbook = Workbook::new();
    let chain = |count: u32| {
        let formula = with_many_areas(&format!(
            "TYPE(_xlfn.REDUCE(0,_xlfn.SEQUENCE({count}),_xlfn.LAMBDA(_xlpm.a,_xlpm.v,\
             _xlfn.LET(_xlpm.r,(_xlpm.u12,_xlpm.u12),\
             _xlfn.LAMBDA(_xlpm.x,IF(_xlpm.x,_xlpm.a,_xlpm.r))))))"
        ));
        workbook.evaluate_formula_array(SHEET, &formula)
    };
    assert_eq!(chain(10).unwrap(), [[CellValue::Number(128.0)]]);
    let many = chain(300);
    assert!(is_limit(&many), "{many:?}");
}

/// Handing over a reference costs work for each of its areas.
#[test]
fn areas_that_are_handed_over_cost_work() {
    let workbook = Workbook::new();
    let formula = with_many_areas(
        "SUM(_xlfn.MAP(_xlfn.SEQUENCE(200),_xlfn.LAMBDA(_xlpm.x,AREAS(_xlpm.u13)))))",
    );
    let formula = formula.strip_suffix(')').unwrap();
    let limits = FormulaLimits {
        operation_evaluation_steps: 1 << 20,
        ..FormulaLimits::secure_default()
    };
    let result = workbook.evaluate_formula_array_with_limits(SHEET, formula, limits);
    assert!(is_limit(&result), "{result:?}");
}

/// The numbers that a function collects from arrays take a limited memory.
#[test]
fn collected_numbers_have_a_limit() {
    let workbook = Workbook::new();
    let sum = |count: usize| {
        let arrays = ["_xlpm.a"].repeat(count).join(",");
        let formula = format!("_xlfn.LET(_xlpm.a,_xlfn.SEQUENCE(1048576),SUM({arrays}))");
        workbook.evaluate_formula(SHEET, &formula)
    };
    assert_eq!(sum(2).unwrap(), CellValue::Number(1_099_512_676_352.0));
    let many = sum(17);
    assert!(is_limit(&many), "{many:?}");
}

/// Every function that collects numbers has the same limit, and the numbers of cells
/// do not count.
#[test]
fn numbers_of_arrays_have_one_limit_in_all_functions() {
    let mut workbook = Workbook::new();
    workbook.set_cell_value(SHEET, "A1", 5.0).unwrap();
    let evaluate = |name: &str, before: &str, count: usize| {
        let arrays = vec!["_xlpm.a"; count].join(",");
        let formula =
            format!("_xlfn.LET(_xlpm.a,_xlfn.SEQUENCE(1048576),{name}({before}{arrays}))");
        workbook.evaluate_formula(SHEET, &formula)
    };
    for before in ["", "A1:A2,"] {
        let value = evaluate("MAX", before, 16);
        assert_eq!(value.unwrap(), CellValue::Number(1_048_576.0), "{before}");
    }
    for name in ["AVERAGE", "AVERAGEA", "VARA", "_xlfn.MODE.SNGL", "GCD"] {
        let result = evaluate(name, "", 17);
        assert!(is_limit(&result), "{name}: {result:?}");
    }
}

/// Lines that cannot fit into a result are refused before they are collected.
#[test]
fn too_many_chosen_lines_are_refused_first() {
    let workbook = Workbook::new();
    for name in ["CHOOSEROWS", "CHOOSECOLS"] {
        let lines = vec!["_xlpm.a"; 250].join(",");
        let formula =
            format!("_xlfn.LET(_xlpm.a,_xlfn.EXPAND(1,1048576,1,1),ROWS(_xlfn.{name}(7,{lines})))");
        let started = Instant::now();
        let result = workbook.evaluate_formula_array(SHEET, &formula);
        let Err(Error::ResourceLimitExceeded(limit)) = &result else {
            panic!("{name}: {result:?}");
        };
        assert_eq!(limit.limit(), 2_097_152, "{name}");
        assert!(started.elapsed() < Duration::from_secs(20), "{name}");
    }
}

/// The work of SORT follows its keys and not the rows that could be keys.
#[test]
fn sorting_by_one_line_of_a_whole_column_is_cheap() {
    let workbook = Workbook::new();
    let formula = "SUM(_xlfn.MAP(_xlfn.SEQUENCE(1000),\
        _xlfn.LAMBDA(_xlpm.i,COLUMNS(_xlfn.SORT(A:A,_xlpm.i,1,TRUE)))))";
    let started = Instant::now();
    let value = workbook.evaluate_formula(SHEET, formula).unwrap();
    assert_eq!(value, CellValue::Number(1_000.0));
    assert!(started.elapsed() < Duration::from_secs(10));
}

#[test]
fn the_largest_distances_of_indirect_are_no_references() {
    let workbook = Workbook::new();
    for distance in ["-9223372036854775808", "9223372036854775807", "-1048576"] {
        for text in [format!("R[{distance}]C"), format!("RC[{distance}]")] {
            let formula = format!("INDIRECT(\"{text}\",FALSE)");
            let value = workbook.evaluate_formula(SHEET, &formula).unwrap();
            assert_eq!(value, CellValue::Error("#REF!".to_string()), "{formula}");
        }
    }
}

/// A name that stands for a reference shares its areas with the names it is given to.
#[test]
fn names_share_the_areas_of_a_reference() {
    let mut formula = with_many_areas("");
    formula.pop();
    formula.push_str("_xlpm.v0,_xlpm.u13,");
    for index in 1..100 {
        formula.push_str(&format!("_xlpm.v{index},_xlpm.v{},", index - 1));
    }
    formula.push_str("AREAS(_xlpm.v99))");
    // A copy for each name would take 1.6 million steps.
    let limits = FormulaLimits {
        operation_evaluation_steps: 1 << 18,
        ..FormulaLimits::secure_default()
    };
    let rows = Workbook::new().evaluate_formula_array_with_limits(SHEET, &formula, limits);
    assert_eq!(rows.unwrap(), [[CellValue::Number(16_384.0)]]);
}
