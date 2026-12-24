//! SUBTOTAL and AGGREGATE against results measured in Excel 16.118.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::workbook::Workbook;
use support::excel::{fill, DataFile};
use support::package::{part_text, replaced_once, with_part};

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "aggregate.tsv",
    text: include_str!("data/excel/aggregate.tsv"),
};

/// How far apart the numbers may be, relative to Excel's.
const TOLERANCE: f64 = 1e-14;

/// Formulas of the sheet M, each between 1 and 16.
const GROUPS: &[(&str, &str)] = &[
    ("A2", r#"<f t="array" ref="A2">SUBTOTAL(9,D!A3)</f>"#),
    (
        "C2",
        r#"<f t="shared" ref="C2:D2" si="0">SUBTOTAL(9,$J$1)</f>"#,
    ),
    ("D2", r#"<f t="shared" si="0"/>"#),
    ("E2", r#"<f t="array" ref="E2">SUM(D!A3*1)</f>"#),
    ("F2", "<f>SUM(SUM(_xlfn.AGGREGATE(9,4,D!A3)))</f>"),
    ("G2", r#"<f t="array" ref="G2:H2">SUBTOTAL(9,D!A3)</f>"#),
];

/// The cells of every sheet with a filter.
const FILTERED: &[(&str, &str)] = &[
    ("A1", "'h"),
    ("A2", "1"),
    ("A3", "2"),
    ("A4", "4"),
    ("A5", "8"),
    ("A6", "16"),
    ("A7", "32"),
    ("A8", "64"),
    ("A9", "128"),
    ("A10", "256"),
    ("B1", "'k"),
    ("B2", "1"),
    ("B3", "2"),
    ("B4", "4"),
    ("B5", "8"),
    ("B6", "16"),
    ("B7", "32"),
    ("B8", "64"),
    ("B9", "128"),
    ("B10", "256"),
    ("D1", "2"),
    ("D2", "4"),
    ("D3", "8"),
    ("D4", "16"),
    ("D5", "32"),
    ("D6", "64"),
    ("D7", "128"),
    ("D8", "256"),
    ("D9", "512"),
    ("D10", "1024"),
];

/// A sheet whose rows 3, 5, and 9 are hidden, unless its name is in
/// [`hidden_rows`]: its name, the XML before and after its cells, and the
/// content of the autoFilter of a table in A1:B7 if it has one.
type FilterSheet = (
    &'static str,
    &'static str,
    &'static str,
    Option<&'static str>,
);

/// With an active filter SUBTOTAL 1 to 11 leave out every hidden row of the sheet,
/// also one outside the range of the filter. AGGREGATE does not look at filters.
const FILTERS: &[FilterSheet] = &[
    (
        "FP",
        "",
        r#"<autoFilter ref="A1:B7"><filterColumn colId="0"><filters><filter val="1"/><filter val="4"/><filter val="8"/><filter val="32"/></filters></filterColumn></autoFilter>"#,
        None,
    ),
    ("FQ", "", r#"<autoFilter ref="A1:B7"></autoFilter>"#, None),
    (
        "FR",
        "",
        r#"<autoFilter ref="A1:B7"><filterColumn colId="0"><filters><filter val="1"/><filter val="4"/><filter val="8"/><filter val="32"/></filters></filterColumn></autoFilter>"#,
        None,
    ),
    ("FS", r#"<sheetPr filterMode="1"/>"#, "", None),
    (
        "FT",
        "",
        "",
        Some(
            r#"<filterColumn colId="0"><filters><filter val="1"/><filter val="4"/><filter val="8"/><filter val="32"/></filters></filterColumn>"#,
        ),
    ),
    ("FU", "", "", Some("")),
    (
        "FV",
        r#"<sheetPr filterMode="1"/>"#,
        r#"<autoFilter ref="A1:B7"><filterColumn colId="0"><filters><filter val="1"/><filter val="4"/><filter val="8"/><filter val="32"/></filters></filterColumn></autoFilter>"#,
        None,
    ),
    ("FW", "", "", None),
    (
        "FX",
        r#"<sheetPr filterMode="1"/>"#,
        r#"<autoFilter ref="A1:B7"></autoFilter>"#,
        None,
    ),
    (
        "GA",
        "",
        r#"<autoFilter ref="A1:B7"><filterColumn colId="0" hiddenButton="1"/></autoFilter>"#,
        None,
    ),
    (
        "GB",
        "",
        r#"<autoFilter ref="A1:B7"><filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="100"/></customFilters></filterColumn></autoFilter>"#,
        None,
    ),
    (
        "GC",
        "",
        r#"<autoFilter ref="A1:B7"><filterColumn colId="0"><top10 val="2" filterVal="8"/></filterColumn></autoFilter>"#,
        None,
    ),
    (
        "GD",
        "",
        r#"<autoFilter ref="A1:B7"><sortState ref="A2:B7"><sortCondition ref="A2:A7"/></sortState></autoFilter>"#,
        None,
    ),
    (
        "GE",
        "",
        r#"<autoFilter ref="A1:B7"><filterColumn colId="0"><filters><filter val="1"/><filter val="4"/><filter val="8"/><filter val="32"/></filters></filterColumn></autoFilter>"#,
        None,
    ),
    (
        "GH",
        "",
        r#"<autoFilter ref="A1:B7"><filterColumn colId="0"><dynamicFilter type="aboveAverage" val="10"/></filterColumn></autoFilter>"#,
        None,
    ),
    (
        "GF",
        "",
        r#"<autoFilter ref="A1:B7"><filterColumn colId="0"><filters blank="1"/></filterColumn></autoFilter>"#,
        None,
    ),
    (
        "GG",
        "",
        r#"<autoFilter ref="A1:B7"><filterColumn colId="0"><filters/></filterColumn></autoFilter>"#,
        None,
    ),
];

/// The rows of the sheet `name` that are hidden.
fn hidden_rows(name: &str) -> &'static [u32] {
    match name {
        "FR" => &[9],
        "FW" => &[],
        "GE" => &[1, 3, 5, 9],
        _ => &[3, 5, 9],
    }
}

/// SUBTOTAL over ranges for the function numbers 1 to 11 and 101 to 111.
#[test]
fn every_subtotal_matches_excel() {
    EXCEL.check("subtotals", TOLERANCE);
}

/// AGGREGATE for function numbers and arguments with the options 0 to 7.
#[test]
fn every_aggregate_matches_excel() {
    EXCEL.check("aggregates", TOLERANCE);
}

/// Other forms of the formulas above, most over cells that are totals.
#[test]
fn totals_among_the_cells_match_excel() {
    EXCEL.check("nested_and_arrays", TOLERANCE);
}

/// Function numbers, options, references, arrays, and k of all kinds.
#[test]
fn arguments_match_excel() {
    EXCEL.check("arguments", TOLERANCE);
}

/// Array constants that IF and CHOOSE give. Excel spreads them in some places of an
/// ordinary formula and not in others, so that they keep their stored results.
#[test]
fn array_constants_of_branches_keep_their_results() {
    EXCEL.check("branch_arrays", TOLERANCE);
}

/// Array formulas over several cells.
#[test]
fn blocks_match_excel() {
    EXCEL.check("blocks", TOLERANCE);
}

/// Every formula of an array or shared group counts as a total.
#[test]
fn totals_in_formula_groups_match_excel() {
    let mut workbook = EXCEL.section("group_totals").workbook();
    workbook.new_sheet("M").unwrap();
    for column in "ACDEFGH".chars() {
        let cells = [(format!("{column}1"), 1.0), (format!("{column}2"), 4.0)];
        for (cell, number) in cells.into_iter().chain([(format!("{column}3"), 16.0)]) {
            workbook.set_cell_value("M", &cell, number).unwrap();
        }
    }
    workbook.set_cell_value("M", "J1", 4.0).unwrap();
    let mut bytes = workbook.save_to_buffer().unwrap();
    for (cell, formula) in GROUPS {
        let (from, to) = (
            format!("<c r=\"{cell}\"><v>"),
            format!("<c r=\"{cell}\">{formula}<v>"),
        );
        bytes = replaced_once(&bytes, "xl/worksheets/sheet3.xml", &from, &to);
    }
    let workbook = Workbook::open_from_buffer(&bytes).unwrap();
    EXCEL.check_in(workbook, "group_totals", TOLERANCE);
}

/// References that OFFSET and INDIRECT calculate.
#[test]
fn calculated_references_match_excel() {
    EXCEL.check("calculated_references", TOLERANCE);
}

/// Excel's results for functions other than SUBTOTAL over an array of references.
/// SheetKit does not calculate these and keeps the stored results.
#[test]
fn reference_arrays_keep_their_results() {
    EXCEL.check("reference_arrays", TOLERANCE);
}

#[test]
fn filters_match_excel() {
    let mut workbook = EXCEL.section("filters").workbook();
    for (name, _, _, table) in FILTERS {
        workbook.new_sheet(name).unwrap();
        fill(&mut workbook, name, FILTERED);
        for row in hidden_rows(name) {
            workbook.set_row_visible(name, *row, false).unwrap();
        }
        if *name == "FW" {
            workbook.set_col_visible(name, "A", false).unwrap();
        }
        if table.is_some() {
            let column = |name: &str| TableColumn {
                name: name.to_string(),
                totals_row_function: None,
                totals_row_label: None,
            };
            let config = TableConfig {
                name: format!("{name}t"),
                display_name: format!("{name}t"),
                range: "A1:B7".to_string(),
                columns: vec![column("h"), column("k")],
                auto_filter: true,
                ..TableConfig::default()
            };
            workbook.add_table(name, &config).unwrap();
        }
    }
    let mut bytes = workbook.save_to_buffer().unwrap();
    let tables = FILTERS.iter().filter_map(|sheet| sheet.3);
    for (index, criteria) in tables.enumerate() {
        let part = format!("xl/tables/table{}.xml", index + 1);
        let filter = "<autoFilter ref=\"A1:B7\"";
        let xml = part_text(&bytes, &part).replace(
            &format!("{filter}/>"),
            &format!("{filter}>{criteria}</autoFilter>"),
        );
        assert!(xml.contains(&format!("{filter}>{criteria}")), "{xml}");
        bytes = with_part(&bytes, &part, xml);
    }
    for (index, (_, head, tail, _)) in FILTERS.iter().enumerate() {
        let part = format!("xl/worksheets/sheet{}.xml", index + 3);
        let xml = part_text(&bytes, &part);
        let root = xml.find("<worksheet").unwrap();
        let (start, rest) = xml.split_at(root + xml[root..].find('>').unwrap() + 1);
        let rest = rest.replace("</sheetData>", &format!("</sheetData>{tail}"));
        bytes = with_part(&bytes, &part, format!("{start}{head}{rest}"));
    }
    let workbook = Workbook::open_from_buffer(&bytes).unwrap();
    EXCEL.check_in(workbook, "filters", TOLERANCE);
}

/// A nested total does not count, however its formula is written.
#[test]
fn a_nested_total_is_left_out_by_what_it_calls() {
    let mut workbook = Workbook::new();
    for (cell, value) in [("A1", 1.0), ("A2", 2.0)] {
        workbook.set_cell_value("Sheet1", cell, value).unwrap();
    }
    for (cell, formula) in [
        ("A3", "SUBTOTAL(9,A1:A2)"),
        ("A4", "IF(FALSE,subtotal(9,A1:A2),0)+3"),
        ("A5", "LEN(\"SUBTOTAL(9,A1)\")"),
        ("B1", "SUBTOTAL(9,A1:A5)"),
        ("B2", "AGGREGATE(9,0,A1:A5)"),
    ] {
        workbook.set_cell_formula("Sheet1", cell, formula).unwrap();
    }
    workbook.calculate_all().unwrap();
    for cell in ["B1", "B2"] {
        let value = workbook.get_cell_value("Sheet1", cell).unwrap();
        let CellValue::Formula { result, .. } = value else {
            panic!("{cell}: {value:?}");
        };
        assert_eq!(result.as_deref(), Some(&CellValue::Number(17.0)), "{cell}");
    }
}

/// A formula that cannot be read may hold a nested total. The result is not calculated
/// then, as adding its stored value could count cells twice.
#[test]
fn a_total_over_an_unreadable_total_is_not_calculated() {
    let mut workbook = Workbook::new();
    workbook.set_cell_value("Sheet1", "A1", 1.0).unwrap();
    let stored = |expr: &str| CellValue::Formula {
        expr: expr.to_string(),
        result: Some(Box::new(CellValue::Number(1.0))),
    };
    let nested = stored("SUBTOTAL(9,A1)+A1.:.A5");
    workbook.set_cell_value("Sheet1", "A2", nested).unwrap();
    for formula in ["SUBTOTAL(9,A1:A2)", "AGGREGATE(9,0,A1:A2)"] {
        let result = workbook.evaluate_formula("Sheet1", formula);
        assert!(result.is_err(), "{formula}: {result:?}");
    }
}
