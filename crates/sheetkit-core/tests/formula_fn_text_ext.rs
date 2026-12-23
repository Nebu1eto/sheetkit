//! The text functions of `text_ext.rs` against results that were measured in Excel
//! 16.118 for Mac.
//!
//! Measured results that depend on the computer are not among the cases: the
//! characters of the codes 128 to 255, for which SheetKit always uses
//! Windows-1252, and what NUMBERVALUE makes of currency signs and of dates that
//! are written with slashes or points. Nor are results that show how other
//! functions differ from Excel: LEN, FIND, and MID count a character outside the
//! Basic Multilingual Plane once, LOWER and UPPER know letters that Excel does
//! not, and function names are known without their stored prefix.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::workbook::Workbook;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "text_ext.tsv",
    text: include_str!("data/excel/text_ext.tsv"),
};

#[test]
fn text_functions_give_the_results_of_excel() {
    EXCEL.check("cases", 1e-14);
}

/// The result of `formula` in a workbook without data.
fn result_of(formula: &str) -> CellValue {
    Workbook::new().evaluate_formula("Sheet1", formula).unwrap()
}

#[test]
fn char_and_code_use_windows_1252() {
    let text = |text: &str| CellValue::String(text.to_string());
    for (code, character) in [
        (128, "\u{20ac}"),
        (129, "\u{81}"),
        (141, "\u{8d}"),
        (143, "\u{8f}"),
        (144, "\u{90}"),
        (150, "\u{2013}"),
        (157, "\u{9d}"),
        (159, "\u{178}"),
        (160, "\u{a0}"),
        (163, "\u{a3}"),
        (255, "\u{ff}"),
    ] {
        assert_eq!(result_of(&format!("CHAR({code})")), text(character));
        let reversed = result_of(&format!("CODE(CHAR({code}))"));
        assert_eq!(reversed, CellValue::Number(f64::from(code)));
    }
    // Excel's result depends on the language of its computer.
    for other in ["\u{ac00}", "\u{80}", "\u{1f600}"] {
        let formula = format!("IFERROR(CODE(\"{other}\"),0)");
        let result = Workbook::new().evaluate_formula("Sheet1", &formula);
        assert!(result.is_err(), "{other:?} gave {result:?}");
    }
}
