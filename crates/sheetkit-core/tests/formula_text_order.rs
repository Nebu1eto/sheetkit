//! The order of texts, measured in Excel 16.118 for Mac with an English interface.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::workbook::Workbook;

use support::excel::DataFile;

/// The lists that Excel sorted.
const EXCEL: DataFile = DataFile {
    name: "text_order.tsv",
    text: include_str!("data/excel/text_order.tsv"),
};

/// The number of lists that are sorted as a whole, the sections ordered_1 and on.
const ORDERED: usize = 20;

/// Pairs of texts of which Excel sorts the first one before the second one, and
/// SheetKit the other way round.
const DIFFERENT: &[(&str, &str)] = &[
    // The order of these scripts depends on the language of the collation: Hangul
    // comes before kana in English, after Han characters in Japanese, and before
    // Latin letters in Korean. SheetKit orders them by code point.
    ("가", "あ"),
    ("힣", "一"),
    ("ㅏ", "ア"),
    ("一", "⺀"),
    ("龥", "㐀"),
    // Excel orders these like the text that they stand for, such as "(株)".
    ("㈱", "1"),
    ("㎏", "l"),
    // A bracket that Excel sorts before other symbols.
    ("⌉", "←"),
    // Excel has no order here: "ß " equals "ss ", but is greater than "ssa", which
    // is greater than "ss ".
    ("ssa", "ß "),
    ("ss-", "ß "),
    ("ss12", "ß-"),
];

/// Formulas over the sorted texts in column A and the keys in column B, and Excel's
/// results for every row #; zero is an error value.
const LOOKUPS: &[(&str, &[u32])] = &[
    (
        "MATCH(D!B#,D!A1:A67,1)",
        &[
            24, 25, 28, 33, 35, 36, 41, 54, 57, 54, 14, 41, 43, 15, 17, 15, 47, 53, 51, 47, 8, 9,
            10, 10, 0, 6, 0, 18, 21, 62, 59, 61, 59, 66, 62, 62, 65, 28, 30, 28, 45, 5, 10, 10, 11,
            0, 0, 0,
        ],
    ),
    (
        "LOOKUP(D!B#,D!A1:A67,D!U1:U67)",
        &[
            24, 25, 28, 33, 35, 36, 41, 54, 57, 54, 14, 41, 43, 15, 17, 15, 47, 53, 51, 47, 8, 9,
            10, 10, 0, 6, 0, 18, 21, 62, 59, 61, 59, 66, 62, 62, 65, 28, 30, 28, 45, 5, 10, 10, 11,
            0, 0, 0,
        ],
    ),
    (
        "_xlfn.XMATCH(D!B#,D!A1:A67,1)",
        &[
            25, 26, 29, 34, 36, 37, 42, 55, 58, 55, 15, 42, 44, 16, 18, 16, 48, 54, 52, 48, 9, 10,
            11, 11, 1, 7, 1, 19, 22, 63, 60, 62, 60, 67, 63, 63, 66, 29, 31, 29, 46, 6, 11, 11, 12,
            1, 1, 1,
        ],
    ),
    (
        "_xlfn.XMATCH(D!B#,D!A1:A67,1,2)",
        &[
            25, 26, 29, 34, 36, 37, 42, 55, 58, 55, 15, 42, 44, 16, 18, 16, 48, 54, 52, 48, 9, 10,
            11, 11, 1, 7, 1, 19, 22, 63, 60, 62, 60, 67, 63, 63, 66, 29, 31, 29, 46, 6, 11, 11, 12,
            1, 1, 1,
        ],
    ),
    (
        "_xlfn.XMATCH(D!B#,D!A1:A67,-1)",
        &[
            24, 25, 28, 33, 35, 36, 41, 54, 57, 54, 14, 41, 43, 15, 17, 15, 47, 53, 51, 47, 8, 9,
            10, 10, 0, 6, 0, 18, 21, 62, 59, 61, 59, 66, 62, 62, 65, 28, 30, 28, 45, 5, 10, 10, 11,
            0, 0, 0,
        ],
    ),
    (
        "_xlfn.XMATCH(D!B#,D!A1:A67,-1,2)",
        &[
            24, 25, 28, 33, 35, 36, 41, 54, 57, 54, 14, 41, 43, 15, 17, 15, 47, 53, 51, 47, 8, 9,
            10, 10, 0, 6, 0, 18, 21, 62, 59, 61, 59, 66, 62, 62, 65, 28, 30, 28, 45, 5, 10, 10, 11,
            0, 0, 0,
        ],
    ),
    (
        "COUNTIF(D!A1:A67,\">\"&D!B#)",
        &[
            43, 42, 39, 34, 32, 31, 26, 13, 10, 13, 53, 26, 24, 52, 50, 52, 20, 14, 16, 20, 0, 0,
            0, 0, 0, 61, 67, 49, 46, 5, 8, 6, 8, 1, 5, 5, 2, 39, 37, 39, 22, 62, 57, 57, 56, 67,
            67, 67,
        ],
    ),
    (
        "MATCH(D!A#,D!A1:A67,1)",
        &[
            1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24,
            25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46,
            47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 66, 67,
        ],
    ),
    (
        "LOOKUP(D!A#,D!A1:A67,D!U1:U67)",
        &[
            1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24,
            25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46,
            47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 66, 67,
        ],
    ),
    (
        "_xlfn.XMATCH(D!A#,D!A1:A67,1)",
        &[
            1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24,
            25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46,
            47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 66, 67,
        ],
    ),
    (
        "_xlfn.XMATCH(D!A#,D!A1:A67,1,2)",
        &[
            1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24,
            25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46,
            47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 66, 67,
        ],
    ),
    (
        "_xlfn.XMATCH(D!A#,D!A1:A67,-1)",
        &[
            1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24,
            25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46,
            47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 66, 67,
        ],
    ),
    (
        "_xlfn.XMATCH(D!A#,D!A1:A67,-1,2)",
        &[
            1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24,
            25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46,
            47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 66, 67,
        ],
    ),
    (
        "COUNTIF(D!A1:A67,\">\"&D!A#)",
        &[
            66, 65, 64, 0, 62, 61, 60, 59, 0, 0, 56, 55, 54, 53, 52, 51, 50, 49, 48, 47, 46, 45,
            44, 43, 42, 41, 40, 39, 38, 37, 36, 35, 34, 33, 32, 31, 30, 29, 28, 27, 26, 25, 24, 23,
            22, 21, 20, 19, 18, 17, 16, 15, 14, 13, 12, 11, 10, 9, 8, 7, 6, 5, 4, 3, 2, 1, 0,
        ],
    ),
    (
        "MATCH(D!B#,INDEX(_xlfn._xlws.SORT(D!A1:A67,1,-1),0),-1)",
        &[
            43, 42, 39, 34, 32, 31, 26, 13, 10, 13, 53, 26, 24, 52, 50, 52, 20, 14, 16, 20, 59, 58,
            57, 57, 67, 61, 67, 49, 46, 5, 8, 6, 8, 1, 5, 5, 2, 39, 37, 39, 22, 62, 57, 57, 56, 67,
            67, 67,
        ],
    ),
];

/// The formula and the row of a lookup with another result than Excel's: `COUNTIF`
/// reads "$5" as an amount of money, and Excel did not in its region.
const REGION: (&str, u32) = ("COUNTIF(D!A1:A67,\">\"&D!A#)", 7);

/// The texts of the section `name` in their order.
fn texts(name: &str) -> Vec<String> {
    let cells = EXCEL.section(name).cells;
    let text = |text: &str| text.strip_prefix('\'').unwrap().to_string();
    cells.iter().map(|(_, _, value)| text(value)).collect()
}

fn sheet(columns: &[&[String]]) -> Workbook {
    let mut workbook = Workbook::new();
    workbook.set_sheet_name("Sheet1", "D").unwrap();
    for (column, texts) in ["A", "B"].iter().zip(columns) {
        for (row, text) in (1..).zip(*texts) {
            let text = CellValue::String(text.clone());
            let cell = format!("{column}{row}");
            workbook.set_cell_value("D", &cell, text).unwrap();
        }
    }
    for row in (1..).take(columns[0].len()) {
        let cell = format!("U{row}");
        workbook.set_cell_value("D", &cell, f64::from(row)).unwrap();
    }
    workbook
}

fn number(workbook: &Workbook, formula: &str) -> u32 {
    match workbook.evaluate_formula("D", formula).unwrap() {
        CellValue::Number(number) => number as u32,
        CellValue::Error(_) => 0,
        other => panic!("{formula}: {other:?}"),
    }
}

/// Texts in the order in which Excel sorts them. Every text is less than all that
/// follow it, by `<`, `>`, and SORT alike.
#[test]
fn texts_have_the_order_of_excel() {
    let mut different = Vec::new();
    for list in 1..=ORDERED {
        let texts = texts(&format!("ordered_{list}"));
        let workbook = sheet(&[&texts]);
        let count = texts.len() as u32;
        for (index, text) in (0..count).zip(&texts) {
            for (operator, expected) in [("<", index), (">", count - index - 1)] {
                let row = index + 1;
                let formula = format!("SUMPRODUCT(--(A1:A{count}{operator}A{row}))");
                let result = number(&workbook, &formula);
                if result != expected {
                    different.push(format!("{operator}{text:?}: {result}, Excel {expected}"));
                }
            }
        }
    }
    assert!(different.is_empty(), "{}", different.join("\n"));
}

#[test]
fn known_differences_are_the_reverse_of_excel() {
    for &(first, second) in DIFFERENT {
        let workbook = sheet(&[&[first.to_string(), second.to_string()]]);
        let result = workbook.evaluate_formula("D", "A1>A2").unwrap();
        assert_eq!(result, CellValue::Bool(true), "{first:?} {second:?}");
    }
}

#[test]
fn lookups_search_texts_that_excel_sorted() {
    let (sorted, keys) = (texts("sorted"), texts("keys"));
    let workbook = sheet(&[&sorted, &keys]);
    let mut different = Vec::new();
    for (formula, expected) in LOOKUPS {
        let texts = if formula.contains("D!B#") {
            &keys
        } else {
            &sorted
        };
        assert_eq!(texts.len(), expected.len(), "{formula}");
        for (row, (text, expected)) in (1..).zip(texts.iter().zip(*expected)) {
            if (*formula, row) == REGION {
                continue;
            }
            let formula = formula.replace('#', &format!("{row}"));
            let result = number(&workbook, &formula);
            if result != *expected {
                different.push(format!("{formula} {text:?}: {result}, Excel {expected}"));
            }
        }
    }
    assert!(different.is_empty(), "{}", different.join("\n"));
}
