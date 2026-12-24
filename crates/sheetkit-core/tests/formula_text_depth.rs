//! Formula texts at the input limit that repeat one or two parts of the grammar.
//!
//! Each must end with a value or an error, soon and without exhausting the stack,
//! wherever the text of a formula is read: in the parser, when it is written,
//! moved, or shown, and in the formula of a name.

mod support;

use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Result;
use sheetkit_core::formula::parse_formula;
use sheetkit_core::workbook::{OpenOptions, Workbook};

use support::package::{part_text, with_parts};

/// The most bytes of a formula, by default and in a trusted workbook.
const LIMIT: usize = 32_768;

/// Parts that open something, or come before an operand.
const PREFIXES: [&str; 30] = [
    "#REF!D!",
    "D!#REF!",
    "'S'!#REF!",
    "D!",
    "'S'!",
    "Jan:Mar!",
    "#REF!",
    "[1]",
    "@",
    "-",
    "+",
    "-@",
    "@ -",
    "(",
    "-(",
    "@(",
    "F(",
    "D!F(",
    "SUM (",
    "A1 (",
    "LAMBDA(",
    "LAMBDA([",
    "LET(x,",
    "_xlfn.SINGLE(",
    "{",
    "[",
    "T[",
    "T[[",
    "'",
    "\"",
];

/// Parts that close something, or come after an operand.
const POSTFIXES: [&str; 15] = [
    "%", " %", "#", "()", "(1)", " (1)", ")", ")#", ")%", "}", "]", "[a]", "[[a]]", "!", "['",
];

/// Parts between two operands, with the second one.
const JOINED: [&str; 19] = [
    ":A1", " A1", ",A1", " : A1", "\nA1", ";A1", "+1", "^A1", "&\"\"", "<>x", ":D!A1", ":'S'!A1",
    ":A", ":1", ":F()", " x", ",#REF!A1", "+-@T[a]", "!A1",
];

/// `parts` repeated in turn between `head` and `tail`, of exactly `len` bytes: the first
/// repetition may lack its beginning.
fn repeated(head: &str, parts: &str, tail: &str, len: usize) -> String {
    let room = len - head.len() - tail.len();
    let missing = (parts.len() - room % parts.len()) % parts.len();
    let middle = parts.repeat(room / parts.len() + 1);
    format!("{head}{}{tail}", &middle[missing..missing + room])
}

/// Texts that repeat `parts`, for each kind of operand before and after them.
fn texts(parts: &str) -> Vec<String> {
    let mut texts: Vec<String> = [
        ("", ""),
        ("", "A1"),
        ("", "#REF!A1"),
        ("A1", ""),
        ("F(A1)", ""),
        ("T", "]"),
    ]
    .iter()
    .map(|(head, tail)| repeated(head, parts, tail, LIMIT))
    .collect();
    // Whole repetitions only.
    texts.push(format!("{}A1", parts.repeat((LIMIT - 2) / parts.len())));
    // As deep as the limit of nesting lets the parts be, or nearly.
    texts.push(format!("{}A1", parts.repeat(60)));
    texts.push(format!("A1{}", parts.repeat(60)));
    texts
}

fn all_parts() -> impl Iterator<Item = &'static str> {
    PREFIXES.into_iter().chain(POSTFIXES).chain(JOINED)
}

/// Runs `test` on a thread with a stack of `kib` KiB.
fn on_stack(kib: usize, test: impl FnOnce() + Send + 'static) {
    let thread = std::thread::Builder::new().stack_size(kib * 1024);
    thread.spawn(test).unwrap().join().unwrap();
}

/// Checks that `work` on `text` takes no longer than a scan that is linear in the text
/// needs by far, also in an unoptimized build on a busy machine.
fn soon<T>(text: &str, what: &str, work: impl FnOnce() -> T) -> T {
    let started = Instant::now();
    let result = work();
    let took = started.elapsed();
    let start = text.get(..40).unwrap_or(text);
    assert!(
        took < Duration::from_secs(5),
        "{what} of {start:?}: {took:?}"
    );
    result
}

/// Parses `text`, and calculates it when that does not fail.
fn read(book: &Workbook, text: &str) {
    drop(soon(text, "parse", || parse_formula(text)));
    let _: Result<CellValue> = soon(text, "evaluate", || book.evaluate_formula("Sheet1", text));
}

#[test]
fn one_repeated_part_ends_with_a_value_or_an_error() {
    for kib in [2_048, 512] {
        on_stack(kib, || {
            let book = Workbook::new();
            for text in all_parts().flat_map(texts) {
                read(&book, &text);
            }
        });
    }
}

#[test]
fn two_repeated_parts_end_with_a_value_or_an_error() {
    on_stack(512, || {
        let book = Workbook::new();
        for first in all_parts() {
            for second in all_parts().filter(|second| *second != first) {
                let half = LIMIT / 2;
                for text in [
                    repeated("", &format!("{first}{second}"), "A1", LIMIT),
                    repeated("", first, "A1", half) + &repeated("", second, "", half),
                ] {
                    drop(soon(&text, "parse", || parse_formula(&text)));
                }
                // Text that parses is short.
                let text = format!("{}A1{}", first.repeat(30), second.repeat(30));
                read(&book, &text);
            }
        }
    });
}

/// Chains of operators in parentheses, each the first operand of the next one, make the
/// deepest trees. A caller gets none that is too deep for calls that go down one level
/// each.
#[test]
fn the_deepest_tree_can_be_copied_compared_shown_and_dropped() {
    let nested = |operators: usize| {
        (0..60).fold("1".to_string(), |inner, _| {
            format!("({inner}){}", "+1".repeat(operators))
        })
    };
    let error = parse_formula(&nested(17)).unwrap_err();
    let error = error.resource_metadata().unwrap();
    assert_eq!((error.limit(), error.observed()), (1_024, 1_081));
    assert!(parse_formula(&nested(130)).is_err());
    let deepest = nested(16);
    on_stack(2_048, move || {
        let tree = parse_formula(&deepest).unwrap();
        let copy = tree.clone();
        assert!(copy == tree);
        drop(copy);
        assert!(!format!("{tree:?}").is_empty());
        drop(tree);
    });
}

fn escaped(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

/// A workbook whose sheet S holds `formulas` in column A, as a file stores them.
fn stored(formulas: &[String]) -> Vec<u8> {
    let mut book = Workbook::new();
    book.new_sheet("D").unwrap();
    book.set_sheet_name("Sheet1", "S").unwrap();
    book.set_cell_value("S", "A1", 1.0).unwrap();
    let bytes = book.save_to_buffer().unwrap();
    let part = "xl/worksheets/sheet1.xml";
    let xml = part_text(&bytes, part);
    let rows: String = formulas
        .iter()
        .zip(1..)
        .map(|(text, row)| {
            format!(
                "<row r=\"{row}\"><c r=\"A{row}\"><f>{}</f><v>1</v></c></row>",
                escaped(text)
            )
        })
        .collect();
    let (start, _) = xml.split_once("<sheetData>").unwrap();
    let (_, end) = xml.split_once("</sheetData>").unwrap();
    let xml = format!("{start}<sheetData>{rows}</sheetData>{end}");
    with_parts(&bytes, &[(part, xml)])
}

/// Opens `bytes`, whose repeated formulas compress better than ordinary ones, with the
/// default limits for formulas.
fn opened(bytes: &[u8]) -> Workbook {
    let options = OpenOptions::new().max_compression_ratio(1_000);
    Workbook::open_from_buffer_with_options(bytes, &options).unwrap()
}

/// Every edit and calculation that reads the formulas of a workbook.
#[test]
fn repeated_parts_in_cells_can_be_calculated_and_edited() {
    on_stack(2_048, || {
        let formulas: Vec<String> = all_parts().flat_map(texts).collect();
        let rows = formulas.len();
        let bytes = stored(&formulas);
        let mut book = soon("", "open", || opened(&bytes));
        for (row, text) in (1..).zip(&formulas) {
            let shown = format!("FORMULATEXT(A{row})");
            let _ = soon(text, "FORMULATEXT", || book.evaluate_formula("S", &shown));
            let _ = soon(text, "write", || {
                book.set_cell_formula("D", &format!("B{row}"), text)
            });
        }
        // All formulas together.
        let started = Instant::now();
        let _ = book.calculate_all();
        book.insert_rows("S", 1, 2).unwrap();
        book.set_sheet_name("D", "New name").unwrap();
        book.set_sheet_name("S", "Other").unwrap();
        let saved = book.save_to_buffer().unwrap();
        let mut book = opened(&saved);
        let _ = book.calculate_all();
        assert!(book
            .get_cell_value("Other", &format!("A{}", rows + 2))
            .is_ok());
        assert!(
            started.elapsed() < Duration::from_secs(300),
            "{:?}",
            started.elapsed()
        );
    });
}

#[test]
fn repeated_parts_in_names_end_with_a_value_or_an_error() {
    on_stack(2_048, || {
        let mut book = Workbook::new();
        for text in all_parts().flat_map(texts) {
            if soon(&text, "definition", || {
                book.set_defined_name("Long", &text, None, None)
            })
            .is_ok()
            {
                for formula in ["Long", "SUM(Long,Long)", "INDIRECT(\"Long\")"] {
                    let _ = soon(&text, formula, || book.evaluate_formula("Sheet1", formula));
                }
            }
        }
    });
}
