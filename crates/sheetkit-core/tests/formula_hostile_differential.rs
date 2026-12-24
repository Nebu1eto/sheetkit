//! Random and hostile formulas over a hostile workbook. No formula may panic, exceed its
//! limits, or change the workbook when it fails; a formula cell shows what
//! evaluate_formula gives; and a calculated workbook holds only values that Excel opens.
//!
//! SHEETKIT_DIFF_CASES sets the number of formulas and SHEETKIT_FUZZ_SEED the seed.
//! SHEETKIT_FUZZ_LOG names files, one for each thread, that receive each formula before
//! it runs, so that the last one is known when the process ends, and the workbook of the
//! first 499 formulas. SHEETKIT_FUZZ_REPLAY names a file with one formula in each line;
//! these run first and print their results.

#[path = "../../../security/fuzz_formula.rs"]
mod fuzz_formula;
mod support;

use std::cell::{Cell, RefCell};
use std::collections::BTreeMap;
use std::fmt::Write as _;
use std::io::Write as _;
use std::panic::{self, AssertUnwindSafe};
use std::time::{Duration, Instant};

use fuzz_formula::{functions, Formulas, TABLE_COUNT};
use sheetkit_core::cell::CellValue;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::formula::parser::parse_formula;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::workbook::Workbook;
use support::package::{part_text, with_part, with_parts};

/// The most bytes of a text that a formula may build here.
const TEXT_LIMIT: u64 = 100_000;
/// The most elements of one array.
const ARRAY_LIMIT: usize = 1 << 21;
/// Far more than any formula needs under the limits, also on a busy machine.
const TIME_LIMIT: Duration = Duration::from_secs(60);

/// Formulas measured in Excel, which call every function with valid arguments.
const MEASURED: [&str; 14] = [
    include_str!("data/excel/aggregate.tsv"),
    include_str!("data/excel/database.tsv"),
    include_str!("data/excel/date_ext.tsv"),
    include_str!("data/excel/dynamic_array.tsv"),
    include_str!("data/excel/engineering.tsv"),
    include_str!("data/excel/engineering_ext.tsv"),
    include_str!("data/excel/financial_ext.tsv"),
    include_str!("data/excel/lambda.tsv"),
    include_str!("data/excel/math_trig.tsv"),
    include_str!("data/excel/matrix.tsv"),
    include_str!("data/excel/reference.tsv"),
    include_str!("data/excel/stat_dist.tsv"),
    include_str!("data/excel/stat_regression.tsv"),
    include_str!("data/excel/text_ext.tsv"),
];

fn limits() -> FormulaLimits {
    FormulaLimits {
        per_formula_read_bytes: 16 << 20,
        per_formula_output_bytes: TEXT_LIMIT,
        operation_range_cells: 1 << 19,
        operation_evaluation_steps: 1 << 18,
        operation_match_work: 1 << 22,
        operation_output_bytes: 8 << 20,
        operation_read_bytes: 8 << 20,
        ..FormulaLimits::secure_default()
    }
}

fn environment_number(name: &str, default: u64) -> u64 {
    let value = std::env::var(name).ok();
    value.map_or(default, |value| value.parse().unwrap())
}

/// splitmix64, reduced to numbers below a bound.
struct Random(u64);

impl Random {
    fn below(&mut self, bound: usize) -> usize {
        self.0 = self.0.wrapping_add(0x9E37_79B9_7F4A_7C15);
        let mut value = self.0;
        value = (value ^ (value >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
        value = (value ^ (value >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
        ((value ^ (value >> 31)) % bound as u64) as usize
    }
}

/// Parts of texts whose order is special in Excel.
const TEXT_PARTS: [&str; 40] = [
    "a",
    "A",
    "b",
    "z",
    "s",
    "ss",
    "\u{DF}",
    "\u{1E9E}",
    "e",
    "\u{E9}",
    "e\u{301}",
    "\u{E8}",
    "\u{C9}",
    "\u{E6}",
    "ae",
    "\u{F8}",
    "\u{130}",
    "\u{131}",
    "i",
    "\u{30AB}",
    "\u{304B}",
    "\u{FF76}",
    "\u{FF9E}",
    "\u{3099}",
    "\u{30FC}",
    "\u{D55C}",
    "\u{1112}\u{1161}\u{11AB}",
    "\u{6F22}",
    "-",
    "'",
    "_",
    " ",
    "1",
    "\u{BD}",
    "\u{2122}",
    "\u{1}",
    "\u{1F600}",
    "\u{200D}",
    "\u{308}",
    "\u{3A9}",
];

fn random_text(random: &mut Random) -> String {
    let count = random.below(7);
    (0..count)
        .map(|_| TEXT_PARTS[random.below(TEXT_PARTS.len())])
        .collect()
}

fn random_value(random: &mut Random) -> CellValue {
    const NUMBERS: [f64; 12] = [
        0.0,
        1.0,
        -1.0,
        2.0,
        0.1,
        0.30000000000000004,
        0.3,
        1e308,
        -1e308,
        5e-324,
        45000.0,
        1e15,
    ];
    const ERRORS: [&str; 3] = ["#N/A", "#DIV/0!", "#REF!"];
    match random.below(9) {
        0..=2 => CellValue::Number(NUMBERS[random.below(NUMBERS.len())]),
        3..=5 => CellValue::String(random_text(random)),
        6 => CellValue::Bool(random.below(2) == 1),
        7 => CellValue::Error(ERRORS[random.below(ERRORS.len())].to_string()),
        _ => CellValue::Empty,
    }
}

fn formula(text: &str) -> CellValue {
    CellValue::Formula {
        expr: text.to_string(),
        result: None,
    }
}

/// A workbook with the sheets, names, and the table that the formulas refer to. The
/// sheet C is empty.
fn workbook(random: &mut Random) -> Workbook {
    let mut book = Workbook::new();
    book.set_sheet_name("Sheet1", "D").unwrap();
    for sheet in ["Jan", "Feb", "C"] {
        book.new_sheet(sheet).unwrap();
    }
    for row in 1..=30 {
        for (index, column) in ["A", "B", "C", "D", "E", "F", "G", "H"].iter().enumerate() {
            let value = match index {
                0 | 4 | 5 => CellValue::Number(f64::from(row) * (index as f64 + 0.5)),
                1 => CellValue::String(random_text(random)),
                _ => random_value(random),
            };
            book.set_cell_value("D", &format!("{column}{row}"), value)
                .unwrap();
        }
    }
    for row in 1..=60 {
        for column in ["K", "L", "M"] {
            let value = random_value(random);
            book.set_cell_value("D", &format!("{column}{row}"), value)
                .unwrap();
        }
    }
    for (cell, text) in [
        ("J1", "A1*2"),
        ("J2", "SUM(A1:A9)"),
        ("J3", "1/0"),
        ("J4", "B1&\"x\""),
    ] {
        book.set_cell_value("D", cell, formula(text)).unwrap();
    }
    for (sheet, value) in [("Jan", 3.0), ("Feb", 4.0)] {
        book.set_cell_value(sheet, "A1", value).unwrap();
        book.set_cell_value(sheet, "B2", "text").unwrap();
    }
    for (name, text) in [
        ("One", "D!$A$1"),
        ("Block", "D!$A$1:$C$5"),
        ("Twice", "D!$A$1:$A$3*2"),
        ("Loop", "Pool+1"),
        ("Pool", "Loop+1"),
        ("Inc", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)"),
        (
            "Cnt",
            "_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n=0,0,1+Cnt(_xlpm.n-1)))",
        ),
        (
            "Fib",
            "_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n<2,_xlpm.n,Fib(_xlpm.n-1)+Fib(_xlpm.n-2)))",
        ),
        ("Dyn", "OFFSET(D!$A$1,0,0,COUNT(D!$A$1:$A$4),1)"),
    ] {
        book.set_defined_name(name, text, None, None).unwrap();
    }
    let column = |name: &str| TableColumn {
        name: name.to_string(),
        totals_row_function: None,
        totals_row_label: None,
    };
    let table = TableConfig {
        name: "Sales".to_string(),
        display_name: "Sales".to_string(),
        range: "P1:Q5".to_string(),
        columns: vec![column("Item"), column("Qty")],
        ..TableConfig::default()
    };
    book.add_table("D", &table).unwrap();
    for row in 2..=5 {
        book.set_cell_value("D", &format!("P{row}"), "item")
            .unwrap();
        book.set_cell_value("D", &format!("Q{row}"), f64::from(row))
            .unwrap();
    }
    for sheet in ["Y", "T"] {
        book.new_sheet(sheet).unwrap();
    }
    book.set_defined_name("Spill", "_xlfn.ANCHORARRAY(Y!$A$1)", None, None)
        .unwrap();
    for (cell, value) in [("A1", "Item"), ("B1", "Qty"), ("A2", "item")] {
        book.set_cell_value("T", cell, value).unwrap();
    }
    let table = TableConfig {
        name: "Here".to_string(),
        display_name: "Here".to_string(),
        range: "A1:B5".to_string(),
        ..table
    };
    book.add_table("T", &table).unwrap();
    // Some workbooks have the stored numbers only.
    let mut book = with_dynamic_arrays(&book, random.below(4) > 0);
    disturb(&mut book, random);
    book.calculate_all().unwrap();
    book
}

/// The cell metadata that Excel stores for dynamic arrays.
const METADATA: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
    "\n",
    r#"<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
    r#"xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">"#,
    r#"<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" "#,
    r#"cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst>"#,
    r#"<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">"#,
    r#"<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>"#,
    r#"</futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>"#,
    r#"</metadata>"#
);

/// The dynamic arrays of the sheet Y: the cell, the stored range, and the formula. Their
/// sizes follow the number in H1, and the cell J3 blocks the one in J1.
const DYNAMIC: [(&str, &str, &str); 5] = [
    ("A1", "A1:A3", "_xlfn.SEQUENCE($H$1)"),
    (
        "C1",
        "C1:C2",
        "_xlfn._xlws.FILTER(D!$A$1:$A$9,D!$A$1:$A$9&gt;$H$1,\"none\")",
    ),
    (
        "E1",
        "E1:F5",
        "_xlfn._xlws.SORT(_xlfn.ANCHORARRAY(A1),,-1)*{1,2}",
    ),
    ("J1", "J1", "_xlfn.SEQUENCE(4)"),
    ("L1", "L1:M6", "_xlfn.SEQUENCE(IF($H$1&gt;4,2,6),2)"),
];

/// Fills the sheet Y of `book` with [`DYNAMIC`] as a file stores them, or, without
/// `is_dynamic`, with their values only, and adds formulas that read them.
fn with_dynamic_arrays(book: &Workbook, is_dynamic: bool) -> Workbook {
    let mut rows = vec![String::new(); 3];
    for (cell, range, text) in DYNAMIC {
        let formula = match is_dynamic {
            true => format!(" cm=\"1\"><f t=\"array\" ref=\"{range}\">{text}</f>"),
            false => ">".to_string(),
        };
        write!(rows[0], "<c r=\"{cell}\"{formula}<v>7</v></c>").unwrap();
        if cell == "E1" {
            rows[0] += "<c r=\"H1\"><v>3</v></c>";
        }
    }
    rows[0] += "<c r=\"O1\"><f>COUNT(A1:A9)</f></c>";
    rows[1] += "<c r=\"A2\"><v>2</v></c><c r=\"C2\"><v>555</v></c>";
    rows[1] += "<c r=\"O2\"><f>SUM(_xlfn.ANCHORARRAY(C1))</f></c>";
    rows[2] += "<c r=\"A3\"><v>3</v></c><c r=\"J3\" t=\"b\"><v>1</v></c>";
    let mut data = String::new();
    for (index, cells) in rows.iter().enumerate() {
        write!(data, "<row r=\"{}\">{cells}</row>", index + 1).unwrap();
    }
    let bytes = book.save_to_buffer().unwrap();
    let edited = |part: &str, from: &str, to: String| {
        let text = part_text(&bytes, part);
        let result = text.replacen(from, &to, 1);
        assert_ne!(result, text, "{from} is not in {part}");
        result
    };
    let sheet = "xl/worksheets/sheet5.xml";
    let rels = "xl/_rels/workbook.xml.rels";
    let types = "[Content_Types].xml";
    let mut parts = vec![(
        sheet,
        edited(
            sheet,
            "<sheetData/>",
            format!("<sheetData>{data}</sheetData>"),
        ),
    )];
    if is_dynamic {
        let link = r#"<Relationship Id="rIdMetadata" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>"#;
        let kind = r#"<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>"#;
        parts.push(("xl/metadata.xml", METADATA.to_string()));
        parts.push((rels, edited(rels, "</Relationships>", link.to_string())));
        parts.push((types, edited(types, "</Types>", kind.to_string())));
    }
    Workbook::open_from_buffer(&with_parts(&bytes, &parts)).unwrap()
}

/// Changes the sizes of the dynamic arrays, or puts a cell in their way or clears it.
fn disturb(book: &mut Workbook, random: &mut Random) {
    let size = random.below(9) as f64;
    book.set_cell_value("Y", "H1", size).unwrap();
    let cell = ["A2", "A5", "C2", "F3", "J3", "M2"][random.below(6)];
    let value = match random.below(3) {
        0 => random_value(random),
        _ => CellValue::Empty,
    };
    book.set_cell_value("Y", cell, value).unwrap();
}

/// Whether `formula` reads the sheet Y only from the first cells of its arrays on, so that
/// it sees their current size also before the next calculation.
fn reads_current_arrays(formula: &str) -> bool {
    formula.split("Y!").skip(1).all(|rest| {
        DYNAMIC.iter().any(|(cell, ..)| {
            let next = rest.strip_prefix(cell).map(|rest| rest.chars().next());
            next.is_some_and(|next| !next.is_some_and(|next| next.is_ascii_digit() || next == ':'))
        })
    })
}

/// The formulas of the measured files.
fn measured_formulas() -> Vec<&'static str> {
    let lines = MEASURED.iter().flat_map(|text| text.lines());
    lines
        .filter(|line| line.starts_with("o\t") || line.starts_with("a\t"))
        .filter_map(|line| line.split('\t').nth(3))
        .filter(|formula| !formula.contains('\\'))
        .collect()
}

/// The places of the arguments in `formula`, those of inner calls included.
fn argument_spans(formula: &str) -> Vec<(usize, usize)> {
    let mut spans = Vec::new();
    let mut starts = Vec::new();
    let mut quote = None;
    for (index, character) in formula.char_indices() {
        match (quote, character) {
            (Some(open), _) if open == character => quote = None,
            (Some(_), _) => {}
            (None, '"' | '\'') => quote = Some(character),
            (None, '{' | '[') => quote = Some(if character == '{' { '}' } else { ']' }),
            (None, '(') => starts.push(index + 1),
            (None, ',' | ')') => {
                if let Some(start) = starts.pop() {
                    spans.push((start, index));
                    if character == ',' {
                        starts.push(index + 1);
                    }
                }
            }
            _ => {}
        }
    }
    spans
}

/// The next formula: one of the grammar, or a measured one with other arguments.
fn next_formula(random: &mut Random, measured: &[&str], is_local: bool) -> String {
    let choice = random.below(10);
    let expression = |random: &mut Random, parts: usize, depth: usize| {
        let mut below = |bound: usize| random.below(bound);
        Formulas::new(&mut below, parts, is_local).expression(depth)
    };
    if choice < 3 {
        return expression(random, 60, 4);
    }
    if choice < 6 {
        // Each function in turn, with plain arguments.
        let function = &functions()[random.below(functions().len())];
        let mut below = |bound: usize| random.below(bound);
        return Formulas::new(&mut below, 300, is_local).call(function, 2);
    }
    let mut formula = measured[random.below(measured.len())].to_string();
    for _ in 0..1 + random.below(3) {
        let spans = argument_spans(&formula);
        if spans.is_empty() || formula.len() > 2_000 {
            break;
        }
        let (start, end) = spans[random.below(spans.len())];
        let argument = match random.below(6) {
            0 => {
                let other = measured[random.below(measured.len())];
                let spans = argument_spans(other);
                match spans.len() {
                    0 => other.to_string(),
                    count => {
                        let (start, end) = spans[random.below(count)];
                        other[start..end].to_string()
                    }
                }
            }
            1 => String::new(),
            2 => expression(random, 20, 2),
            _ => expression(random, 1, 0),
        };
        formula.replace_range(start..end, &argument);
    }
    formula
}

thread_local! {
    static PANIC: RefCell<Option<String>> = const { RefCell::new(None) };
    static IS_GUARDED: Cell<bool> = const { Cell::new(false) };
}

/// Runs `body`; a panic becomes its place and message.
fn guarded<T>(body: impl FnOnce() -> T) -> std::result::Result<T, String> {
    IS_GUARDED.set(true);
    let result = panic::catch_unwind(AssertUnwindSafe(body));
    IS_GUARDED.set(false);
    result.map_err(|_| {
        PANIC
            .with_borrow_mut(Option::take)
            .unwrap_or_else(|| "a panic without a message".to_string())
    })
}

/// Keeps the message of a panic for [`guarded`] and prints it only outside a formula.
fn record_panics() {
    let default_hook = panic::take_hook();
    panic::set_hook(Box::new(move |info| {
        if IS_GUARDED.get() {
            PANIC.with_borrow_mut(|last| *last = Some(format!("panic: {info}")));
        } else {
            default_hook(info);
        }
    }));
}

/// The failures by kind: how many, and the shortest formulas.
#[derive(Default)]
struct Findings {
    by_kind: BTreeMap<String, (usize, Vec<String>)>,
    /// Cells of calculated files that were checked: with an error, and with a number.
    cells: (usize, usize),
    /// Dynamic arrays over several cells in these files.
    arrays: usize,
    /// Formulas with a value, and those of them whose cell shows no error.
    values: (usize, usize),
}

impl Findings {
    fn add(&mut self, kind: impl Into<String>, detail: String) {
        let (count, details) = self.by_kind.entry(kind.into()).or_default();
        *count += 1;
        details.push(detail);
        details.sort_by_key(String::len);
        details.truncate(12);
    }

    fn merge(&mut self, other: Self) {
        for (kind, (count, details)) in other.by_kind {
            let added = details.len();
            for detail in details {
                self.add(kind.clone(), detail);
            }
            // Those whose formula was not kept.
            self.by_kind.entry(kind).or_default().0 += count - added;
        }
        self.cells.0 += other.cells.0;
        self.cells.1 += other.cells.1;
        self.arrays += other.arrays;
        self.values.0 += other.values.0;
        self.values.1 += other.values.1;
    }

    fn assert_none(&self) {
        let mut report = String::new();
        for (kind, (count, details)) in &self.by_kind {
            writeln!(report, "{count} x {kind}").unwrap();
            for detail in details {
                let detail: String = detail.chars().take(1_500).collect();
                writeln!(report, "    {detail}").unwrap();
            }
        }
        assert!(report.is_empty(), "{report}");
    }
}

/// The value that some formulas have before the calculation.
const STORED_VALUE: &str = "<v>987654</v>";

/// The error codes that Excel opens in a cell.
const STORED_ERRORS: [&str; 9] = [
    "#NULL!",
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#NUM!",
    "#N/A",
    "#GETTING_DATA",
    "#BUSY!",
];

/// What a cell stores for `value`, the result of its formula.
fn stored(value: CellValue) -> CellValue {
    match value {
        CellValue::Empty => CellValue::Number(0.0),
        CellValue::Date(number) => CellValue::Number(number),
        CellValue::Error(code) if !STORED_ERRORS.contains(&code.as_str()) => {
            CellValue::Error("#VALUE!".to_string())
        }
        value => value,
    }
}

/// The value that evaluate_formula gave, or the error that a cell shows for a failure
/// which does not end the calculation of a workbook.
fn cell_result(result: Result<CellValue>) -> std::result::Result<CellValue, Error> {
    let error = |code: &str| Ok(CellValue::Error(code.to_string()));
    match result {
        Ok(value) => Ok(stored(value)),
        Err(Error::UnknownFunction { .. }) => error("#NAME?"),
        Err(Error::FormulaError(code)) if STORED_ERRORS.contains(&code.as_str()) => error(&code),
        Err(other @ (Error::ResourceLimitExceeded(_) | Error::CircularReference { .. })) => {
            Err(other)
        }
        Err(_) => error("#VALUE!"),
    }
}

/// Whether two runs of `formula` can differ.
fn is_volatile(formula: &str) -> bool {
    ["RAND", "NOW(", "TODAY("]
        .iter()
        .any(|name| formula.to_uppercase().contains(name))
}

/// Whether `formula` may refer to several cells. evaluate_formula has no place of its own
/// and takes the first of them where a cell takes the one in its row. Two of the dynamic
/// arrays have several columns.
fn may_hold_range(formula: &str) -> bool {
    [
        ":", "Block", "Twice", "Dyn", "Sales", "OFFSET", "INDIRECT", "Y!E1", "Y!L1",
    ]
    .iter()
    .any(|part| formula.contains(part))
}

/// Whether `result` is what the cell shows, to the last bit of a number.
fn is_shown(
    result: &std::result::Result<std::result::Result<CellValue, Error>, String>,
    shown: Option<&CellValue>,
) -> bool {
    match (result, shown) {
        (Ok(Ok(CellValue::Number(a))), Some(CellValue::Number(b))) => a.to_bits() == b.to_bits(),
        (Ok(Ok(value)), Some(shown)) => value == shown,
        _ => false,
    }
}

/// The cells of every sheet with data that formulas read.
fn other_cells(book: &Workbook) -> String {
    let sheets = ["D", "Jan", "Feb", "Y"];
    let rows = sheets.map(|sheet| book.get_rows(sheet).unwrap());
    format!("{rows:?}")
}

/// What is wrong with a value of a result, if anything.
fn wrong_value(value: &CellValue) -> Option<&'static str> {
    match value {
        CellValue::Number(number) | CellValue::Date(number) if !number.is_finite() => {
            Some("a number that is not finite")
        }
        CellValue::String(text) if text.len() as u64 > TEXT_LIMIT => Some("a text over the limit"),
        CellValue::Formula { .. } | CellValue::RichString(_) => Some("a value of a cell"),
        _ => None,
    }
}

/// The workbook that formulas are checked in.
struct Subject {
    book: Workbook,
    /// What [`other_cells`] gives for it.
    clean: String,
    /// Whether its dynamic arrays do not have their new size yet.
    is_disturbed: bool,
}

impl Subject {
    fn new(random: &mut Random) -> Self {
        let book = workbook(random);
        let clean = other_cells(&book);
        Self {
            book,
            clean,
            is_disturbed: false,
        }
    }

    fn disturb(&mut self, random: &mut Random) {
        disturb(&mut self.book, random);
        self.clean = other_cells(&self.book);
        self.is_disturbed = true;
    }

    fn calculate(&mut self) -> std::result::Result<Result<()>, String> {
        let result = guarded(|| self.book.calculate_all_with_limits(limits()));
        if self.is_disturbed && matches!(result, Ok(Ok(()))) {
            self.clean = other_cells(&self.book);
            self.is_disturbed = false;
        }
        result
    }
}

/// Checks one formula. Returns whether evaluate_formula gave a value.
fn check_formula(
    subject: &mut Subject,
    formula_text: &str,
    is_local: bool,
    findings: &mut Findings,
) -> bool {
    let was_disturbed = subject.is_disturbed;
    let book = &mut subject.book;
    let single = guarded(|| book.evaluate_formula_with_limits("C", formula_text, limits()));
    let array = guarded(|| book.evaluate_formula_array_with_limits("C", formula_text, limits()));
    let single = match single {
        Ok(single) => single,
        Err(panic) => {
            findings.add(panic, format!("evaluate_formula: {formula_text}"));
            return false;
        }
    };
    if let Some(problem) = single.as_ref().ok().and_then(wrong_value) {
        findings.add(problem, formula_text.to_string());
    }
    match array {
        Err(panic) => findings.add(panic, format!("evaluate_formula_array: {formula_text}")),
        Ok(Err(_)) => {}
        Ok(Ok(rows)) => {
            let width = rows.first().map_or(0, Vec::len);
            if width == 0 || rows.iter().any(|row| row.len() != width) {
                findings.add("an array without a shape", formula_text.to_string());
            }
            if rows.len().saturating_mul(width) > ARRAY_LIMIT {
                findings.add("an array over the limit", formula_text.to_string());
            }
            if let Some(problem) = rows.iter().flatten().find_map(wrong_value) {
                findings.add(format!("{problem} in an array"), formula_text.to_string());
            }
        }
    }

    let is_value = single.is_ok();
    if book.set_cell_formula("C", "A1", formula_text).is_err() {
        return is_value;
    }
    let calculated = subject.calculate();
    let Subject { book, clean, .. } = subject;
    let shown = match book.get_cell_value("C", "A1") {
        Ok(CellValue::Formula { result, .. }) => result.map(|value| *value),
        other => {
            findings.add("a lost formula", format!("{formula_text} -> {other:?}"));
            None
        }
    };
    match calculated {
        Err(panic) => findings.add(panic, format!("calculate_all: {formula_text}")),
        Ok(Err(error)) => {
            if shown.is_some() || other_cells(book) != *clean {
                findings.add(
                    "a change after an error",
                    format!("{formula_text} -> {error}"),
                );
            }
            let is_cycle = matches!(error, Error::CircularReference { .. });
            if is_value && !(is_cycle || matches!(error, Error::ResourceLimitExceeded(_))) {
                findings.add(
                    "calculate_all fails alone",
                    format!("{formula_text} -> {error}"),
                );
            }
        }
        Ok(Ok(())) if is_local || is_volatile(formula_text) => {}
        Ok(Ok(())) => {
            // Read through a reference, the formula has the same place as in the cell.
            let referred = guarded(|| book.evaluate_formula_with_limits("C", "A1", limits()));
            let mut results = vec![("a reference", referred.map(cell_result))];
            // A cell shows an error for a formula that evaluate_formula refuses.
            let is_refused = matches!(&single, Err(Error::Internal(text))
                if text.starts_with("SheetKit does not calculate"));
            if is_refused {
                let is_kept = |code: &String| ["#VALUE!", "#NAME?"].contains(&code.as_str());
                if !matches!(&shown, Some(CellValue::Error(code)) if is_kept(code)) {
                    let detail = format!("{formula_text} -> the cell {shown:?}");
                    findings.add("a value for a refused formula", detail);
                }
            } else if !may_hold_range(formula_text)
                && (!was_disturbed || reads_current_arrays(formula_text))
            {
                results.push(("evaluate_formula", Ok(cell_result(single))));
            }
            for (way, result) in results {
                if !is_shown(&result, shown.as_ref()) {
                    let detail = format!("{formula_text} -> {result:?} but the cell {shown:?}");
                    findings.add(format!("another result by {way}"), detail);
                }
            }
        }
    }
    is_value
}

/// Puts `formula_text` in a cell of a table, where references such as `[@Qty]` are valid,
/// and checks its stored text and its result.
fn check_in_table(
    subject: &mut Subject,
    formula_text: &str,
    is_local: bool,
    findings: &mut Findings,
) {
    let place = ("T", "B3");
    subject
        .book
        .set_cell_value("C", "A1", CellValue::Empty)
        .unwrap();
    let stored_text = |book: &Workbook| match book.get_cell_value(place.0, place.1) {
        Ok(CellValue::Formula { expr, .. }) => expr,
        other => format!("{other:?}"),
    };
    if subject
        .book
        .set_cell_formula(place.0, place.1, formula_text)
        .is_err()
    {
        return;
    }
    let first = stored_text(&subject.book);
    let again = subject.book.set_cell_formula(place.0, place.1, &first);
    let second = stored_text(&subject.book);
    if again.is_err() || first != second {
        findings.add(
            "a stored formula that changes when it is written again",
            format!("{formula_text} -> {first} and then {again:?} {second}"),
        );
    }
    match subject.calculate() {
        Err(panic) => findings.add(panic, format!("calculate_all in a table: {formula_text}")),
        Ok(Ok(())) if !is_local && !is_volatile(formula_text) => {
            let shown = match subject.book.get_cell_value(place.0, place.1) {
                Ok(CellValue::Formula { result, .. }) => result.map(|value| *value),
                _ => None,
            };
            let referred = guarded(|| {
                subject
                    .book
                    .evaluate_formula_with_limits("C", "T!B3", limits())
            });
            let result = referred.map(cell_result);
            if !is_shown(&result, shown.as_ref()) {
                let detail = format!("{formula_text} -> {result:?} but the cell {shown:?}");
                findings.add("another result by a reference to a table", detail);
            }
        }
        Ok(_) => {}
    }
    subject
        .book
        .set_cell_value(place.0, place.1, CellValue::Empty)
        .unwrap();
}

/// Threads that share the formulas, each with a seed of its own.
const SHARDS: u64 = 3;

#[test]
fn hostile_formulas_stay_within_their_limits() {
    record_panics();
    let cases = environment_number("SHEETKIT_DIFF_CASES", 1_000).div_ceil(SHARDS);
    let seed = environment_number("SHEETKIT_FUZZ_SEED", 0x5EED);
    let shards: Vec<_> = (0..SHARDS)
        .map(|shard| {
            let seed = seed.wrapping_mul(SHARDS).wrapping_add(shard);
            std::thread::spawn(move || run_shard(cases, shard, seed))
        })
        .collect();
    let mut all = Findings::default();
    if let Some(path) = std::env::var_os("SHEETKIT_FUZZ_REPLAY") {
        replay(&std::fs::read_to_string(path).unwrap(), &mut all);
    }
    for shard in shards {
        all.merge(shard.join().unwrap());
    }
    let (errors, numbers) = all.cells;
    let (values, plain) = all.values;
    println!("{values} formulas with a value, {plain} of them no error");
    println!(
        "{errors} errors, {numbers} numbers, and {} arrays in files",
        all.arrays
    );
    all.assert_none();
    assert!(plain > 0 && errors > 0 && numbers > 0);
}

/// Prints the results of the formulas in the lines of `text` and checks them.
fn replay(text: &str, findings: &mut Findings) {
    let mut subject = Subject::new(&mut Random(1));
    for text in text.lines() {
        let book = &subject.book;
        let single = guarded(|| book.evaluate_formula_with_limits("C", text, limits()));
        let array = guarded(|| book.evaluate_formula_array_with_limits("C", text, limits()));
        let array: String = format!("{array:?}").chars().take(300).collect();
        println!("{text}\n    {single:?}\n    {array}");
        check_formula(&mut subject, text, false, findings);
        check_in_table(&mut subject, text, false, findings);
    }
}

/// Checks `cases` random formulas, and workbooks that hold them.
fn run_shard(cases: u64, shard: u64, seed: u64) -> Findings {
    let mut random = Random(seed);
    let measured = measured_formulas();
    let mut findings = Findings::default();
    let mut subject = Subject::new(&mut random);
    let mut log = std::env::var("SHEETKIT_FUZZ_LOG").ok().map(|path| {
        std::fs::write(
            format!("{path}.{shard}.xlsx"),
            subject.book.save_to_buffer().unwrap(),
        )
        .unwrap();
        std::fs::File::create(format!("{path}.{shard}.txt")).unwrap()
    });
    let mut slowest = (Duration::ZERO, String::new());
    let mut batch = Vec::new();
    for case in 0..cases {
        if case % 500 == 499 {
            subject = Subject::new(&mut random);
        }
        if random.below(8) == 0 {
            subject.disturb(&mut random);
        }
        let is_local = random.below(5) == 0;
        let text = next_formula(&mut random, &measured, is_local);
        if let Some(log) = &mut log {
            writeln!(log, "{text}").unwrap();
        }
        let start = Instant::now();
        let is_value = check_formula(&mut subject, &text, is_local, &mut findings);
        let shown = format!("{:?}", subject.book.get_cell_value("C", "A1"));
        findings.values.0 += usize::from(is_value);
        findings.values.1 += usize::from(is_value && !shown.contains("Error("));
        if text.contains('[') || random.below(8) == 0 {
            check_in_table(&mut subject, &text, is_local, &mut findings);
        }
        let time = start.elapsed();
        if time > TIME_LIMIT {
            findings.add("a slow formula", format!("{time:?}: {text}"));
        }
        if time > slowest.0 {
            slowest = (time, text.clone());
        }
        batch.push(text);
        if batch.len() == 24 {
            let book = &mut subject.book;
            book.set_cell_value("C", "A1", CellValue::Empty).unwrap();
            check_workbook(book, &batch, &mut random, &mut findings);
            batch.clear();
        }
    }
    let (time, text) = slowest;
    let text: String = text.chars().take(500).collect();
    println!("seed {seed}, {cases} formulas, the slowest in {time:?}: {text}");
    findings
}

/// A range for an array formula in `cell`, which can be reversed, too large, or absent.
fn array_range(random: &mut Random, column: &str, row: usize) -> String {
    match random.below(12) {
        0 => format!("{column}{row}:A1"),
        1 => format!("{column}{row}:XFE1048577"),
        2 => String::new(),
        3 => "A0:B-1".to_string(),
        4 => format!("{column}{row}:{column}1048576"),
        5 => format!("ZZ9:{column}{row}"),
        6 => format!("{column}{row}"),
        _ => format!("{column}{row}:{column}{}", row + random.below(4)),
    }
}

/// Puts `batch` on the sheet C as ordinary, array, and dynamic formulas, calculates, and
/// checks what a file of the workbook holds.
fn check_workbook(book: &Workbook, batch: &[String], random: &mut Random, findings: &mut Findings) {
    let mut scratch = Workbook::new();
    let mut rows = String::new();
    for (index, text) in batch.iter().enumerate() {
        if scratch.set_cell_formula("Sheet1", "A1", text).is_err() {
            continue;
        }
        let Ok(CellValue::Formula { expr, .. }) = scratch.get_cell_value("Sheet1", "A1") else {
            continue;
        };
        if expr.chars().any(|character| character < ' ') {
            continue;
        }
        let expr = expr
            .replace('&', "&amp;")
            .replace('<', "&lt;")
            .replace('>', "&gt;");
        // Neighbouring rows, so that ranges can overlap.
        let row = 2 + 2 * index;
        let attributes = match random.below(3) {
            0 => String::new(),
            _ => format!(" t=\"array\" ref=\"{}\"", array_range(random, "C", row)),
        };
        let metadata = ["", "", "", " cm=\"1\"", " cm=\"77\" vm=\"9\""][random.below(5)];
        let value = ["", "", STORED_VALUE][random.below(3)];
        write!(
            rows,
            "<row r=\"{row}\"><c r=\"C{row}\"{metadata}><f{attributes}>{expr}</f>{value}</c></row>"
        )
        .unwrap();
    }
    let part = "xl/worksheets/sheet4.xml";
    let bytes = book.save_to_buffer().unwrap();
    let xml = part_text(&bytes, part);
    let (Some(start), Some(end)) = (xml.find("<sheetData"), xml.find("</sheetData>")) else {
        // The sheet C has no cells, not even an empty row.
        let filled = xml.replace("<sheetData/>", &format!("<sheetData>{rows}</sheetData>"));
        assert_ne!(filled, xml, "the sheet C has no sheetData");
        return check_file(&with_part(&bytes, part, filled), batch, findings);
    };
    let filled = format!("{}<sheetData>{rows}{}", &xml[..start], &xml[end..]);
    check_file(&with_part(&bytes, part, filled), batch, findings);
}

/// A cell of a saved sheet.
struct StoredCell {
    place: String,
    /// Whether the cell has metadata, as that of a dynamic array has.
    is_dynamic: bool,
    /// The attributes of the formula, and its text without escapes.
    formula: Option<(String, String)>,
    /// The type, which is empty for a number.
    kind: String,
    value: Option<String>,
}

impl StoredCell {
    /// Whether the cell has an array formula that fills only this cell.
    fn is_single_array(&self) -> bool {
        let range = format!("ref=\"{}\"", self.place);
        let formula = self.formula.as_ref();
        !self.is_dynamic && formula.is_some_and(|(attributes, _)| attributes.contains(&range))
    }
}

fn stored_cells(xml: &str) -> Vec<StoredCell> {
    /// The text between `start` and `end`.
    fn between<'t>(text: &'t str, start: &str, end: &str) -> Option<&'t str> {
        text.split_once(start)?
            .1
            .split_once(end)
            .map(|(text, _)| text)
    }
    let unescaped = |text: &str| {
        text.replace("&lt;", "<")
            .replace("&gt;", ">")
            .replace("&quot;", "\"")
            .replace("&apos;", "'")
            .replace("&amp;", "&")
    };
    let cells = xml.split("<c ").skip(1);
    cells
        .map(|cell| {
            let cell = cell.split("</c>").next().unwrap_or_default();
            let head = cell.split('>').next().unwrap_or_default();
            let formula = between(cell, "<f", "</f>").and_then(|formula| formula.split_once('>'));
            StoredCell {
                place: between(head, "r=\"", "\"").unwrap_or_default().to_string(),
                is_dynamic: head.contains("cm=\""),
                formula: formula.map(|(head, text)| (head.to_string(), unescaped(text))),
                kind: between(head, "t=\"", "\"").unwrap_or_default().to_string(),
                value: between(cell, "<v>", "</v>").map(unescaped),
            }
        })
        .collect()
}

/// The first cell whose value differs after `change`, with its formula.
fn difference(
    change: &str,
    before: &[StoredCell],
    after: &[StoredCell],
) -> Option<(String, String)> {
    let kind = format!("another result after {change}");
    if before.len() != after.len() {
        return Some((kind, format!("{} and {} cells", before.len(), after.len())));
    }
    let mut pairs = before.iter().zip(after);
    let shown = |cell: &StoredCell| {
        let attributes = cell.formula.as_ref().map(|(attributes, _)| attributes);
        format!("{:?} {:?} {attributes:?}", cell.kind, cell.value)
    };
    let (before, after) = pairs.find(|(before, after)| shown(before) != shown(after))?;
    let detail = format!(
        "{} {:?}: {} and then {}",
        before.place,
        before.formula,
        shown(before),
        shown(after)
    );
    Some((kind, detail))
}

/// The difference between `cell`, an array formula in one cell, and
/// evaluate_formula_array when that gives one element.
fn array_difference(book: &Workbook, cell: &StoredCell) -> Option<(String, String)> {
    let (_, formula) = cell.formula.as_ref()?;
    // These depend on the cell of the formula.
    if [
        "ROW()",
        "COLUMN()",
        "SHEET()",
        "CELL(",
        "[@",
        "#This Row",
        "SINGLE(",
    ]
    .iter()
    .any(|part| formula.contains(part))
    {
        return None;
    }
    let rows = book
        .evaluate_formula_array_with_limits("C", formula, limits())
        .ok()?;
    let [row] = &rows[..] else { return None };
    let [value] = &row[..] else { return None };
    let (kind, value) = match stored(value.clone()) {
        CellValue::Number(number) => ("", number.to_string()),
        CellValue::Bool(value) => ("b", u8::from(value).to_string()),
        CellValue::Error(code) => ("e", code),
        CellValue::String(text) => ("str", text),
        other => ("?", format!("{other:?}")),
    };
    let shown = cell.value.as_deref().unwrap_or_default();
    // An unknown name is an error for evaluate_formula_array and keeps a stored value.
    if kind == "e" && STORED_VALUE == format!("<v>{shown}</v>") {
        return None;
    }
    // Control characters and carriage returns have a spelling of their own in a file.
    if (kind, value.as_str()) == (cell.kind.as_str(), shown)
        || kind == "str" && shown.contains("_x")
    {
        return None;
    }
    let detail = format!(
        "{formula} -> {value:?} but the cell {:?} {shown:?}",
        cell.kind
    );
    Some((
        "another result by evaluate_formula_array".to_string(),
        detail,
    ))
}

/// What is wrong with a calculated dynamic array over several cells: a reference to its
/// first cell gives another value, or `#` other cells than its stored range.
fn dynamic_difference(book: &Workbook, cell: &StoredCell) -> Option<(String, String)> {
    let (attributes, formula) = cell.formula.as_ref()?;
    let range = attributes.split("ref=\"").nth(1)?.split('"').next()?;
    let evaluate = |text: &str| book.evaluate_formula_with_limits("C", text, limits());
    let place = &cell.place;
    // A formula with another range keeps its value.
    if range != place && !range.starts_with(&format!("{place}:C")) {
        return None;
    }
    let sizes = [
        (format!("ROWS({place}#)"), format!("ROWS({range})")),
        (format!("COLUMNS({place}#)"), format!("COLUMNS({range})")),
    ];
    for (current, stored) in sizes {
        let (Ok(current), Ok(stored)) = (evaluate(&current), evaluate(&stored)) else {
            return None;
        };
        // A blocked array has no cells of its own.
        if matches!(current, CellValue::Number(_)) && current != stored {
            let detail = format!("{formula} in {range} -> {current:?} and {stored:?}");
            return Some(("another size of a dynamic array".to_string(), detail));
        }
    }
    let value = evaluate(place).ok()?;
    let CellValue::Number(number) = stored(value) else {
        return None;
    };
    (cell.value.as_deref() != Some(number.to_string().as_str())).then(|| {
        let detail = format!("{formula} -> {number} but the cell {:?}", cell.value);
        ("another value of a dynamic array".to_string(), detail)
    })
}

/// Opens, calculates, and saves the workbook `bytes` with the formulas `batch`.
fn check_file(bytes: &[u8], batch: &[String], findings: &mut Findings) {
    let part = "xl/worksheets/sheet4.xml";
    let detail = || batch.join("\n      ");
    let mut checked = (0, 0, 0);
    let has_metadata = String::from_utf8_lossy(bytes).contains("xl/metadata.xml");
    let mut differing = Vec::new();
    let outcome = guarded(|| {
        let Ok(mut book) = Workbook::open_from_buffer(bytes) else {
            return Err("a workbook that does not open".to_string());
        };
        let before = part_text(&book.save_to_buffer().unwrap(), part);
        let calculated = book.calculate_all_with_limits(limits());
        let saved = book
            .save_to_buffer()
            .map_err(|error| format!("no save: {error}"))?;
        let after = part_text(&saved, part);
        if calculated.is_err() {
            return if before == after {
                Ok(())
            } else {
                Err("a sheet changed after an error".to_string())
            };
        }
        let cells = stored_cells(&after);
        for cell in cells.iter().filter(|cell| cell.value.is_some()) {
            let value = cell.value.as_deref().unwrap_or_default();
            if cell.kind == "e" {
                checked.0 += 1;
                if !STORED_ERRORS.contains(&value) {
                    return Err(format!("a stored error {value}"));
                }
            } else if cell.kind.is_empty() {
                checked.1 += 1;
                if !value.parse::<f64>().is_ok_and(f64::is_finite) {
                    return Err(format!("a stored number {value}"));
                }
            }
        }
        let mut again = Workbook::open_from_buffer(&saved)
            .map_err(|error| format!("the saved file does not open: {error}"))?;
        // A formula that keeps its value has one now, so only the limits can stop this.
        match again.calculate_all_with_limits(limits()) {
            Ok(()) => {}
            Err(Error::ResourceLimitExceeded(_)) => return Ok(()),
            Err(error) => return Err(format!("the second calculation fails: {error}")),
        }
        if batch.iter().any(|formula| is_volatile(formula)) {
            return Ok(());
        }
        let repeated = again.save_to_buffer().unwrap();
        let repeated = stored_cells(&part_text(&repeated, part));
        differing.extend(difference("a second calculation", &cells, &repeated));
        let arrays = "xl/worksheets/sheet5.xml";
        let arrays = [&saved, &again.save_to_buffer().unwrap()]
            .map(|bytes| stored_cells(&part_text(bytes, arrays)));
        differing.extend(difference(
            "a second calculation of Y",
            &arrays[0],
            &arrays[1],
        ));
        let dynamic = cells.iter().filter(|cell| cell.is_dynamic);
        for cell in dynamic.filter(|_| has_metadata) {
            checked.2 += usize::from(cell.formula.as_ref().is_some_and(|(attributes, _)| {
                let range = attributes.split("ref=\"").nth(1);
                range.is_some_and(|range| range.contains(':'))
            }));
            differing.extend(dynamic_difference(&again, cell));
        }
        for cell in cells.iter().filter(|cell| cell.is_single_array()) {
            differing.extend(array_difference(&again, cell));
        }
        // A new row under all data moves no cell that a formula reads.
        if batch.iter().any(|formula| formula.contains("1048")) {
            return Ok(());
        }
        again.insert_rows("D", 5_000, 1).unwrap();
        if again.calculate_all_with_limits(limits()).is_ok() {
            let moved = again.save_to_buffer().unwrap();
            let moved = stored_cells(&part_text(&moved, part));
            differing.extend(difference("a new row", &cells, &moved));
        }
        Ok(())
    });
    for (kind, detail) in differing {
        findings.add(kind, detail);
    }
    findings.cells.0 += checked.0;
    findings.cells.1 += checked.1;
    findings.arrays += checked.2;
    match outcome {
        Ok(Ok(())) => {}
        Ok(Err(problem)) | Err(problem) => findings.add(problem, detail()),
    }
}

/// Parts that open a level of a formula, or nearly do.
const OPENING: [&str; 30] = [
    "#REF!D!",
    "D!#REF!",
    "'S'!#REF!",
    "D!",
    "J:M!",
    "@",
    "-",
    "--",
    "-@",
    "@ -",
    "(",
    "((",
    "-(",
    "@(",
    "F(",
    "S!F(",
    "SUM (",
    "A1 (",
    "{",
    "[",
    "T[",
    "T[[",
    "['",
    "[1]",
    "'",
    "''",
    "\"",
    "LAMBDA(",
    "LAMBDA([",
    "LET(x,",
];

/// Parts that can follow a value again and again.
const CLOSING: [&str; 13] = [
    "%", "#", "()", "(1)", "(", ")", "[", "]", "]]", "!", "%#", "()#", "#%",
];

/// Parts between two values.
const SEPARATORS: [&str; 10] = [":", " ", ",", " : ", ";", "\n", "!", "+", "+-", "&\"\"&"];

/// Single values.
const OPERANDS: [&str; 9] = [
    "1", "A1", "F()", "#REF!", "(A1)", "T[a]", "x", "S!A1", "'S'!A1",
];

/// The ends of long formulas.
const TAILS: [&str; 7] = ["", "1", "A1", "#REF!A1", ")", "]", "'"];

/// A formula of about `length` bytes that repeats one or two short parts, which recursion
/// without a limit does not survive.
fn repeated_parts(below: &mut dyn FnMut(usize) -> usize, length: usize) -> String {
    let mut pick = |choices: &[&'static str]| choices[below(choices.len())];
    let (mut text, mut parts) = (String::new(), Vec::new());
    match pick(&["opening", "closing", "separated"]) {
        "opening" => parts.extend([pick(&OPENING), pick(&OPENING)]),
        "closing" => {
            text += pick(&OPERANDS);
            parts.extend([pick(&CLOSING), pick(&CLOSING)]);
        }
        _ => parts.extend([pick(&OPERANDS), pick(&SEPARATORS)]),
    }
    let is_pair = pick(&["one", "pair"]) == "pair";
    let is_split = pick(&["in turn", "in turn", "split"]) == "split";
    let is_separated = OPERANDS.contains(&parts[0]);
    let mut index = 0;
    loop {
        let part = match (is_separated || is_pair, is_split && !is_separated) {
            (false, _) => parts[0],
            (true, false) => parts[index % 2],
            (true, true) => parts[usize::from(text.len() * 2 > length)],
        };
        if text.len() + part.len() > length {
            break;
        }
        text += part;
        index += 1;
    }
    text + pick(&TAILS)
}

/// Long formulas that repeat short parts must end with a value or an error. A stack that
/// overflows ends the process; the file that SHEETKIT_FUZZ_LOG names with ".parts" has the
/// formula then.
#[test]
fn repeated_parts_do_not_exhaust_the_stack() {
    let cases = environment_number("SHEETKIT_DIFF_CASES", 1_000).div_ceil(10);
    let mut random = Random(environment_number("SHEETKIT_FUZZ_SEED", 0x5EED));
    let log = std::env::var("SHEETKIT_FUZZ_LOG").ok();
    let mut accepted = 0;
    for _ in 0..cases {
        let length = [300, 8_190, 32_767, 32_768][random.below(4)];
        let text = repeated_parts(&mut |bound| random.below(bound), length);
        if let Some(path) = &log {
            std::fs::write(format!("{path}.parts"), &text).unwrap();
        }
        accepted += usize::from(parse_formula(&text).is_ok());
        let mut book = Workbook::new();
        book.set_sheet_name("Sheet1", "D").unwrap();
        book.new_sheet("S").unwrap();
        book.set_cell_value("D", "A1", 2.0).unwrap();
        let _ = book.evaluate_formula_with_limits("D", &text, limits());
        let _ = book.evaluate_formula_array_with_limits("D", &text, limits());
        let _ = book.set_cell_formula("D", "B2", &text);
        let _ = book.set_defined_name("Long", &text, None, None);
        for reader in ["FORMULATEXT(B2)", "Long", "SUM(Long,1)"] {
            let _ = book.evaluate_formula_with_limits("D", reader, limits());
        }
        let _ = book.insert_rows("D", 1, 1);
        let _ = book.set_sheet_name("D", "Other");
        let _ = book.calculate_all_with_limits(limits());
        let bytes = book.save_to_buffer().unwrap();
        Workbook::open_from_buffer(&bytes).unwrap();
    }
    // A few random texts can all be wrong.
    assert!(accepted > 0 || cases < 100);
}

/// AGGREGATE and other functions calculate an argument again that is an array already.
/// Such an array holds its last rows once when they are the same.
#[test]
fn an_array_with_repeated_rows_can_be_calculated_again() {
    let mut book = Workbook::new();
    for (cell, value) in [("A1", 2.0), ("A2", 3.0)] {
        book.set_cell_value("Sheet1", cell, value).unwrap();
    }
    for (formula, expected) in [
        (
            "SUM(AGGREGATE(EXPAND(\"a\",900,{1,2;3,4},0),6,A1:A2,A1:A2))",
            CellValue::Error("#VALUE!".to_string()),
        ),
        (
            "SUM(AGGREGATE(9+EXPAND(0,9,2,0),6,A1:A2))",
            CellValue::Number(90.0),
        ),
        (
            "SUM(AGGREGATE(EXPAND(9,9,2,9),6,A1:A2))",
            CellValue::Number(90.0),
        ),
        (
            "SUM(SUBTOTAL(EXPAND(9,9,2,9),A1:A2))",
            CellValue::Number(90.0),
        ),
        (
            "SUM(MAP(EXPAND(1,9,2,1),LAMBDA(x,x+1)))",
            CellValue::Number(36.0),
        ),
        (
            "SUM(BYROW(EXPAND(1,9,2,1),LAMBDA(r,SUM(r))))",
            CellValue::Number(18.0),
        ),
        ("INDEX(EXPAND({1,2},900,2,7),900,2)", CellValue::Number(7.0)),
    ] {
        let value = book.evaluate_formula("Sheet1", formula).unwrap();
        assert_eq!(value, expected, "{formula}");
        let rows = book.evaluate_formula_array("Sheet1", formula).unwrap();
        assert_eq!(rows, [[expected]], "{formula}");
    }
}

/// PRODUCT, which AGGREGATE calls here for two elements, goes beyond the largest number.
#[test]
fn an_overflow_in_an_element_is_an_error() {
    let mut book = Workbook::new();
    for cell in ["A1", "A2"] {
        book.set_cell_value("Sheet1", cell, 1e200).unwrap();
    }
    let overflow = CellValue::Error("#NUM!".to_string());
    for (formula, count) in [("AGGREGATE(6,{4,6},A1:A2)", 2), ("AGGREGATE(6,4,A1:A2)", 1)] {
        let rows = book.evaluate_formula_array("Sheet1", formula).unwrap();
        assert_eq!(rows, [vec![overflow.clone(); count]], "{formula}");
    }
}

/// Every cell of row 1 against every cell of column A: smaller, equal, or larger.
#[test]
fn text_and_values_have_a_total_order() {
    const COUNT: usize = 48;
    let rounds = environment_number("SHEETKIT_DIFF_CASES", 1_000).div_ceil(100);
    let mut random = Random(environment_number("SHEETKIT_FUZZ_SEED", 0x07D3));
    for round in 0..rounds {
        let mut book = Workbook::new();
        let mut values = Vec::new();
        for index in 1..=COUNT {
            let value = match (round % 2, random_value(&mut random)) {
                // A blank equals 0 and "", and an error has no order.
                (1, value @ (CellValue::Number(_) | CellValue::Bool(_))) => value,
                _ => CellValue::String(random_text(&mut random)),
            };
            let column = sheetkit_core::utils::cell_ref::column_number_to_name(index as u32 + 1);
            for cell in [format!("A{}", index + 1), format!("{}1", column.unwrap())] {
                book.set_cell_value("Sheet1", &cell, value.clone()).unwrap();
            }
            values.push(value);
        }
        let relation = |operator: &str| {
            let text = format!("A2:A{0}{operator}B1:AW1", COUNT + 1);
            book.evaluate_formula_array("Sheet1", &text).unwrap()
        };
        let [less, equal, greater] = ["<", "=", ">"].map(relation);
        let is = |rows: &[Vec<CellValue>], a: usize, b: usize| rows[a][b] == CellValue::Bool(true);
        // In a total order the number of smaller values says which of two is smaller.
        let rank = |a: usize| (0..COUNT).filter(|&b| is(&greater, a, b)).count();
        let ranks: Vec<usize> = (0..COUNT).map(rank).collect();
        for a in 0..COUNT {
            for b in 0..COUNT {
                let expected = ranks[a].cmp(&ranks[b]);
                let found = [&less, &equal, &greater].map(|rows| is(rows, a, b));
                let wanted = [expected.is_lt(), expected.is_eq(), expected.is_gt()];
                assert_eq!(found, wanted, "{:?} and {:?}", values[a], values[b]);
            }
        }
    }
}

/// Sorting takes blanks, errors, and every other value, and a sort that has no total
/// order can panic.
#[test]
fn every_mixture_of_values_can_be_sorted() {
    let rounds = environment_number("SHEETKIT_DIFF_CASES", 1_000).div_ceil(20);
    let mut random = Random(environment_number("SHEETKIT_FUZZ_SEED", 0x50F7));
    for _ in 0..rounds {
        let mut book = Workbook::new();
        for row in 1..=80 {
            for column in ["A", "B"] {
                let value = random_value(&mut random);
                book.set_cell_value("Sheet1", &format!("{column}{row}"), value)
                    .unwrap();
            }
        }
        for text in [
            "SORT(A1:B80)",
            "SORT(A1:B80,{1,2},{-1,1})",
            "SORTBY(A1:A80,B1:B80,-1,A1:A80,1)",
            "UNIQUE(A1:B80)",
            "XMATCH(A1:A80,B1:B80,-1,2)",
            "XLOOKUP(A1:A80,B1:B80,B1:B80,0,1,-2)",
            "MATCH(A1:A80,B1:B80,1)",
        ] {
            let result = book.evaluate_formula_array("Sheet1", text);
            assert!(result.is_ok(), "{text}: {result:?}");
        }
    }
}

/// The generator reads the function tables, so that it knows new functions too.
#[test]
fn the_generator_knows_every_function() {
    let directory = concat!(env!("CARGO_MANIFEST_DIR"), "/src/formula/functions");
    let sources = std::fs::read_dir(directory)
        .unwrap()
        .map(|entry| std::fs::read_to_string(entry.unwrap().path()).unwrap());
    let tables = sources.filter(|text| {
        text.contains("fn lookup(name: &str) -> Option<Builtin>")
            || text.contains("fn builtin(name: &str) -> Option<Builtin>")
    });
    assert_eq!(tables.count(), TABLE_COUNT);
    assert!(functions().len() > 400, "{} functions", functions().len());
    let book = Workbook::new();
    for function in functions() {
        let result = book.evaluate_formula("Sheet1", &format!("{}()", function.name));
        let is_unknown = matches!(result, Err(Error::UnknownFunction { .. }))
            || matches!(&result, Ok(CellValue::Error(code)) if code == "#NAME?");
        assert!(!is_unknown, "{}: {result:?}", function.name);
    }
}
