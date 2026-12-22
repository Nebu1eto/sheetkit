//! Formulas that move with their cell: followers of a shared formula,
//! `fill_formula` and `duplicate_row`.
//!
//! A relative reference moves by the distance between the two cells whatever it
//! names: a cell, a range, whole rows, or whole columns, on any sheet. A shared
//! reference that would leave the grid stops at its edge, and a filled one is an
//! error. Excel was not run.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::conditional::{ConditionalFormatRule, ConditionalFormatType};
use sheetkit_core::error::Error;
use sheetkit_core::hyperlink::HyperlinkType;
use sheetkit_core::raw_transfer::{sheet_formula_cells, sheet_to_raw_buffer};
use sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2;
use sheetkit_core::traversal::TraversalOptions;
use sheetkit_core::validation::DataValidationConfig;
use sheetkit_core::workbook::Workbook;

use support::package::edit_part;

const SHEET: &str = "Sheet1";
const MAX_COL: u32 = 16_384;
const MAX_ROW: u32 = 1_048_576;

/// A coordinate and whether it is absolute.
type Coordinate = (u32, bool);

/// One end of a reference; whole rows have no column, whole columns no row.
#[derive(Clone, Copy)]
struct Point {
    col: Option<Coordinate>,
    row: Option<Coordinate>,
}

/// A part of a formula.
enum Piece {
    Text(String),
    Reference {
        prefix: &'static str,
        ends: Vec<Point>,
        lowercase: bool,
    },
}

/// What happens to a coordinate that leaves the grid.
#[derive(Clone, Copy, PartialEq)]
enum Edge {
    Stop,
    Fail,
}

fn column_name(mut col: u32) -> String {
    let mut name = String::new();
    while col > 0 {
        let letter = (col - 1) % 26;
        name.insert(0, char::from(b'A' + letter as u8));
        col = (col - 1) / 26;
    }
    name
}

/// `coordinate` after a move by `distance`, `None` when it fails at the edge.
fn moved((value, absolute): Coordinate, distance: i64, max: u32, edge: Edge) -> Option<u32> {
    if absolute {
        return Some(value);
    }
    let target = i64::from(value) + distance;
    let inside = target.clamp(1, i64::from(max));
    (inside == target || edge == Edge::Stop).then_some(inside as u32)
}

/// The text of the formula in a cell `(cols, rows)` away from where it was
/// written, spelled out from its parts. `None` when a reference fails at the edge.
fn text_at(formula: &[Piece], (cols, rows): (i64, i64), edge: Edge) -> Option<String> {
    let mut text = String::new();
    for piece in formula {
        let (prefix, ends, lowercase) = match piece {
            Piece::Text(part) => {
                text.push_str(part);
                continue;
            }
            Piece::Reference {
                prefix,
                ends,
                lowercase,
            } => (prefix, ends, *lowercase),
        };
        text.push_str(prefix);
        for (index, end) in ends.iter().enumerate() {
            if index > 0 {
                text.push(':');
            }
            let dollar = |(_, absolute): Coordinate| if absolute { "$" } else { "" };
            if let Some(col) = end.col {
                let name = column_name(moved(col, cols, MAX_COL, edge)?);
                text.push_str(dollar(col));
                // Only the cell that stores the text keeps its spelling.
                text.push_str(&match lowercase && (cols, rows) == (0, 0) {
                    true => name.to_ascii_lowercase(),
                    false => name,
                });
            }
            if let Some(row) = end.row {
                text.push_str(dollar(row));
                text.push_str(&moved(row, rows, MAX_ROW, edge)?.to_string());
            }
        }
    }
    Some(text)
}

/// Random numbers with a fixed seed (SplitMix64).
struct Rng(u64);

impl Rng {
    fn below(&mut self, bound: u32) -> u32 {
        self.0 = self.0.wrapping_add(0x9E37_79B9_7F4A_7C15);
        let mut z = self.0;
        z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
        z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
        ((z ^ (z >> 31)) % u64::from(bound)) as u32
    }

    fn pick<T: Copy>(&mut self, items: &[T]) -> T {
        items[self.below(items.len() as u32) as usize]
    }

    /// A coordinate near the start of the grid, or near its end.
    fn coordinate(&mut self, max: u32, at_end: bool) -> Coordinate {
        let value = match at_end {
            true => max - self.below(5),
            false => 1 + self.below(7),
        };
        (value, self.below(3) == 0)
    }

    /// A reference; with `calculates`, one that SheetKit can evaluate.
    fn reference(&mut self, single_cell: bool, calculates: bool) -> Piece {
        const SHEETS: [&str; 5] = ["", "Oth!", "oth!", "'My Sheet'!", "'my sheet'!"];
        const OTHERS: [&str; 8] = [
            "'Sales Q1'!",
            "'it''s A5'!",
            "'[Book A1.xlsx]My Sheet'!",
            "[1]Oth!",
            "'[1]My Sheet'!",
            "Oth:'My Sheet'!",
            "'Oth:My Sheet'!",
            "'C:\\[Book 1.xlsx]Oth'!",
        ];
        let prefix = match calculates || self.below(3) == 0 {
            true => self.pick(&SHEETS),
            false => self.pick(&OTHERS),
        };
        // Whole rows and columns of the own sheet mostly are circular.
        let kinds = match (single_cell, prefix) {
            (true, _) => 1,
            (false, "") if self.below(4) > 0 => 2,
            _ => 4,
        };
        let kind = self.below(kinds);
        let count = if kind == 0 { 1 } else { 2 };
        // Both ends, because a range over most of the grid exceeds a limit.
        let at_end = self.below(10) == 0;
        let ends = (0..count)
            .map(|_| Point {
                col: (kind != 2).then(|| self.coordinate(MAX_COL, at_end)),
                row: (kind != 3).then(|| self.coordinate(MAX_ROW, at_end)),
            })
            .collect();
        Piece::Reference {
            prefix,
            ends,
            lowercase: self.below(4) == 0,
        }
    }

    fn formula(&mut self) -> Vec<Piece> {
        let text = |text: &str| Piece::Text(text.to_string());
        let mut formula = Vec::new();
        // The others keep their cached value.
        let calculates = self.below(4) > 0;
        for index in 0..=self.below(3) {
            if index > 0 {
                formula.push(text(self.pick(&["+", "-", "&"])));
            }
            match self.below(8) {
                0 => {
                    formula.push(text("IF("));
                    formula.push(self.reference(true, calculates));
                    formula.push(text(">3,\"A1:B2 3:3 \"\"C:C\"\"\",1)"));
                }
                1 => formula.push(self.reference(true, calculates)),
                2 => formula.push(text("LOG10(100)")),
                3 if !calculates => formula.push(text(self.pick(&[
                    "Rate1",
                    "Tax_Rate",
                    "Tab[[#This Row],[C:C]]",
                    "Tab['[3:3']]",
                    "'Sales Q1'!Rate",
                    "'My Sheet'!Q1_total",
                    "'it''s A5'!#REF!",
                    "'[Book A1.xlsx]My Sheet'!Rate.A1",
                ]))),
                _ => {
                    formula.push(text(self.pick(&["SUM(", "COUNT(", "sum(", "MAX("])));
                    formula.push(self.reference(false, calculates));
                    formula.push(text(","));
                    formula.push(self.reference(false, calculates));
                    formula.push(text(")"));
                }
            }
        }
        formula
    }
}

/// Cells that share one formula, all at `cols` by `rows` from `(col, row)`.
struct Group {
    formula: Vec<Piece>,
    col: u32,
    row: u32,
    cols: u32,
    rows: u32,
    /// The cell that stores the text.
    master: (u32, u32),
}

impl Group {
    fn random(rng: &mut Rng, index: u32) -> Self {
        let (col, row) = (8 + 4 * index, 1 + rng.below(4));
        let (cols, rows) = (1 + rng.below(4), 1 + rng.below(4));
        // Excel stores the text in the first cell; other writers need not.
        let master = match rng.below(3) {
            0 => (col + rng.below(cols), row + rng.below(rows)),
            _ => (col, row),
        };
        Group {
            formula: rng.formula(),
            col,
            row,
            cols,
            rows,
            master,
        }
    }

    fn master_name(&self) -> String {
        format!("{}{}", column_name(self.master.0), self.master.1)
    }

    /// The `f` element of the cell, `None` outside the group.
    fn element(&self, si: usize, (col, row): (u32, u32), shared: bool) -> Option<String> {
        let is_member = (self.col..self.col + self.cols).contains(&col)
            && (self.row..self.row + self.rows).contains(&row);
        if !is_member {
            return None;
        }
        let distance = (
            i64::from(col) - i64::from(self.master.0),
            i64::from(row) - i64::from(self.master.1),
        );
        let text = text_at(&self.formula, distance, Edge::Stop)?;
        let text = text.replace('&', "&amp;").replace('>', "&gt;");
        Some(if !shared {
            format!("<f>{text}</f>")
        } else if (col, row) == self.master {
            let last = column_name(self.col + self.cols - 1);
            let range = format!(
                "{}{}:{last}{}",
                column_name(self.col),
                self.row,
                self.row + self.rows - 1
            );
            format!("<f t=\"shared\" ref=\"{range}\" si=\"{si}\">{text}</f>")
        } else {
            format!("<f t=\"shared\" si=\"{si}\"/>")
        })
    }
}

/// Three sheets with numbers in A1:F8. `SHEET` also holds the formulas that
/// `formula` returns for a cell, each with a cached value that no formula gives.
fn workbook(formula: impl Fn((u32, u32)) -> Option<String>) -> Workbook {
    let mut base = Workbook::new();
    for sheet in ["Oth", "My Sheet"] {
        base.new_sheet(sheet).unwrap();
        for row in 1..=8 {
            for col in 1..=6 {
                let value = f64::from(row * 10 + col);
                let cell = format!("{}{row}", column_name(col));
                base.set_cell_value(sheet, &cell, value).unwrap();
            }
        }
    }
    let mut rows = String::new();
    for row in 1..=8 {
        rows.push_str(&format!("<row r=\"{row}\">"));
        for col in 1..=24 {
            let name = column_name(col);
            if col <= 6 {
                rows.push_str(&format!("<c r=\"{name}{row}\"><v>{}</v></c>", row + col));
            } else if let Some(formula) = formula((col, row)) {
                let cached = 9000 + row * 100 + col;
                rows.push_str(&format!(
                    "<c r=\"{name}{row}\">{formula}<v>{cached}</v></c>"
                ));
            }
        }
        rows.push_str("</row>");
    }
    let package = edit_part(
        &base.save_to_buffer().unwrap(),
        "xl/worksheets/sheet1.xml",
        |xml| {
            let edited = xml.replace("<sheetData/>", &format!("<sheetData>{rows}</sheetData>"));
            assert_ne!(edited, xml);
            edited
        },
    );
    Workbook::open_from_buffer(&package).unwrap()
}

/// What every way to read `SHEET` gives, besides the streaming reader.
fn reads(workbook: &Workbook) -> [String; 6] {
    let ws = workbook.worksheet_xml_ref(SHEET).unwrap();
    let sst = workbook.sst_ref();
    let mut cells = String::new();
    for row in 1..=12 {
        for col in 1..=26 {
            let cell = format!("{}{row}", column_name(col));
            let value = workbook.get_cell_value(SHEET, &cell).unwrap();
            cells.push_str(&format!("{cell}: {value:?}\n"));
        }
    }
    let formulas = sheet_formula_cells(ws, sst, &[], TraversalOptions::default(), 0);
    [
        cells,
        format!("{:?}", workbook.get_rows(SHEET).unwrap()),
        format!("{:?}", workbook.get_cols(SHEET).unwrap()),
        format!("{:?}", sheet_to_raw_buffer(ws, sst).unwrap()),
        format!("{:?}", sheet_to_raw_buffer_v2(ws, sst).unwrap()),
        format!("{:?}", formulas.unwrap()),
    ]
}

fn cached_value(value: CellValue) -> CellValue {
    match value {
        CellValue::Formula { result, .. } => result.map_or(CellValue::Empty, |value| *value),
        value => value,
    }
}

/// The streaming reader gives followers as their cached value (a documented
/// limitation), so only results are compared.
fn streamed_results(workbook: &Workbook) -> Vec<(u32, u32, CellValue)> {
    let mut reader = workbook.open_sheet_reader(SHEET).unwrap();
    let rows = reader.next_batch(100).unwrap();
    rows.into_iter()
        .flat_map(|row| {
            let number = row.row_number;
            let cells = row.cells.into_iter();
            cells.map(move |(col, value)| (number, col, cached_value(value)))
        })
        .collect()
}

type EditStep = (
    &'static str,
    Box<dyn Fn(&mut Workbook) -> Result<(), Error>>,
);

/// The edits that both forms of the same sheet go through.
fn edits(masters: Vec<String>) -> Vec<EditStep> {
    fn step(
        name: &'static str,
        edit: impl Fn(&mut Workbook) -> Result<(), Error> + 'static,
    ) -> EditStep {
        (name, Box::new(edit))
    }
    vec![
        step("calculate", |wb| wb.calculate_all()),
        step("replace masters", move |wb| {
            let mut cells = masters.iter();
            cells.try_for_each(|cell| wb.set_cell_value(SHEET, cell, 1.0))
        }),
        step("insert rows", |wb| wb.insert_rows(SHEET, 3, 2)),
        step("remove rows", |wb| wb.remove_rows(SHEET, 2, 2)),
        step("insert columns", |wb| wb.insert_cols(SHEET, "B", 1)),
        step("remove columns", |wb| wb.remove_cols(SHEET, "C", 1)),
        step("insert rows elsewhere", |wb| wb.insert_rows("Oth", 3, 1)),
        step("remove a row elsewhere", |wb| wb.remove_row("Oth", 3)),
        step("insert a column elsewhere", |wb| {
            wb.insert_cols("My Sheet", "C", 1)
        }),
        step("duplicate a row", |wb| wb.duplicate_row(SHEET, 3)),
        step("rename a sheet", |wb| wb.set_sheet_name("Oth", "New Name")),
        step("delete a sheet", |wb| wb.delete_sheet("Oth")),
    ]
}

/// Number of generated sheets: `SHEETKIT_DIFF_CASES`, else 25. Each holds one to
/// four groups.
fn case_count() -> u64 {
    std::env::var("SHEETKIT_DIFF_CASES")
        .ok()
        .and_then(|value| value.parse().ok())
        .unwrap_or(25)
}

/// A shared formula reads, calculates and edits like the same formulas written
/// out in every cell, for random formulas of all reference forms.
#[test]
fn shared_formulas_equal_the_same_formulas_written_out() {
    let mut calculated = 0;
    for seed in 0..case_count() {
        let mut rng = Rng(0x5EED_F111 ^ (seed << 32));
        let groups: Vec<Group> = (0..=rng.below(4))
            .map(|index| Group::random(&mut rng, index))
            .collect();
        let build = |shared: bool| {
            workbook(|cell| {
                let mut elements = groups.iter().enumerate();
                elements.find_map(|(si, group)| group.element(si, cell, shared))
            })
        };
        let (shared, written) = (build(true), build(false));
        assert_eq!(reads(&shared), reads(&written), "seed {seed}: reads");
        assert_eq!(
            streamed_results(&shared),
            streamed_results(&written),
            "seed {seed}: stream"
        );
        let masters = groups.iter().map(Group::master_name).collect();
        for (name, edit) in edits(masters) {
            let (mut shared, mut written) = (build(true), build(false));
            let outcomes = (edit(&mut shared), edit(&mut written));
            calculated += u64::from(name == "calculate" && outcomes.1.is_ok());
            assert_eq!(
                format!("{:?}", outcomes.0),
                format!("{:?}", outcomes.1),
                "seed {seed}: {name}"
            );
            assert_eq!(reads(&shared), reads(&written), "seed {seed}: {name}");
            let shared = Workbook::open_from_buffer(&shared.save_to_buffer().unwrap()).unwrap();
            assert_eq!(
                reads(&shared),
                reads(&written),
                "seed {seed}: {name}, saved"
            );
        }
    }
    assert!(
        calculated > case_count() / 2,
        "only {calculated} calculated"
    );
}

/// `fill_formula` writes the text that the parts of the formula spell out for
/// each row, and changes nothing when a reference leaves the grid.
#[test]
fn filled_formulas_equal_their_parts_moved_by_hand() {
    let mut failed = 0;
    for seed in 0..case_count() * 5 {
        let mut rng = Rng(0x5EED_F112 ^ (seed << 32));
        let formula = rng.formula();
        let mut workbook = Workbook::new();
        let text = |row| text_at(&formula, (0, row), Edge::Fail);
        let filled = workbook.fill_formula(SHEET, "J3:J7", &text(0).unwrap());
        let expected: Option<Vec<String>> = (0..5).map(text).collect();
        failed += u32::from(expected.is_none());
        assert_eq!(
            filled.is_ok(),
            expected.is_some(),
            "seed {seed}: {filled:?}"
        );
        for index in 0..5 {
            let cell = format!("J{}", 3 + index);
            let actual = match workbook.get_cell_value(SHEET, &cell).unwrap() {
                CellValue::Formula { expr, .. } => Some(expr),
                _ => None,
            };
            let expected = expected.as_ref().map(|texts| texts[index].clone());
            assert_eq!(actual, expected, "seed {seed}: {cell}");
        }
    }
    assert!(failed > 0, "no reference left the grid");
}

fn formula_text(workbook: &Workbook, sheet: &str, cell: &str) -> String {
    match workbook.get_cell_value(sheet, cell).unwrap() {
        CellValue::Formula { expr, .. } => expr,
        value => panic!("{cell} should hold a formula, got {value:?}"),
    }
}

fn result(workbook: &Workbook, cell: &str) -> CellValue {
    cached_value(workbook.get_cell_value(SHEET, cell).unwrap())
}

/// H2:H4 share `SUM(Oth!3:3)`, and I6:K6 share `SUM(Oth!C:C)`.
fn whole_line_workbook() -> Workbook {
    workbook(|cell| {
        let element = match cell {
            (8, 2) => "<f t=\"shared\" ref=\"H2:H4\" si=\"0\">SUM(Oth!3:3)</f>",
            (8, 3 | 4) => "<f t=\"shared\" si=\"0\"/>",
            (9, 6) => "<f t=\"shared\" ref=\"I6:K6\" si=\"1\">SUM(Oth!C:C)</f>",
            (10 | 11, 6) => "<f t=\"shared\" si=\"1\"/>",
            _ => return None,
        };
        Some(element.to_string())
    })
}

#[test]
fn followers_sum_their_own_whole_row_or_column() {
    // Row r of Oth holds 10r+1 to 10r+6; column c holds 10+c to 80+c.
    let row_sum = |row: u32| CellValue::Number(f64::from(row * 60 + 21));
    let col_sum = |col: u32| CellValue::Number(f64::from(360 + 8 * col));
    let mut wb = whole_line_workbook();
    wb.calculate_all().unwrap();
    for (cell, value) in [
        ("H2", row_sum(3)),
        ("H3", row_sum(4)),
        ("H4", row_sum(5)),
        ("I6", col_sum(3)),
        ("J6", col_sum(4)),
        ("K6", col_sum(5)),
    ] {
        assert_eq!(result(&wb, cell), value, "{cell}");
    }

    let texts = |wb: &Workbook, cells: [&str; 4]| cells.map(|cell| formula_text(wb, SHEET, cell));
    let moved = [
        "SUM(Oth!4:4)",
        "SUM(Oth!5:5)",
        "SUM(Oth!D:D)",
        "SUM(Oth!E:E)",
    ];
    let mut wb = whole_line_workbook();
    for master in ["H2", "I6"] {
        wb.set_cell_value(SHEET, master, 1.0).unwrap();
    }
    assert_eq!(texts(&wb, ["H3", "H4", "J6", "K6"]), moved);
    let mut wb = whole_line_workbook();
    wb.insert_rows(SHEET, 1, 1).unwrap();
    assert_eq!(texts(&wb, ["H4", "H5", "J7", "K7"]), moved);
}

#[test]
fn filled_and_duplicated_formulas_move_whole_rows_and_sheet_ranges() {
    let mut wb = workbook(|_| None);
    let formula = "SUM(3:$5)+SUM(C:$D)+SUM(Oth:'My Sheet'!A1:B$2)";
    let next = "SUM(4:$5)+SUM(C:$D)+SUM(Oth:'My Sheet'!A2:B$2)";
    wb.fill_formula(SHEET, "J10:J11", formula).unwrap();
    assert_eq!(formula_text(&wb, SHEET, "J11"), next);

    let mut wb = workbook(|_| None);
    wb.set_cell_formula(SHEET, "J10", formula).unwrap();
    wb.duplicate_row(SHEET, 10).unwrap();
    assert_eq!(formula_text(&wb, SHEET, "J10"), formula);
    assert_eq!(formula_text(&wb, SHEET, "J11"), next);
}

/// Whole rows and columns of `Oth` in the places besides cells that hold
/// references: a defined name, the print area and titles, a validation, a
/// conditional format and the target of a link.
#[test]
fn whole_rows_and_columns_follow_edits_outside_cells() {
    const HOLDER: &str = "My Sheet";
    const PRINT_NAMES: [&str; 2] = ["_xlnm.Print_Area", "_xlnm.Print_Titles"];
    let build = || {
        let mut wb = workbook(|_| None);
        let lines = "Oth!$3:$5,Oth!$C:$D";
        wb.set_defined_name("Lines", lines, None, None).unwrap();
        for name in PRINT_NAMES {
            wb.set_defined_name(name, lines, Some(HOLDER), None)
                .unwrap();
        }
        let formula = format!("COUNTA({lines})>1");
        let mut rule = DataValidationConfig::whole_number("A1", 1, 2);
        rule.formula1 = Some(formula.clone());
        wb.add_data_validation(HOLDER, &rule).unwrap();
        let rule = ConditionalFormatRule {
            rule_type: ConditionalFormatType::Expression { formula },
            format: None,
            priority: None,
            stop_if_true: false,
        };
        wb.set_conditional_format(HOLDER, "A1", &[rule]).unwrap();
        for (cell, target) in [("A1", "Oth!3:5"), ("A2", "Oth!C:D")] {
            let link = HyperlinkType::Internal(target.to_string());
            wb.set_cell_hyperlink(HOLDER, cell, link, None, None)
                .unwrap();
        }
        wb
    };
    let cases: [(EditStep, &str, &str); 6] = [
        (("no edit", Box::new(|_| Ok(()))), "Oth!$3:$5", "Oth!$C:$D"),
        (
            ("insert a row", Box::new(|wb| wb.insert_rows("Oth", 1, 1))),
            "Oth!$4:$6",
            "Oth!$C:$D",
        ),
        (
            ("remove a row", Box::new(|wb| wb.remove_row("Oth", 4))),
            "Oth!$3:$4",
            "Oth!$C:$D",
        ),
        (
            (
                "insert columns",
                Box::new(|wb| wb.insert_cols("Oth", "D", 2)),
            ),
            "Oth!$3:$5",
            "Oth!$C:$F",
        ),
        (
            ("remove a column", Box::new(|wb| wb.remove_col("Oth", "A"))),
            "Oth!$3:$5",
            "Oth!$B:$C",
        ),
        (
            (
                "rename",
                Box::new(|wb| wb.set_sheet_name("Oth", "New Name")),
            ),
            "'New Name'!$3:$5",
            "'New Name'!$C:$D",
        ),
    ];
    for ((name, edit), rows, cols) in cases {
        let mut wb = build();
        edit(&mut wb).unwrap();
        let wb = Workbook::open_from_buffer(&wb.save_to_buffer().unwrap()).unwrap();
        let defined = |name, scope| wb.get_defined_name(name, scope).unwrap().unwrap().value;
        let lines = format!("{rows},{cols}");
        assert_eq!(defined("Lines", None), lines, "{name}");
        for print_name in PRINT_NAMES {
            assert_eq!(defined(print_name, Some(HOLDER)), lines, "{name}");
        }
        let formula = format!("COUNTA({lines})>1");
        let rule = wb.get_data_validations(HOLDER).unwrap().remove(0);
        assert_eq!(rule.formula1.as_deref(), Some(formula.as_str()), "{name}");
        let format = wb.get_conditional_formats(HOLDER).unwrap().remove(0).1;
        assert!(
            matches!(&format[0].rule_type,
                ConditionalFormatType::Expression { formula: stored } if *stored == formula),
            "{name}: {format:?}"
        );
        for (cell, target) in [("A1", rows), ("A2", cols)] {
            let link = wb.get_cell_hyperlink(HOLDER, cell).unwrap().unwrap();
            let target = target.replace('$', "");
            assert_eq!(link.link_type, HyperlinkType::Internal(target), "{name}");
        }
    }
}
