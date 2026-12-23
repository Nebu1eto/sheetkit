//! Compares SheetKit with the results of Excel in the files of `tests/data/excel`, whose
//! README describes the format.

use std::collections::BTreeMap;

use sheetkit_core::cell::CellValue;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::utils::cell_ref::{cell_name_to_coordinates, column_number_to_name};
use sheetkit_core::workbook::Workbook;

use super::package::{part_text, with_part};

/// Pairs of a cell and the text of its value, written as in a data file; a formula
/// begins with an equals sign.
pub type Data<'a> = &'a [(&'a str, &'a str)];

/// A file of `tests/data/excel`: its name for the messages, and its text.
#[derive(Clone, Copy)]
pub struct DataFile {
    pub name: &'static str,
    pub text: &'static str,
}

/// The workbook of a measurement, and its formulas.
#[derive(Default)]
pub struct Section {
    /// The sheets in their order.
    pub sheets: Vec<String>,
    /// The cells: the sheet, the cell, and the text of the value.
    pub cells: Vec<(String, String, String)>,
    /// Defined names: the name, what it refers to, and its sheet unless it is a name
    /// of the workbook.
    pub names: Vec<(String, String, Option<String>)>,
    /// Tables: the sheet, and the table.
    pub tables: Vec<(String, TableConfig)>,
    /// Rows that are hidden: the sheet, and the row.
    pub hidden_rows: Vec<(String, u32)>,
    pub cases: Vec<Case>,
}

/// A formula and Excel's result.
pub struct Case {
    /// The number of the line in the file.
    pub line: usize,
    /// `o` for an ordinary formula, `a` for an array formula.
    pub mode: char,
    /// The row of the formula, or its cell.
    pub place: String,
    pub height: usize,
    pub width: usize,
    pub formula: String,
    /// The results of Excel, with ` , ` between columns and ` ; ` between rows.
    pub excel: String,
    pub expected: Expected,
}

/// What SheetKit gives for a formula.
pub enum Expected {
    Excel,
    /// Another result, which is accepted.
    Known(String),
    /// The stored result, because SheetKit does not calculate the formula.
    Kept,
}

/// The stored result that a formula has before the calculation.
const STORED: &str = "987654.321";

/// The value that `text` stands for in a data file.
fn value(text: &str) -> CellValue {
    match text {
        "TRUE" => CellValue::Bool(true),
        "FALSE" => CellValue::Bool(false),
        "EMPTY" => CellValue::String(String::new()),
        _ => match (text.strip_prefix('\''), text.strip_prefix('=')) {
            (Some(text), _) => CellValue::String(text.to_string()),
            (_, Some(formula)) => CellValue::Formula {
                expr: formula.to_string(),
                result: None,
            },
            _ => match text.parse() {
                Ok(number) => CellValue::Number(number),
                Err(_) => CellValue::Error(text.to_string()),
            },
        },
    }
}

fn is_same(ours: &CellValue, text: &str, tolerance: f64) -> bool {
    match (ours, value(text)) {
        (CellValue::Number(ours) | CellValue::Date(ours), CellValue::Number(excel)) => {
            *ours == excel || ((ours - excel) / excel).abs() < tolerance
        }
        (ours, excel) => *ours == excel,
    }
}

fn escaped(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

/// The field `text` of a data file with its `\u{..}` replaced by the characters.
fn unescaped(text: &str) -> String {
    let mut parts = text.split("\\u{");
    let mut result = parts.next().unwrap().to_string();
    for part in parts {
        let (code, rest) = part.split_once('}').unwrap();
        result.push(char::from_u32(u32::from_str_radix(code, 16).unwrap()).unwrap());
        result.push_str(rest);
    }
    result
}

/// The sheet and the cell of `place`, which is on the sheet D unless it names another.
fn sheet_and_cell(place: &str) -> (String, String) {
    let (sheet, cell) = place.rsplit_once('!').unwrap_or(("D", place));
    (sheet.to_string(), cell.to_string())
}

fn table(fields: &[String]) -> (String, TableConfig) {
    let (sheet, range) = sheet_and_cell(&fields[2]);
    let names: Vec<_> = fields[3].split(';').collect();
    let has_totals = fields.get(4).is_some();
    let last = names.len() - 1;
    let columns = names.iter().enumerate().map(|(index, name)| TableColumn {
        name: name.to_string(),
        totals_row_function: (has_totals && index == last).then(|| "sum".to_string()),
        totals_row_label: None,
    });
    let config = TableConfig {
        name: fields[1].clone(),
        display_name: fields[1].clone(),
        range,
        columns: columns.collect(),
        ..TableConfig::default()
    };
    (sheet, config)
}

fn case(line: usize, fields: &[String]) -> Case {
    let (height, width) = fields[2].split_once('x').unwrap();
    let expected = match fields.get(5).map(String::as_str) {
        None => Expected::Excel,
        Some("kept") => Expected::Kept,
        Some("known") => Expected::Known(fields[6].clone()),
        Some(other) => panic!("line {line}: {other}"),
    };
    if let Expected::Known(ours) = &expected {
        assert_ne!(*ours, fields[4], "line {line} is no difference");
    }
    Case {
        line,
        mode: fields[0].chars().next().unwrap(),
        place: fields[1].clone(),
        height: height.parse().unwrap(),
        width: width.parse().unwrap(),
        formula: fields[3].clone(),
        excel: fields[4].clone(),
        expected,
    }
}

impl DataFile {
    /// The formulas of the section `name` and the workbook that they read.
    pub fn section(&self, name: &str) -> Section {
        let mut section = Section::default();
        let (mut is_wanted, mut has_own_workbook) = (false, false);
        for (index, line) in self.text.lines().enumerate() {
            if let Some(header) = line.strip_prefix('[') {
                if is_wanted {
                    break;
                }
                is_wanted = header.strip_suffix(']') == Some(name);
                has_own_workbook = false;
                continue;
            }
            if line.is_empty() || line.starts_with('#') {
                continue;
            }
            let fields: Vec<String> = line.split('\t').map(unescaped).collect();
            if matches!(fields[0].as_str(), "S" | "D" | "H" | "NM" | "T") && !has_own_workbook {
                assert!(section.cases.is_empty(), "line {}: too late", index + 1);
                has_own_workbook = true;
                section = Section::default();
            }
            match fields[0].as_str() {
                "S" => section.sheets.push(fields[1].clone()),
                "D" => {
                    let (sheet, cell) = sheet_and_cell(&fields[1]);
                    section.cells.push((sheet, cell, fields[2].clone()));
                }
                "H" => {
                    let row = fields[2].parse().unwrap();
                    section.hidden_rows.push((fields[1].clone(), row));
                }
                "NM" => {
                    let (name, text) = (fields[1].clone(), fields[2].clone());
                    section.names.push((name, text, fields.get(3).cloned()));
                }
                "T" => section.tables.push(table(&fields)),
                _ if is_wanted => section.cases.push(case(index + 1, &fields)),
                _ => {}
            }
        }
        assert!(is_wanted, "{} has no section {name}", self.name);
        section
    }

    /// Calculates the formulas of a section with `calculate_all` and checks every cell
    /// that they fill. Numbers may differ by `tolerance` relative to the expected ones.
    pub fn check(&self, section: &str, tolerance: f64) {
        let workbook = self.section(section).workbook();
        self.check_in(workbook, section, tolerance);
    }

    /// [`DataFile::check`] with the formulas on the sheet C of `workbook`.
    pub fn check_in(&self, workbook: Workbook, section: &str, tolerance: f64) {
        self.compare(workbook, section, tolerance, Some(STORED));
    }

    /// [`DataFile::check`] for formulas without a stored result. Those that would keep
    /// it have to give Excel's result.
    pub fn check_without_stored_results(&self, section: &str, tolerance: f64) {
        let workbook = self.section(section).workbook();
        self.compare(workbook, section, tolerance, None);
    }

    fn compare(&self, workbook: Workbook, section: &str, tolerance: f64, stored: Option<&str>) {
        let cases = self.section(section).cases;
        assert!(!cases.is_empty(), "{section} of {} is empty", self.name);
        let (mut workbook, first_cells) = with_cases(workbook, &cases, stored);
        workbook.calculate_all().unwrap();

        let mut different = Vec::new();
        for (case, (first_col, first_row)) in cases.iter().zip(first_cells) {
            let expected = match (&case.expected, stored) {
                (Expected::Known(ours), _) => results(case, ours),
                (Expected::Kept, Some(stored)) => vec![vec![stored; case.width]; case.height],
                _ => results(case, &case.excel),
            };
            for (row, col) in positions(case) {
                let cell = cell_name(first_col + col as u32, first_row + row as u32);
                let result = match workbook.get_cell_value("C", &cell).unwrap() {
                    CellValue::Formula { result, .. } => {
                        result.map_or(CellValue::Empty, |value| *value)
                    }
                    value => value,
                };
                let expected = expected[row][col];
                if !is_same(&result, expected, tolerance) {
                    different.push(format!(
                        "{}:{}: {} {} at {row},{col} | expected {expected} | SheetKit {result:?}",
                        self.name, case.line, case.mode, case.formula
                    ));
                }
            }
        }
        assert!(different.is_empty(), "{different:#?}");
    }
}

impl Section {
    /// A workbook with everything that the section lists but its formulas. Without a
    /// list of sheets it has the sheet D.
    pub fn workbook(&self) -> Workbook {
        let mut workbook = Workbook::new();
        let first = self.sheets.first().map_or("D", String::as_str);
        workbook.set_sheet_name("Sheet1", first).unwrap();
        for sheet in self.sheets.iter().skip(1) {
            workbook.new_sheet(sheet).unwrap();
        }
        for (sheet, cell, text) in &self.cells {
            workbook.set_cell_value(sheet, cell, value(text)).unwrap();
        }
        for (sheet, row) in &self.hidden_rows {
            workbook.set_row_visible(sheet, *row, false).unwrap();
        }
        for (sheet, config) in &self.tables {
            workbook.add_table(sheet, config).unwrap();
        }
        if self.names.is_empty() {
            return workbook;
        }
        let names: String = self.names.iter().map(|name| self.name_xml(name)).collect();
        let bytes = workbook.save_to_buffer().unwrap();
        let part = "xl/workbook.xml";
        let xml = part_text(&bytes, part);
        let named = xml.replace(
            "</sheets>",
            &format!("</sheets><definedNames>{names}</definedNames>"),
        );
        assert_ne!(named, xml, "the workbook lists no sheets");
        Workbook::open_from_buffer(&with_part(&bytes, part, named)).unwrap()
    }

    fn name_xml(&self, (name, text, sheet): &(String, String, Option<String>)) -> String {
        let scope = sheet.as_ref().map_or(String::new(), |sheet| {
            let index = self.sheets.iter().position(|other| other == sheet);
            format!(" localSheetId=\"{}\"", index.unwrap())
        });
        let text = escaped(text);
        format!("<definedName name=\"{name}\"{scope}>{text}</definedName>")
    }
}

/// Writes `data` to `sheet`.
pub fn fill(workbook: &mut Workbook, sheet: &str, data: Data) {
    for (cell, text) in data {
        workbook.set_cell_value(sheet, cell, value(text)).unwrap();
    }
}

/// `workbook` with `cases` on its sheet C, which is added if it is missing, and the
/// column and row of each case. A case that names only its row gets columns of its own.
fn with_cases(
    mut workbook: Workbook,
    cases: &[Case],
    stored: Option<&str>,
) -> (Workbook, Vec<(u32, u32)>) {
    let sheet = |workbook: &Workbook| workbook.sheet_names().iter().position(|name| *name == "C");
    if sheet(&workbook).is_none() {
        workbook.new_sheet("C").unwrap();
    }
    let part = format!("xl/worksheets/sheet{}.xml", sheet(&workbook).unwrap() + 1);
    let bytes = workbook.save_to_buffer().unwrap();
    let stored = stored.map_or(String::new(), |stored| format!("<v>{stored}</v>"));

    let mut rows: BTreeMap<u32, BTreeMap<u32, String>> = BTreeMap::new();
    let mut first_cells = Vec::new();
    let mut next_col = 100;
    for case in cases {
        let (first_col, first_row) = match case.place.parse() {
            Ok(row) => {
                next_col += case.width as u32;
                (next_col - case.width as u32, row)
            }
            Err(_) => cell_name_to_coordinates(&case.place).unwrap(),
        };
        first_cells.push((first_col, first_row));
        let formula = escaped(&case.formula);
        let formula = match case.mode {
            'o' => format!("<f>{formula}</f>"),
            'a' => format!(
                "<f t=\"array\" ref=\"{}:{}\">{formula}</f>",
                cell_name(first_col, first_row),
                cell_name(
                    first_col + case.width as u32 - 1,
                    first_row + case.height as u32 - 1
                )
            ),
            mode => panic!("line {}: no formula has the mode {mode}", case.line),
        };
        for (row, col) in positions(case) {
            let formula = if (row, col) == (0, 0) { &formula } else { "" };
            let (row, col) = (first_row + row as u32, first_col + col as u32);
            let xml = format!("<c r=\"{}\">{formula}{stored}</c>", cell_name(col, row));
            let previous = rows.entry(row).or_default().insert(col, xml);
            assert!(previous.is_none(), "line {}: a used cell", case.line);
        }
    }
    let rows: String = rows
        .iter()
        .map(|(row, cells)| {
            let cells: String = cells.values().map(String::as_str).collect();
            format!("<row r=\"{row}\">{cells}</row>")
        })
        .collect();
    let xml = part_text(&bytes, &part);
    let data = format!("<sheetData>{rows}</sheetData>");
    let filled = xml
        .replace("<sheetData></sheetData>", &data)
        .replace("<sheetData/>", &data);
    assert_ne!(filled, xml, "the sheet C has no empty sheetData");
    let bytes = with_part(&bytes, &part, filled);
    (Workbook::open_from_buffer(&bytes).unwrap(), first_cells)
}

fn cell_name(col: u32, row: u32) -> String {
    format!("{}{row}", column_number_to_name(col).unwrap())
}

/// The rows and columns of `text`, a result of `case`.
fn results<'a>(case: &Case, text: &'a str) -> Vec<Vec<&'a str>> {
    let results: Vec<Vec<&str>> = match (case.height, case.width) {
        (1, 1) => vec![vec![text]],
        _ => text
            .split(" ; ")
            .map(|row| row.split(" , ").collect())
            .collect(),
    };
    let is_complete =
        results.len() == case.height && results.iter().all(|row| row.len() == case.width);
    assert!(is_complete, "line {}: the results do not fit", case.line);
    results
}

/// The 0-based rows and columns that `case` fills, row by row.
fn positions(case: &Case) -> impl Iterator<Item = (usize, usize)> {
    let width = case.width;
    (0..case.height).flat_map(move |row| (0..width).map(move |col| (row, col)))
}
