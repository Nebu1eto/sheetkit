//! Compares SheetKit with the results of Excel in the files of `tests/data/excel`, whose
//! README describes the format.

use std::collections::BTreeMap;

use sheetkit_core::cell::CellValue;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::utils::cell_ref::{cell_name_to_coordinates, column_number_to_name};
use sheetkit_core::workbook::Workbook;

use super::package::{part_text, with_part, with_parts};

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
    pub arrays: Vec<StoredArray>,
    /// Rows that are hidden: the sheet, and the row.
    pub hidden_rows: Vec<(String, u32)>,
    pub cases: Vec<Case>,
}

/// An array formula among the cells that a section lists.
pub struct StoredArray {
    pub sheet: String,
    pub cell: String,
    pub range: String,
    pub formula: String,
    /// The stored result of the first cell.
    pub value: String,
    /// Whether Excel fits the range to the result.
    pub is_dynamic: bool,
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

/// The number that a cell holds until its array formula takes the place.
const PLACEHOLDER: &str = "987654";

/// The cell metadata that Excel stores for dynamic arrays.
const METADATA: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
    r#"<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
    r#"xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">"#,
    r#"<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" "#,
    r#"cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst>"#,
    r#"<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">"#,
    r#"<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>"#,
    r#"</futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>"#,
    r#"</metadata>"#
);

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

/// Whether `ours` is the text of the complex number `text` but for the last digits, which
/// depend on the mathematical functions of the platform.
fn is_same_complex(ours: &CellValue, text: &str) -> bool {
    let (CellValue::String(ours), CellValue::String(excel)) = (ours, value(text)) else {
        return false;
    };
    let ((ours, our_rest), (excel, rest)) = (numbers_and_rest(ours), numbers_and_rest(&excel));
    let is_near = |(ours, excel): (&f64, &f64)| (ours - excel).abs() <= 4e-14 * excel + 4e-16;
    our_rest == rest && ours.iter().zip(&excel).all(is_near)
}

/// What an array formula with `formula` leaves in one cell of the sheet C, from
/// `evaluate_formula_array`.
fn array_element(workbook: &Workbook, formula: &str) -> CellValue {
    let rows = workbook.evaluate_formula_array("C", formula);
    let rows = rows.unwrap_or_else(|error| panic!("{formula}: {error}"));
    match &rows[0][0] {
        CellValue::Empty => CellValue::Number(0.0),
        // A file cannot hold these codes.
        CellValue::Error(code) if ["#CALC!", "#SPILL!"].contains(&code.as_str()) => {
            CellValue::Error("#VALUE!".to_string())
        }
        value => value.clone(),
    }
}

/// The numbers without a sign in `text`, and the text with `#` in the place of each.
fn numbers_and_rest(text: &str) -> (Vec<f64>, String) {
    let (mut numbers, mut rest, mut number) = (Vec::new(), String::new(), String::new());
    for ch in text.chars().chain(['\n']) {
        let is_exponent = !number.is_empty() && (ch == 'E' || number.ends_with('E'));
        if is_exponent || ch.is_ascii_digit() || ch == '.' {
            number.push(ch);
            continue;
        }
        if let Ok(parsed) = number.parse() {
            numbers.push(parsed);
            rest.push('#');
        } else {
            rest.push_str(&number);
        }
        number.clear();
        rest.push(ch);
    }
    (numbers, rest)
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

/// The array formula of a row `Y`, a dynamic array, or `L`, any other one.
fn stored_array(fields: &[String]) -> StoredArray {
    let (sheet, cell) = sheet_and_cell(&fields[1]);
    StoredArray {
        sheet,
        cell,
        range: fields[2].clone(),
        formula: fields[3].clone(),
        value: fields.get(4).map_or("0", String::as_str).to_string(),
        is_dynamic: fields[0] == "Y",
    }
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
                "L" | "Y" => section.arrays.push(stored_array(&fields)),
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
        self.compare(workbook, section, Some(STORED), |ours, excel| {
            is_same(ours, excel, tolerance)
        });
    }

    /// [`DataFile::check`] for formulas without a stored result. Those that would keep
    /// it have to give Excel's result.
    pub fn check_without_stored_results(&self, section: &str, tolerance: f64) {
        let workbook = self.section(section).workbook();
        self.compare(workbook, section, None, |ours, excel| {
            is_same(ours, excel, tolerance)
        });
    }

    /// [`DataFile::check`] for functions that give complex numbers as texts, which may
    /// differ in their last digits.
    pub fn check_complex(&self, section: &str, tolerance: f64) {
        let workbook = self.section(section).workbook();
        self.compare(workbook, section, Some(STORED), |ours, excel| {
            is_same(ours, excel, tolerance) || is_same_complex(ours, excel)
        });
    }

    /// Whether `case` is a calculated array formula in one cell that gives the same in
    /// every cell, so that `evaluate_formula_array` has to give it too.
    fn is_for_one_cell(&self, case: &Case) -> bool {
        const ABOUT_CELLS: [&str; 4] = [
            "names_semantics.tsv",
            "reference.tsv",
            "reference_info.tsv",
            "spill_operators.tsv",
        ];
        let is_calculated = !matches!(case.expected, Expected::Kept);
        let is_about_cell = ABOUT_CELLS.contains(&self.name)
            || ["ROW()", "COLUMN()"]
                .iter()
                .any(|call| case.formula.contains(call));
        case.mode == 'a' && (case.height, case.width) == (1, 1) && is_calculated && !is_about_cell
    }

    fn compare(
        &self,
        workbook: Workbook,
        section: &str,
        stored: Option<&str>,
        is_same: impl Fn(&CellValue, &str) -> bool,
    ) {
        let cases = self.section(section).cases;
        assert!(!cases.is_empty(), "{section} of {} is empty", self.name);
        let (mut workbook, first_cells) = with_cases(workbook, &cases, stored);
        workbook.calculate_all().unwrap();

        let mut different = Vec::new();
        for case in cases.iter().filter(|case| self.is_for_one_cell(case)) {
            let result = array_element(&workbook, &case.formula);
            let expected = match &case.expected {
                Expected::Known(ours) => ours,
                _ => &case.excel,
            };
            if !is_same(&result, expected) {
                different.push(format!(
                    "{}:{}: evaluate_formula_array of {} | expected {expected} | SheetKit {result:?}",
                    self.name, case.line, case.formula
                ));
            }
        }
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
                if !is_same(&result, expected) {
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
        for array in &self.arrays {
            let number = value(PLACEHOLDER);
            workbook
                .set_cell_value(&array.sheet, &array.cell, number)
                .unwrap();
        }
        let workbook = self.with_arrays(workbook);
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

    /// `workbook` with the array formulas in the cells that hold [`PLACEHOLDER`].
    fn with_arrays(&self, workbook: Workbook) -> Workbook {
        if self.arrays.is_empty() {
            return workbook;
        }
        let bytes = workbook.save_to_buffer().unwrap();
        let end = |part: &str, tag: &str, added: &str| {
            let text = part_text(&bytes, part).replace(tag, &format!("{added}{tag}"));
            (part.to_string(), text)
        };
        let mut replaced = vec![
            ("xl/metadata.xml".to_string(), METADATA.to_string()),
            end(
                "xl/_rels/workbook.xml.rels",
                "</Relationships>",
                r#"<Relationship Id="rIdMetadata" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>"#,
            ),
            end(
                "[Content_Types].xml",
                "</Types>",
                r#"<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>"#,
            ),
        ];
        for (index, sheet) in workbook.sheet_names().iter().enumerate() {
            let part = format!("xl/worksheets/sheet{}.xml", index + 1);
            let mut xml = part_text(&bytes, &part);
            for array in self.arrays.iter().filter(|array| array.sheet == *sheet) {
                let cell = &array.cell;
                let number = format!("<c r=\"{cell}\"><v>{PLACEHOLDER}</v></c>");
                let metadata = if array.is_dynamic { " cm=\"1\"" } else { "" };
                let formula = format!(
                    "<c r=\"{cell}\"{metadata}><f t=\"array\" ref=\"{}\">{}</f><v>{}</v></c>",
                    array.range,
                    escaped(&array.formula),
                    array.value
                );
                assert!(xml.contains(&number), "{cell} is not in {xml}");
                xml = xml.replace(&number, &formula);
            }
            replaced.push((part, xml));
        }
        let replaced: Vec<_> = replaced
            .iter()
            .map(|(part, text)| (part.as_str(), text.clone()))
            .collect();
        Workbook::open_from_buffer(&with_parts(&bytes, &replaced)).unwrap()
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
