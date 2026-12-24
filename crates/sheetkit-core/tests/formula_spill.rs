//! Dynamic arrays that a file already has: their cells after a calculation and after
//! writes, against the results of Excel.

mod support;

use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::utils::cell_ref::{cell_name_to_coordinates, coordinates_to_cell_name};
use sheetkit_core::workbook::Workbook;

use support::package::{part_text, parts, with_parts};

/// Rows of a workbook, of writes, and of the cells that Excel shows then. README.md in
/// the folder of the file describes them.
const EXCEL: &str = include_str!("data/excel/spill.tsv");

/// The cell metadata that Excel stores for dynamic arrays.
const METADATA: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
    "\n",
    r#"<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
    r#"xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">"#,
    r#"<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" "#,
    r#"copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" "#,
    r#"clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>"#,
    r#"<futureMetadata name="XLDAPR" count="1"><bk><extLst>"#,
    r#"<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">"#,
    r#"<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>"#,
    r#"</futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>"#,
    r#"</metadata>"#
);

/// The stored value of a formula cell before the calculation.
const STORED: &str = "987654";

fn escaped(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

/// The sheet and the cell of `place`, on the sheet D unless it names another.
fn sheet_and_cell(place: &str) -> (&str, &str) {
    place.split_once('!').unwrap_or(("D", place))
}

/// The value that `text` stands for in the data file.
fn value(text: &str) -> CellValue {
    match (text, text.strip_prefix('\''), text.strip_prefix('=')) {
        ("TRUE", ..) => CellValue::Bool(true),
        ("FALSE", ..) => CellValue::Bool(false),
        ("EMPTY", ..) => CellValue::String(String::new()),
        ("-", ..) => CellValue::Empty,
        (_, Some(text), _) => CellValue::String(text.to_string()),
        (_, _, Some(formula)) => CellValue::Formula {
            expr: formula.to_string(),
            result: None,
        },
        _ => match text.parse() {
            Ok(number) => CellValue::Number(number),
            Err(_) => CellValue::Error(text.to_string()),
        },
    }
}

/// The path of the part of `sheet`.
fn sheet_part(workbook: &Workbook, sheet: &str) -> String {
    let names = workbook.sheet_names();
    let index = names.iter().position(|name| *name == sheet).unwrap();
    format!("xl/worksheets/sheet{}.xml", index + 1)
}

/// The XML of `sheet` in a new file.
fn sheet_xml(workbook: &Workbook, sheet: &str) -> String {
    let bytes = workbook.save_to_buffer().unwrap();
    part_text(&bytes, &sheet_part(workbook, sheet))
}

/// `workbook` with array formulas in place of the numbers in cells: each has a cell, its
/// attributes, a range, and a formula. The workbook gets the metadata part `metadata`.
fn with_arrays(
    workbook: &Workbook,
    arrays: &[(&str, &str, &str, String)],
    metadata: &str,
) -> Workbook {
    let bytes = workbook.save_to_buffer().unwrap();
    let rels = "xl/_rels/workbook.xml.rels";
    let types = "[Content_Types].xml";
    let relationship = r#"<Relationship Id="rIdMetadata" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>"#;
    let content_type = r#"<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>"#;
    let mut replacements = vec![
        ("xl/metadata.xml".to_string(), metadata.to_string()),
        (
            rels.to_string(),
            part_text(&bytes, rels).replace("</Relationships>", relationship),
        ),
        (
            types.to_string(),
            part_text(&bytes, types).replace("</Types>", content_type),
        ),
    ];
    for sheet in workbook.sheet_names() {
        let part = sheet_part(workbook, sheet);
        let mut xml = part_text(&bytes, &part);
        let arrays = arrays
            .iter()
            .filter(|array| sheet_and_cell(array.0).0 == sheet);
        for (place, attributes, range, formula) in arrays {
            let cell = sheet_and_cell(place).1;
            let number = format!("<c r=\"{cell}\"><v>{STORED}</v></c>");
            assert!(xml.contains(&number), "{place} not in {xml}");
            let formula = escaped(formula);
            let array = format!(
                "<c r=\"{cell}\"{attributes}><f t=\"array\" ref=\"{range}\">{formula}</f><v>{STORED}</v></c>"
            );
            xml = xml.replace(&number, &array);
        }
        replacements.push((part, xml));
    }
    let replacements: Vec<_> = replacements
        .iter()
        .map(|(part, text)| (part.as_str(), text.clone()))
        .collect();
    Workbook::open_from_buffer(&with_parts(&bytes, &replacements)).unwrap()
}

/// The workbook that `rows` describe.
fn build(rows: &[Vec<&str>]) -> Workbook {
    let mut workbook = Workbook::new();
    workbook.set_sheet_name("Sheet1", "D").unwrap();
    let of_kind = |kind: &'static str| rows.iter().filter(move |row| row[0] == kind);
    for row in of_kind("S") {
        workbook.new_sheet(row[1]).unwrap();
    }
    for row in of_kind("T") {
        let (sheet, range) = sheet_and_cell(row[2]);
        let columns = row[3].split(';').map(|name| TableColumn {
            name: name.to_string(),
            totals_row_function: None,
            totals_row_label: None,
        });
        let config = TableConfig {
            name: row[1].to_string(),
            display_name: row[1].to_string(),
            range: range.to_string(),
            columns: columns.collect(),
            ..TableConfig::default()
        };
        workbook.add_table(sheet, &config).unwrap();
    }
    let mut arrays = Vec::new();
    for row in rows {
        match row[0] {
            "D" => {
                let (sheet, cell) = sheet_and_cell(row[1]);
                workbook.set_cell_value(sheet, cell, value(row[2])).unwrap();
            }
            "M" => {
                let (first, last) = row[2].split_once(':').unwrap();
                workbook.merge_cells(row[1], first, last).unwrap();
            }
            "Y" | "L" => {
                let (sheet, cell) = sheet_and_cell(row[1]);
                workbook.set_cell_value(sheet, cell, value(STORED)).unwrap();
                let attributes = if row[0] == "Y" { " cm=\"1\"" } else { "" };
                arrays.push((row[1], attributes, row[2], row[3].to_string()));
            }
            _ => {}
        }
    }
    with_arrays(&workbook, &arrays, METADATA)
}

/// The rows `text` with a tab in place of every bar.
fn workbook(text: &str) -> Workbook {
    let rows: Vec<Vec<&str>> = text
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty())
        .map(|line| line.split('|').map(str::trim).collect())
        .collect();
    build(&rows)
}

/// The value that a cell shows. A cell with an empty formula is one that Excel stores for
/// a volatile array.
fn shown(workbook: &Workbook, place: &str) -> CellValue {
    let (sheet, cell) = sheet_and_cell(place);
    match workbook.get_cell_value(sheet, cell).unwrap() {
        CellValue::Formula { result, .. } => result.map_or(CellValue::Empty, |value| *value),
        value => value,
    }
}

/// The numbers in `column` of the sheet D from the first row on, `None` for a blank cell.
fn column(workbook: &Workbook, column: &str, count: u32) -> Vec<Option<f64>> {
    let cells = (1..=count).map(|row| shown(workbook, &format!("{column}{row}")));
    cells
        .map(|value| match value {
            CellValue::Number(number) => Some(number),
            CellValue::Empty => None,
            other => panic!("{column}: {other:?}"),
        })
        .collect()
}

fn numbers(values: &[i32]) -> Vec<Option<f64>> {
    values.iter().map(|&value| Some(value.into())).collect()
}

fn error(code: &str) -> CellValue {
    CellValue::Error(code.to_string())
}

/// The range that the formula of a cell stores.
fn range(workbook: &Workbook, place: &str) -> Option<String> {
    let (sheet, cell) = sheet_and_cell(place);
    let xml = sheet_xml(workbook, sheet);
    let start = xml.find(&format!("<c r=\"{cell}\""))?;
    let cell = &xml[start..start + xml[start..].find("</c>")?];
    let range = cell.split(" ref=\"").nth(1)?;
    Some(range[..range.find('"')?].to_string())
}

fn section(name: &str) -> Vec<Vec<&'static str>> {
    let lines = EXCEL
        .lines()
        .skip_while(|line| *line != format!("[{name}]"))
        .skip(1)
        .take_while(|line| !line.starts_with('['));
    let rows: Vec<Vec<&str>> = lines
        .filter(|line| !line.is_empty() && !line.starts_with('#'))
        .map(|line| line.split('\t').collect())
        .collect();
    assert!(!rows.is_empty(), "{name}");
    rows
}

/// Compares the cells of a section with those that SheetKit gives, apart from the cells
/// `except`. The writes come after a first calculation.
fn assert_section(name: &str, except: &[&str]) {
    let rows = section(name);
    let mut workbook = build(&rows);
    workbook.calculate_all().unwrap();
    for row in rows.iter().filter(|row| row[0] == "E") {
        let (sheet, cell) = sheet_and_cell(row[1]);
        workbook.set_cell_value(sheet, cell, value(row[2])).unwrap();
    }
    workbook.calculate_all().unwrap();

    let mut compared = 0;
    let mut differences = Vec::new();
    for area in rows.iter().filter(|row| row[0] == "P") {
        let (sheet, area) = sheet_and_cell(area[1]);
        let expected: Vec<&Vec<&str>> = rows
            .iter()
            .filter(|row| row[0] == "R" && sheet_and_cell(row[1]).0 == sheet)
            .collect();
        for row in &expected {
            if except.contains(&row[1]) {
                continue;
            }
            compared += 1;
            let ours = shown(&workbook, row[1]);
            if ours != value(row[3]) {
                differences.push(format!("{}: {ours:?}, Excel {}", row[1], row[3]));
            }
            if row[2] != "-" && range(&workbook, row[1]).as_deref() != Some(row[2]) {
                let ours = range(&workbook, row[1]);
                differences.push(format!("{}: range {ours:?}, Excel {}", row[1], row[2]));
            }
        }
        // No other cell of the area holds a value.
        let (first, last) = area.split_once(':').unwrap();
        let (first, last) = (
            cell_name_to_coordinates(first).unwrap(),
            cell_name_to_coordinates(last).unwrap(),
        );
        for (col, row) in workbook.get_occupied_cells(sheet).unwrap() {
            let place = format!("{sheet}!{}", coordinates_to_cell_name(col, row).unwrap());
            let is_inside = (first.0..=last.0).contains(&col) && (first.1..=last.1).contains(&row);
            if is_inside
                && !expected.iter().any(|row| row[1] == place)
                && !except.contains(&place.as_str())
                && shown(&workbook, &place) != CellValue::Empty
            {
                differences.push(format!(
                    "{place}: {:?}, Excel blank",
                    shown(&workbook, &place)
                ));
            }
        }
    }
    assert!(compared > 2, "{name}: {compared} cells compared");
    assert!(
        differences.is_empty(),
        "{name}:\n{}",
        differences.join("\n")
    );
}

#[test]
fn every_result_spills_as_in_excel() {
    assert_cases("cases");
}

/// A dynamic array with one value uses all elements of the arrays inside it. An array
/// formula in one cell uses the first element of some of them.
#[test]
fn a_total_of_an_array_counts_every_element() {
    assert_cases("totals");
}

/// Compares the results of the dynamic arrays of a section, each stored with one cell.
fn assert_cases(name: &str) {
    let rows = section(name);
    let mut data: Vec<Vec<&str>> = rows.iter().filter(|row| row[0] != "d").cloned().collect();
    data.push(vec!["S", "C"]);
    let cases: Vec<_> = rows.iter().filter(|row| row[0] == "d").collect();
    let place = |index: usize, row: usize, col: usize| {
        let col = (1 + 8 * index + col) as u32;
        format!(
            "C!{}",
            coordinates_to_cell_name(col, 2 + row as u32).unwrap()
        )
    };
    let places: Vec<(String, String)> = (0..cases.len())
        .map(|index| {
            let place = place(index, 0, 0);
            let cell = sheet_and_cell(&place).1.to_string();
            (place, cell)
        })
        .collect();
    for (case, (place, cell)) in cases.iter().zip(&places) {
        data.push(vec!["Y", place, cell, case[3]]);
    }
    let mut workbook = build(&data);
    workbook.calculate_all().unwrap();
    let mut differences = Vec::new();
    for (index, case) in cases.iter().enumerate() {
        if case.get(5) == Some(&"kept") {
            assert_eq!(shown(&workbook, &place(index, 0, 0)), value(STORED));
            continue;
        }
        for (row, cells) in case[4].split(" ; ").enumerate() {
            for (col, excel) in cells.split(" , ").enumerate() {
                let ours = shown(&workbook, &place(index, row, col));
                if ours != value(excel) {
                    differences.push(format!("{} ({row}, {col}): {ours:?}, {excel}", case[3]));
                }
            }
        }
    }
    assert!(cases.len() > 9);
    assert!(
        differences.is_empty(),
        "{name}:\n{}",
        differences.join("\n")
    );
}

#[test]
fn spills_blocks_and_writes_are_those_of_excel() {
    // Excel calculated the lower of two arrays first that both had no cells yet. SheetKit
    // calculates the upper one first. A random size can be the same twice.
    let except = [
        "Over!A3", "Over!B1", "Over!B2", "Over!B3", "Over!B4", "Over!B5", "Over!C3", "Vol!A1",
        "Vol!C1",
    ];
    let random: Vec<String> = (2..=60).map(|row| format!("Vol!A{row}")).collect();
    let except: Vec<&str> = except
        .into_iter()
        .chain(random.iter().map(String::as_str))
        .collect();
    assert_section("sheets", &except);
}

/// Excel stores an empty formula in the other cells of an array with a volatile function.
#[test]
fn cells_with_an_empty_formula_belong_to_the_array() {
    let wb = workbook(
        "L | A1 | A1:A3 | OFFSET(D!C1:C3,0,0)*2
         D | A2 | 555
         D | A3 | 555
         D | C1 | 1
         D | C2 | 2
         D | C3 | 3
         Y | E1 | E1:E3 | OFFSET(D!C1:C2,0,0)*2
         D | E2 | 555
         D | E3 | 555",
    );
    let bytes = wb.save_to_buffer().unwrap();
    let part = sheet_part(&wb, "D");
    let xml = part_text(&bytes, &part);
    let patched = xml.replace("<v>555</v>", "<f ca=\"1\"/><v>555</v>");
    assert_eq!(patched.matches("<f ca=\"1\"/>").count(), 4);
    let mut wb = Workbook::open_from_buffer(&with_parts(&bytes, &[(&part, patched)])).unwrap();
    wb.calculate_all().unwrap();
    for (cell, number) in [("A2", 4.0), ("A3", 6.0), ("E1", 2.0), ("E2", 4.0)] {
        assert_eq!(shown(&wb, cell), CellValue::Number(number), "{cell}");
    }
    assert_eq!(wb.get_cell_value("D", "E3").unwrap(), CellValue::Empty);
}

#[test]
fn an_array_keeps_its_cells_from_another_one() {
    assert_section("overlap", &[]);
}

/// An array formula entered with Ctrl+Shift+Enter over more cells than SheetKit fills
/// keeps them, although it is not calculated.
#[test]
fn an_array_does_not_spill_into_an_array_formula_that_is_too_large() {
    let mut wb = workbook(
        "L | B1 | B1:D1048576 | 1
         Y | A2 | A2 | _xlfn.SEQUENCE(1,2)
         Y | E2 | E2 | _xlfn.SEQUENCE(1,2)",
    );
    wb.calculate_all().unwrap();
    assert_eq!(shown(&wb, "A2"), error("#VALUE!"));
    assert_eq!(shown(&wb, "F2"), CellValue::Number(2.0));
}

#[test]
fn an_array_does_not_spill_into_merged_cells() {
    assert_section("merged", &[]);
}

/// Arrays whose cells in the file are partly merged, of the same size, longer, and shorter.
#[test]
fn an_array_keeps_the_merged_cells_that_it_has_filled() {
    assert_section("merged_before", &[]);
}

#[test]
fn an_array_does_not_spill_into_a_table() {
    assert_section("tables", &[]);
}

#[test]
fn a_calculation_keeps_the_metadata_and_changes_nothing_twice() {
    let mut wb = workbook(
        "D | C1 | 4
         Y | A1 | A1:A2 | _xlfn.SEQUENCE(C1)
         D | A2 | 7
         Y | E1 | E1 | _xlfn.SEQUENCE(3)
         D | E2 | 1",
    );
    wb.calculate_all().unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    assert_eq!(part_text(&bytes, "xl/metadata.xml"), METADATA);
    let xml = sheet_xml(&wb, "D");
    assert!(
        xml.contains("<c r=\"A1\" cm=\"1\"><f t=\"array\" ref=\"A1:A4\">"),
        "{xml}"
    );
    assert!(
        xml.contains(" t=\"e\" cm=\"1\"><f t=\"array\" ref=\"E1\" aca=\"true\" ca=\"true\">"),
        "{xml}"
    );
    let mut again = Workbook::open_from_buffer(&bytes).unwrap();
    again.calculate_all().unwrap();
    assert_eq!(parts(&again.save_to_buffer().unwrap()), parts(&bytes));
}

#[test]
fn a_changed_input_grows_and_shrinks_the_range() {
    let mut wb = workbook(
        "D | C1 | 3
         Y | A1 | A1:A3 | _xlfn.SEQUENCE(C1)
         D | A2 | 2
         D | A3 | 3
         D | D1 | =A5*10
         D | D2 | =SUM(A1:A9)
         D | D3 | =COUNTBLANK(A1:A9)
         D | D4 | =SUM(INDIRECT(\"A4:A6\"))
         Y | E1 | E1 | _xlfn._xlws.FILTER(A4:A6,A4:A6>4,\"none\")
         D | F1 | =COUNT(E1:E9)",
    );
    for size in [3, 6, 2, 5, 1, 6] {
        wb.set_cell_value("D", "C1", f64::from(size)).unwrap();
        wb.calculate_all().unwrap();
        let mut expected = numbers(&(1..=size).collect::<Vec<_>>());
        expected.resize(8, None);
        assert_eq!(column(&wb, "A", 8), expected, "{size}");
        let filled = |row: i32| if row <= size { row } else { 0 };
        assert_eq!(
            column(&wb, "D", 4),
            numbers(&[
                filled(5) * 10,
                size * (size + 1) / 2,
                9 - size,
                filled(4) + filled(5) + filled(6)
            ]),
            "{size}"
        );
        let found = (4..=size).filter(|row| *row > 4).count();
        assert_eq!(shown(&wb, "F1"), CellValue::Number(found as f64), "{size}");
        let last = if size == 1 {
            String::new()
        } else {
            format!(":A{size}")
        };
        assert_eq!(range(&wb, "A1"), Some(format!("A1{last}")));
        let occupied = wb.get_occupied_cells("D").unwrap();
        assert!(!occupied.contains(&(1, size as u32 + 1)), "{size}");
    }
}

#[test]
fn a_chain_of_arrays_that_grow_into_each_other_settles() {
    // Every array reads only a cell that the one before it does not fill yet, and comes
    // before it in the order.
    let mut rows = String::from("Y | L1 | L1 | _xlfn.SEQUENCE(4)\n");
    for (cell, input) in [("I1", "L4"), ("F1", "I4"), ("C1", "F4")] {
        rows += &format!("Y | {cell} | {cell} | _xlfn.SEQUENCE({input})\n");
    }
    rows += "D | A1 | =C3+C4";
    let mut wb = workbook(&rows);
    wb.calculate_all().unwrap();
    for name in ["C", "F", "I", "L"] {
        assert_eq!(column(&wb, name, 4), numbers(&[1, 2, 3, 4]), "{name}");
    }
    assert_eq!(shown(&wb, "A1"), CellValue::Number(7.0));
}

#[test]
fn a_longer_chain_than_the_passes_keeps_every_stored_result() {
    let rows: Vec<String> = (0..40)
        .map(|index| {
            let name = |col: u32| coordinates_to_cell_name(col, 1).unwrap();
            let input = coordinates_to_cell_name(3 * (index + 1) + 1, 4).unwrap();
            let cell = name(3 * index + 1);
            let size = if index == 39 { "4".to_string() } else { input };
            format!("Y | {cell} | {cell} | _xlfn.SEQUENCE({size})")
        })
        .collect();
    let mut wb = workbook(&rows.join("\n"));
    let before = sheet_xml(&wb, "D");
    wb.calculate_all().unwrap();
    assert_eq!(sheet_xml(&wb, "D"), before);
}

#[test]
fn an_array_that_reads_its_own_cells_is_a_cycle() {
    for range in ["A1", "A1:A3"] {
        let mut wb = workbook(&format!(
            "Y | A1 | {range} | _xlfn.SEQUENCE(3+COUNT(A2:A9))\nD | B1 | =A1"
        ));
        let before = sheet_xml(&wb, "D");
        let result = wb.calculate_all();
        assert!(
            matches!(result, Err(Error::CircularReference { .. })),
            "{result:?}"
        );
        assert_eq!(sheet_xml(&wb, "D"), before);
    }
}

/// Excel shows #SPILL! or the cells of one of the sizes, so that the stored cells stay.
#[test]
fn an_array_of_random_size_keeps_its_cells() {
    // The size of the last one comes from another cell.
    let cells = ["B1", "B2", "B3", "B4", "B5"];
    let mut wb = workbook(
        "Y | B1 | B1 | _xlfn.SEQUENCE(1,RANDBETWEEN(1,16000))
         Y | B2 | B2 | _xlfn.SEQUENCE(1,RANDBETWEEN(1,16000))
         Y | B3 | B3 | _xlfn.SEQUENCE(1,RANDBETWEEN(1,16000))
         Y | B4 | B4 | _xlfn.SEQUENCE(1,RANDBETWEEN(1,16000))
         D | A1 | =RANDBETWEEN(1,16000)
         Y | B5 | B5 | _xlfn.SEQUENCE(1,A1)
         Y | B6 | B6 | _xlfn.SEQUENCE(1,3)+0*RAND()
         Y | B7 | B7 | _xlfn.SEQUENCE(1,3+0*RAND())",
    );
    let stored = cells.map(|cell| shown(&wb, cell));
    wb.calculate_all().unwrap();
    for (cell, stored) in cells.iter().zip(stored) {
        assert_eq!(shown(&wb, cell), stored, "{cell}");
        assert_eq!(range(&wb, cell).as_deref(), Some(*cell));
    }
    assert_eq!(range(&wb, "B6").as_deref(), Some("B6:D6"));
    assert_eq!(range(&wb, "B7").as_deref(), Some("B7:D7"));
}

/// An array in A1:A4 and formulas that read it.
fn spilled() -> Workbook {
    let mut wb = workbook(
        "Y | A1 | A1 | _xlfn.SEQUENCE(4)
         D | B1 | =SUM(A1:A4)
         D | B2 | =IFERROR(A1,\"blocked\")",
    );
    wb.calculate_all().unwrap();
    assert_eq!(
        column(&wb, "A", 5),
        [numbers(&[1, 2, 3, 4]), vec![None]].concat()
    );
    wb
}

#[test]
fn a_write_into_the_range_blocks_the_array_at_once() {
    type Write = fn(&mut Workbook) -> sheetkit_core::error::Result<()>;
    let writes: [(&str, Write); 5] = [
        ("cell", |wb| wb.set_cell_value("D", "A3", 99.0)),
        ("cells", |wb| {
            wb.set_cell_values("D", vec![("A3".to_string(), CellValue::Number(99.0))])
        }),
        ("rows", |wb| {
            let rows = [CellValue::Empty, CellValue::Number(99.0)].map(|value| vec![value]);
            wb.set_sheet_data("D", rows.to_vec(), 2, 1)
        }),
        ("row", |wb| {
            wb.set_row_values("D", 3, 1, vec![CellValue::Number(99.0)])
        }),
        ("formula", |wb| wb.set_cell_formula("D", "A3", "90+9")),
    ];
    for (name, write) in writes {
        let mut wb = spilled();
        write(&mut wb).unwrap();
        assert_eq!(shown(&wb, "A1"), error("#VALUE!"), "{name}");
        assert_eq!(range(&wb, "A1").as_deref(), Some("A1"), "{name}");
        for cell in ["A2", "A4"] {
            assert_eq!(
                wb.get_cell_value("D", cell).unwrap(),
                CellValue::Empty,
                "{name}"
            );
        }
        wb.calculate_all().unwrap();
        assert_eq!(shown(&wb, "A1"), error("#VALUE!"), "{name}");
        assert_eq!(shown(&wb, "A3"), CellValue::Number(99.0), "{name}");
        assert_eq!(shown(&wb, "B1"), error("#VALUE!"), "{name}");
        assert_eq!(
            shown(&wb, "B2"),
            CellValue::String("blocked".to_string()),
            "{name}"
        );

        wb.set_cell_value("D", "A3", CellValue::Empty).unwrap();
        wb.calculate_all().unwrap();
        assert_eq!(column(&wb, "A", 4), numbers(&[1, 2, 3, 4]), "{name}");
        assert_eq!(shown(&wb, "B1"), CellValue::Number(10.0), "{name}");
    }
}

#[test]
fn clearing_a_cell_of_the_range_changes_nothing() {
    let mut wb = spilled();
    let before = sheet_xml(&wb, "D");
    wb.set_cell_value("D", "A3", CellValue::Empty).unwrap();
    assert_eq!(sheet_xml(&wb, "D"), before);
    let empty = ["A2", "A3"].map(|cell| (cell.to_string(), CellValue::Empty));
    wb.set_cell_values("D", empty.to_vec()).unwrap();
    assert_eq!(sheet_xml(&wb, "D"), before);
}

#[test]
fn a_write_to_the_first_cell_clears_the_others() {
    let mut wb = spilled();
    wb.set_cell_value("D", "A1", 5.0).unwrap();
    assert_eq!(column(&wb, "A", 4), [Some(5.0), None, None, None]);
    let mut wb = spilled();
    wb.set_cell_value("D", "A1", CellValue::Empty).unwrap();
    assert_eq!(column(&wb, "A", 4), [None; 4]);
    let mut wb = spilled();
    let cells = [("A3", 30.0), ("A1", 10.0)];
    let cells = cells.map(|(cell, number)| (cell.to_string(), CellValue::Number(number)));
    wb.set_cell_values("D", cells.to_vec()).unwrap();
    assert_eq!(column(&wb, "A", 4), [Some(10.0), None, Some(30.0), None]);
    wb.calculate_all().unwrap();
    assert_eq!(shown(&wb, "B1"), CellValue::Number(40.0));
}

#[test]
fn a_style_in_the_way_is_no_content() {
    let mut wb = workbook("Y | A1 | A1 | _xlfn.SEQUENCE(4)");
    let style = wb
        .add_style(&sheetkit_core::style::Style::default())
        .unwrap();
    wb.set_cell_style("D", "A3", style).unwrap();
    wb.set_cell_style("D", "A6", style).unwrap();
    wb.calculate_all().unwrap();
    assert_eq!(
        column(&wb, "A", 6),
        [numbers(&[1, 2, 3, 4]), vec![None; 2]].concat()
    );
    wb.set_cell_value("D", "A2", 9.0).unwrap();
    assert_eq!(wb.get_cell_style("D", "A3").unwrap(), Some(style));
    assert_eq!(shown(&wb, "A3"), CellValue::Empty);
}

#[test]
fn rows_and_copies_keep_the_range() {
    let mut wb = spilled();
    wb.set_cell_value("D", "A6", 60.0).unwrap();
    wb.insert_rows("D", 3, 1).unwrap();
    wb.calculate_all().unwrap();
    assert_eq!(range(&wb, "A1").as_deref(), Some("A1:A4"));
    assert_eq!(
        column(&wb, "A", 7),
        [numbers(&[1, 2, 3, 4]), vec![None, None, Some(60.0)]].concat()
    );
    wb.remove_rows("D", 2, 2).unwrap();
    wb.calculate_all().unwrap();
    assert_eq!(
        column(&wb, "A", 5),
        [numbers(&[1, 2, 3, 4]), vec![Some(60.0)]].concat()
    );
    wb.copy_sheet("D", "Copy").unwrap();
    wb.set_cell_value("Copy", "A3", 7.0).unwrap();
    wb.calculate_all().unwrap();
    assert_eq!(shown(&wb, "Copy!A1"), error("#VALUE!"));
    assert_eq!(column(&wb, "A", 4), numbers(&[1, 2, 3, 4]));
    // The row above pushes the array against the number below it.
    wb.insert_rows("D", 1, 1).unwrap();
    wb.remove_rows("D", 4, 1).unwrap();
    wb.calculate_all().unwrap();
    assert_eq!(shown(&wb, "A2"), error("#VALUE!"));
    assert_eq!(shown(&wb, "A5"), CellValue::Number(60.0));
}

/// Excel stores the records of errors and other rich values in the same part.
#[test]
fn the_metadata_record_of_the_cell_decides() {
    let metadata = METADATA
        .replace(
            "<metadataType name=\"XLDAPR\"",
            "<metadataType name=\"XLRICHVALUE\"/><metadataType name=\"XLDAPR\"",
        )
        .replace(
            "<futureMetadata name=\"XLDAPR\" count=\"1\">",
            "<futureMetadata name=\"XLRICHVALUE\" count=\"1\"><bk/></futureMetadata>\
             <futureMetadata name=\"XLDAPR\" count=\"2\"><bk><extLst/></bk>",
        )
        .replace(
            "<cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk>",
            "<cellMetadata count=\"4\"><bk><rc t=\"1\" v=\"0\"/></bk><bk><rc t=\"2\" v=\"0\"/></bk>\
             <bk><rc t=\"1\" v=\"0\"/><rc t=\"2\" v=\"1\"/></bk><bk><rc t=\"2\" v=\"7\"/></bk>",
        );
    let mut wb = Workbook::new();
    wb.set_sheet_name("Sheet1", "D").unwrap();
    let cells = ["A1", "C1", "E1", "G1", "I1"];
    let mut arrays = Vec::new();
    for (index, cell) in cells.into_iter().enumerate() {
        wb.set_cell_value("D", cell, value(STORED)).unwrap();
        let record = format!(" cm=\"{}\"", index + 1);
        arrays.push((cell, record, cell, "{1;2;3}*1".to_string()));
    }
    let arrays: Vec<_> = arrays
        .iter()
        .map(|array| (array.0, array.1.as_str(), array.2, array.3.clone()))
        .collect();
    let mut wb = with_arrays(&wb, &arrays, &metadata);
    wb.calculate_all().unwrap();
    for cell in cells {
        let (second, first) = match cell {
            "E1" => (CellValue::Number(2.0), CellValue::Number(1.0)),
            _ => (CellValue::Empty, value(STORED)),
        };
        assert_eq!(shown(&wb, cell), first, "{cell}");
        assert_eq!(shown(&wb, &cell.replace('1', "2")), second, "{cell}");
    }
}

#[test]
fn metadata_of_another_kind_marks_no_dynamic_array() {
    let foreign = METADATA.replace("XLDAPR", "XLOTHER");
    let inactive = METADATA.replace("fDynamic=\"1\"", "fDynamic=\"0\"");
    for metadata in [
        foreign.as_str(),
        inactive.as_str(),
        "",
        "<metadata",
        "<a><b></a>",
    ] {
        let mut wb = Workbook::new();
        wb.set_sheet_name("Sheet1", "D").unwrap();
        for cell in ["A1", "C1"] {
            wb.set_cell_value("D", cell, value(STORED)).unwrap();
        }
        wb.set_cell_value("D", "A2", 9.0).unwrap();
        let arrays = [
            ("A1", " cm=\"1\"", "A1:A2", "{1;2;3}*1".to_string()),
            ("C1", " cm=\"1\"", "C1", "{1;2;3}*1".to_string()),
        ];
        let mut wb = with_arrays(&wb, &arrays, metadata);
        wb.calculate_all().unwrap();
        assert_eq!(
            column(&wb, "A", 3),
            [value(STORED), value("9")]
                .map(|value| match value {
                    CellValue::Number(number) => Some(number),
                    _ => None,
                })
                .into_iter()
                .chain([None])
                .collect::<Vec<_>>(),
            "{metadata}"
        );
        assert_eq!(shown(&wb, "C1"), value(STORED), "{metadata}");
        let result = wb.set_cell_value("D", "A2", 1.0);
        assert!(
            matches!(result, Err(Error::InvalidArgument(_))),
            "{result:?}"
        );
    }
}

#[test]
fn a_formula_that_cannot_be_calculated_keeps_every_cell() {
    let mut wb = workbook(
        "Y | A1 | A1:A3 | _xlfn.WEBSERVICE(\"x\")*{1;2;3;4}
         D | A2 | 7
         D | A3 | 8
         D | B1 | =SUM(A2:A3)",
    );
    wb.calculate_all().unwrap();
    assert_eq!(
        column(&wb, "A", 4),
        [Some(987654.0), Some(7.0), Some(8.0), None]
    );
    assert_eq!(shown(&wb, "B1"), CellValue::Number(15.0));
}

#[test]
fn ranges_that_excel_does_not_open_keep_their_values() {
    for range in [
        "A1:A3",
        "$A$1:$A$3",
        "A2:A3",
        "A1:XFD1048576",
        "A1:ZZZZ9",
        "",
        ":",
    ] {
        let mut wb = workbook(&format!(
            "Y | A1 | {range} | {{1;2;3;4}}*1
             L | A3 | A3:B3 | {{1,2}}*1
             D | C1 | =1+1"
        ));
        wb.calculate_all().unwrap();
        assert_eq!(shown(&wb, "C1"), CellValue::Number(2.0), "{range}");
        assert_eq!(shown(&wb, "A1"), value(STORED), "{range}");
    }
}

#[test]
fn evaluate_formula_reads_the_current_size() {
    let mut wb = workbook(
        "D | C1 | 3
         Y | A1 | A1:A3 | _xlfn.SEQUENCE(C1)
         D | A2 | 2
         D | A3 | 3",
    );
    let eval = |wb: &Workbook, formula: &str| wb.evaluate_formula("D", formula).unwrap();
    for size in [3, 6, 2] {
        wb.set_cell_value("D", "C1", f64::from(size)).unwrap();
        let sum = CellValue::Number(f64::from(size * (size + 1) / 2));
        for formula in [
            "SUM(A:A)",
            "SUM(A1:A9)",
            "SUM(A1:B70000)",
            "SUMPRODUCT(A1:A9000*1)",
            "SUM(INDIRECT(\"A1:A9000\"))",
        ] {
            assert_eq!(eval(&wb, formula), sum, "{formula} {size}");
        }
    }
    // Nothing was written.
    assert_eq!(range(&wb, "A1").as_deref(), Some("A1:A3"));
}

#[test]
fn new_cells_are_charged_and_an_error_changes_nothing() {
    let mut wb = workbook("Y | A1 | A1 | _xlfn.SEQUENCE(1000,100)");
    let before = sheet_xml(&wb, "D");
    let limits = FormulaLimits {
        operation_output_bytes: 4_000_000,
        ..wb.default_formula_limits()
    };
    let result = wb.calculate_all_with_limits(limits);
    assert!(
        matches!(result, Err(Error::ResourceLimitExceeded(_))),
        "{result:?}"
    );
    assert_eq!(sheet_xml(&wb, "D"), before);
}

#[test]
fn many_arrays_in_a_column_take_time_in_proportion() {
    let time = |count: u32| {
        let rows: Vec<String> = (0..count)
            .map(|index| {
                let cell = format!("A{}", 1 + 5 * index);
                format!("Y | {cell} | {cell} | _xlfn.SEQUENCE(4)")
            })
            .collect();
        let mut wb = workbook(&rows.join("\n"));
        let start = Instant::now();
        wb.calculate_all().unwrap();
        assert_eq!(column(&wb, "A", 9)[5..], numbers(&[1, 2, 3, 4]));
        start.elapsed()
    };
    let (few, many) = (time(300), time(3_000));
    let bound = few.max(Duration::from_millis(5)) * 60;
    assert!(many < bound, "{few:?} for 300 arrays, {many:?} for 3000");
}
