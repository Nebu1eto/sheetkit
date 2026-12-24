//! Dynamic arrays of hostile and unusual files, and the cost of many of them.

mod support;

use std::collections::BTreeMap;
use std::time::Instant;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::utils::cell_ref::{cell_name_to_coordinates, coordinates_to_cell_name};
use sheetkit_core::workbook::{OpenOptions, ReadMode, Workbook};

use support::package::{part_text, with_parts};

/// The cell metadata that Excel stores for dynamic arrays, without the attributes that
/// SheetKit does not read.
const METADATA: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
    r#"<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
    r#"xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">"#,
    r#"<metadataTypes count="1"><metadataType name="XLDAPR" cellMeta="1"/></metadataTypes>"#,
    r#"<futureMetadata name="XLDAPR" count="1"><bk><extLst>"#,
    r#"<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">"#,
    r#"<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>"#,
    r#"</futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>"#,
    r#"</metadata>"#
);

/// The XML of a cell. `text` is a number, a text behind an apostrophe, an ordinary formula
/// behind `=`, or a range and an array formula: a dynamic array behind `~`, and one that
/// was entered with Ctrl+Shift+Enter behind `^`.
fn cell_xml(cell: &str, text: &str) -> String {
    let escaped = |text: &str| text.replace('&', "&amp;").replace('<', "&lt;");
    let array = |text: &str, record: &str| {
        let (range, formula) = text.split_once('=').unwrap();
        let formula = escaped(formula);
        format!("<c r=\"{cell}\"{record}><f t=\"array\" ref=\"{range}\">{formula}</f><v>7</v></c>")
    };
    match text.split_at(1) {
        ("=", formula) => format!("<c r=\"{cell}\"><f>{}</f></c>", escaped(formula)),
        ("~", rest) => array(rest, " cm=\"1\""),
        ("^", rest) => array(rest, ""),
        ("'", rest) => format!("<c r=\"{cell}\" t=\"str\"><v>{}</v></c>", escaped(rest)),
        _ => format!("<c r=\"{cell}\"><v>{text}</v></c>"),
    }
}

/// A file with the cells of each sheet, which are called D, E, F, and so on.
fn file<C: AsRef<str>, T: AsRef<str>>(sheets: &[Vec<(C, T)>]) -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.set_sheet_name("Sheet1", "D").unwrap();
    for name in ('E'..='Z').take(sheets.len() - 1) {
        workbook.new_sheet(&name.to_string()).unwrap();
    }
    let bytes = workbook.save_to_buffer().unwrap();
    let rels = "xl/_rels/workbook.xml.rels";
    let types = "[Content_Types].xml";
    let relationship = r#"<Relationship Id="rIdMetadata" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>"#;
    let content_type = r#"<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>"#;
    let relationships = part_text(&bytes, rels).replace("</Relationships>", relationship);
    let content_types = part_text(&bytes, types).replace("</Types>", content_type);
    let mut parts = vec![
        ("xl/metadata.xml".to_string(), METADATA.to_string()),
        (rels.to_string(), relationships),
        (types.to_string(), content_types),
    ];
    for (index, cells) in sheets.iter().enumerate() {
        let mut rows: BTreeMap<u32, BTreeMap<u32, String>> = BTreeMap::new();
        for (cell, text) in cells {
            let (cell, text) = (cell.as_ref(), text.as_ref());
            let (col, row) = cell_name_to_coordinates(cell).unwrap();
            rows.entry(row)
                .or_default()
                .insert(col, cell_xml(cell, text));
        }
        let mut data = String::from("<sheetData>");
        for (row, cells) in rows {
            data += &format!("<row r=\"{row}\">");
            cells.values().for_each(|cell| data += cell);
            data += "</row>";
        }
        data += "</sheetData>";
        let part = format!("xl/worksheets/sheet{}.xml", index + 1);
        let xml = part_text(&bytes, &part);
        assert!(
            xml.contains("<sheetData/>") || xml.contains("<sheetData></sheetData>"),
            "{xml}"
        );
        let xml = xml.replace("<sheetData></sheetData>", "<sheetData/>");
        parts.push((part, xml.replace("<sheetData/>", &data)));
    }
    let parts: Vec<_> = parts
        .iter()
        .map(|(part, text)| (part.as_str(), text.clone()))
        .collect();
    with_parts(&bytes, &parts)
}

/// The workbook with `cells` on the sheet D.
fn book(cells: &[(&str, &str)]) -> Workbook {
    Workbook::open_from_buffer(&file(&[cells.to_vec()])).unwrap()
}

fn shown(workbook: &Workbook, cell: &str) -> CellValue {
    match workbook.get_cell_value("D", cell).unwrap() {
        CellValue::Formula { result, .. } => result.map_or(CellValue::Empty, |value| *value),
        value => value,
    }
}

fn xml(workbook: &Workbook) -> String {
    part_text(
        &workbook.save_to_buffer().unwrap(),
        "xl/worksheets/sheet1.xml",
    )
}

fn name(col: u32, row: u32) -> String {
    coordinates_to_cell_name(col, row).unwrap()
}

/// A workbook with the cells that the readers below need, a dynamic array in H1 whose
/// cells the file does not have yet, and `formula` in `place`.
fn beside_growing_array(place: &str, formula: &str) -> Workbook {
    let formula = format!("={formula}");
    let mut cells = vec![
        ("B1", "1"),
        ("B2", "2"),
        ("B3", "3"),
        ("B4", "4"),
        ("C1", "3"),
        ("C2", "5"),
    ];
    cells.extend([("H1", "~H1=_xlfn.SEQUENCE(5,3)"), (place, formula.as_str())]);
    let bytes = file(&[cells, vec![("H3", "100")]]);
    let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
    for (name, text) in [("Rng", "D!$H$1:$H$9"), ("Moved", "OFFSET(D!$H$1,D!$C$1,0)")] {
        workbook.set_defined_name(name, text, None, None).unwrap();
    }
    workbook
}

/// Some functions find the cells that they read only when they are calculated. One
/// calculation is enough for them too when an array grows into these cells.
#[test]
fn every_reader_sees_the_cells_that_an_array_has_grown_into() {
    for formula in [
        "OFFSET(H1,C1,0)",
        "offset(h1,c1,0)",
        "SUM(OFFSET(H1,0,0,C2,1))",
        "SUM(OFFSET(INDEX(H1:H9,C1),1,0))",
        "Moved",
        "SUM(Moved)",
        "N(OFFSET(H1,C1,0))",
        "SUBTOTAL(9,OFFSET(H1,C1,0))",
        "_xlfn.LET(_xlpm.x,OFFSET(H1,C1,0),_xlpm.x+1)",
        "INDIRECT(\"H4\")",
        "SUM(INDIRECT(\"H\"&C1&\":H9\"))",
        "SUM(INDIRECT(\"H1#\"))",
        "SUM(H1:INDEX(H1:H9,C2))",
        "SUM(H1:INDEX(H1:H9,C2) H3:I4)",
        "SUM(CHOOSE(1,H2):H4)",
        "SUM(IF(C1=3,H2):I9)",
        "COUNT(CHOOSE(1,G2):CHOOSE(1,I9))",
        "COUNT(IF(C1=3,G2:G3):IF(C1=3,I9:I9))",
        "SUMIF(CHOOSE(1,N1:O5),\"\",G3)",
        "AVERAGEIF(OFFSET(N1,0,0,5,2),\"\",G3)",
        "SUMIF(INDEX(N1:O5,C9,C9),\"\",G3)",
        "LOOKUP(2,CHOOSE(1,B1:B4),G2)",
        "LOOKUP(2,B1:B4,G2)",
        "SUMIF(N1:O5,\"\",G3)",
        "SUM(D:E!H2:H9)",
        "SUM(Rng)",
        "SUM(H:H)",
        "SUBTOTAL(9,H2:H9)",
        "SUM(_xlfn.ANCHORARRAY(H1))",
        "ROWS(_xlfn.ANCHORARRAY(H1))",
        "_xlfn.XLOOKUP(4,H1:H9,H1:H9)",
        "CELL(\"contents\",H4)",
    ] {
        for place in ["A1", "Z30"] {
            let mut wb = beside_growing_array(place, formula);
            wb.calculate_all().unwrap();
            let (first, calculated) = (shown(&wb, place), xml(&wb));
            let evaluated = wb.evaluate_formula("D", formula).unwrap();
            assert_eq!(evaluated, first, "{formula} {place}");
            wb.calculate_all().unwrap();
            assert_eq!(shown(&wb, place), first, "{formula} {place}");
            assert_eq!(xml(&wb), calculated, "{formula} {place}");
        }
    }
}

/// Each array of the chain grows only after the one before it, and the size of the last
/// one changes every time.
#[test]
fn an_array_that_follows_a_chain_of_others_gets_its_final_size() {
    for count in [2_u32, 5, 9, 12] {
        let place = |index: u32, row: u32| name(3 + 3 * index, row);
        let mut cells: Vec<(String, String)> = Vec::new();
        for index in 1..=count {
            let size = if index == count {
                "4".to_string()
            } else {
                place(index + 1, 4)
            };
            let cell = place(index, 1);
            cells.push((cell.clone(), format!("~{cell}=_xlfn.SEQUENCE({size})")));
        }
        let last = place(count, 4);
        cells.push((
            "A1".to_string(),
            format!("~A1=_xlfn.SEQUENCE(1+COUNT(C4:{last}))"),
        ));
        let mut wb = Workbook::open_from_buffer(&file(&[cells])).unwrap();
        wb.calculate_all().unwrap();
        let end = CellValue::Number(f64::from(count + 1));
        assert_eq!(shown(&wb, &format!("A{}", count + 1)), end, "{count}");
        assert_eq!(
            shown(&wb, &format!("A{}", count + 2)),
            CellValue::Empty,
            "{count}"
        );
    }
}

/// A result over the limit of an array ends the calculation, also when the array holds
/// its rows only once.
#[test]
fn a_result_over_the_limit_is_an_error_that_changes_nothing() {
    for formula in ["A:D", "A:D*1", "_xlfn.SEQUENCE(1048576,3)"] {
        let array = format!("~F1={formula}");
        let mut wb = book(&[
            ("A1", "5"),
            ("F1", &array),
            ("K1", "~K1=_xlfn.SEQUENCE(3)"),
            ("K9", "=SUM(K1:K8)"),
        ]);
        let before = xml(&wb);
        let result = wb.calculate_all();
        assert!(
            matches!(result, Err(Error::ResourceLimitExceeded(_))),
            "{formula}: {result:?}"
        );
        assert_eq!(xml(&wb), before, "{formula}");
        wb.set_cell_value("D", "F1", 1.0).unwrap();
        wb.calculate_all().unwrap();
        assert_eq!(shown(&wb, "K9"), CellValue::Number(6.0), "{formula}");
    }
}

/// Excel opens no file with some of these ranges. The other formulas are calculated, and
/// a second calculation changes nothing.
#[test]
fn hostile_ranges_keep_the_workbook_whole() {
    let cases: [&[(&str, &str)]; 12] = [
        &[("F2", "~F2=A:A")],
        &[("F2", "~F2=1:1")],
        &[("XFD1048576", "~XFD1048576=_xlfn.SEQUENCE(2,2)")],
        &[("XFC1048575", "~XFC1048575=_xlfn.SEQUENCE(2,2)")],
        &[("XFD1048576", "~XFD1048576:XFE1048577=_xlfn.SEQUENCE(2)")],
        &[("C3", "~C3:A1=_xlfn.SEQUENCE(2)")],
        &[("A1", "~C3:A1=_xlfn.SEQUENCE(2)")],
        &[
            ("A1", "~A1:A5=_xlfn.SEQUENCE(2)"),
            ("A3", "~A3:B3=_xlfn.SEQUENCE(2)"),
        ],
        &[
            ("A1", "~A1:A5=_xlfn.SEQUENCE(7)"),
            ("A3", "~A3=_xlfn.SEQUENCE(2)"),
        ],
        &[("A1", "~A1:A5=_xlfn.SEQUENCE(2)"), ("A3", "=1+1")],
        &[
            ("A1", "~A1:A5=_xlfn.SEQUENCE(2)"),
            ("A3", "~A3=_xlfn.ANCHORARRAY(A1)"),
        ],
        &[
            ("B1", "~B1=_xlfn.SEQUENCE(3)"),
            ("A2", "~A2=_xlfn.SEQUENCE(1,3)"),
        ],
    ];
    for cells in cases {
        let mut wb = book(&[cells, &[("G9", "=1+1")]].concat());
        wb.calculate_all().unwrap();
        assert_eq!(shown(&wb, "G9"), CellValue::Number(2.0), "{cells:?}");
        let first = xml(&wb);
        wb.calculate_all().unwrap();
        assert_eq!(xml(&wb), first, "{cells:?}");
        Workbook::open_from_buffer(&wb.save_to_buffer().unwrap()).unwrap();
    }
}

/// The other cells of a dynamic array go with the first one. Those of an array formula
/// entered with Ctrl+Shift+Enter keep their values.
#[test]
fn removing_the_first_cell_removes_the_whole_spill() {
    type Edit = fn(&mut Workbook) -> sheetkit_core::error::Result<()>;
    let edits: [(Edit, [&str; 2], bool); 6] = [
        (|wb| wb.remove_row("D", 2), ["C2", "B4"], true),
        (|wb| wb.remove_rows("D", 1, 3), ["B1", "C2"], true),
        (|wb| wb.remove_col("D", "B"), ["B2", "B5"], true),
        (|wb| wb.remove_rows("D", 3, 1), ["B2", "C4"], false),
        (|wb| wb.remove_col("D", "C"), ["B2", "B5"], false),
        (|wb| wb.remove_rows("D", 7, 1), ["B2", "C5"], false),
    ];
    for (index, (edit, cells, is_gone)) in edits.into_iter().enumerate() {
        for kind in ['~', '^'] {
            let array = format!("{kind}B2:C5=_xlfn.SEQUENCE(4,2)");
            let mut wb = book(&[("A1", "1"), ("B2", &array), ("E9", "=COUNT(B1:C8)")]);
            wb.calculate_all().unwrap();
            edit(&mut wb).unwrap();
            for cell in cells {
                let is_blank = shown(&wb, cell) == CellValue::Empty;
                assert_eq!(is_blank, is_gone && kind == '~', "{index} {kind} {cell}");
            }
            wb.calculate_all().unwrap();
            let is_blank = shown(&wb, cells[1]) == CellValue::Empty;
            assert_eq!(is_blank, is_gone && kind == '~', "{index} {kind}");
        }
    }
}

/// Every way to open a file knows its dynamic arrays.
#[test]
fn partial_opens_spill_and_block_like_complete_ones() {
    let cells = vec![
        ("A1", "~A1:A3=_xlfn.SEQUENCE(C1)"),
        ("A2", "2"),
        ("A3", "3"),
        ("C1", "6"),
        ("C9", "=SUM(A1:A8)"),
        ("E1", "~E1=_xlfn.SEQUENCE(9)"),
        ("E7", "70"),
    ];
    let bytes = file(&[cells.clone(), cells]);
    let options = [
        OpenOptions::new(),
        OpenOptions::new().read_mode(ReadMode::Eager),
        OpenOptions::new().read_mode(ReadMode::Stream),
        OpenOptions::new().sheet_rows(2),
        OpenOptions::new().sheets(vec!["E".to_string()]),
    ];
    let blocked = CellValue::Error("#VALUE!".to_string());
    for (index, options) in options.iter().enumerate() {
        let open = || Workbook::open_from_buffer_with_options(&bytes, options).unwrap();
        let mut wb = open();
        wb.calculate_all().unwrap();
        for (cell, value) in [("A6", 6.0), ("C9", 21.0), ("E7", 70.0)] {
            assert_eq!(shown(&wb, cell), CellValue::Number(value), "{index} {cell}");
        }
        assert_eq!(shown(&wb, "E1"), blocked, "{index}");
        let mut wb = open();
        wb.set_cell_value("D", "A2", 5.0).unwrap();
        assert_eq!(shown(&wb, "A1"), blocked, "{index}");
        assert_eq!(shown(&wb, "A3"), CellValue::Empty, "{index}");
    }
}

fn milliseconds(run: impl FnOnce()) -> f64 {
    let start = Instant::now();
    run();
    start.elapsed().as_secs_f64() * 1e3
}

/// `count` dynamic arrays of three cells below each other, all of them stored.
fn stored_spills(count: u32) -> Vec<(String, String)> {
    let cells = (0..count).flat_map(|index| {
        let row = 1 + 5 * index;
        let first = name(1, row);
        let array = format!("~{first}:A{}=_xlfn.SEQUENCE(3)", row + 2);
        [
            (first, array),
            (name(1, row + 1), "2".into()),
            (name(1, row + 2), "3".into()),
        ]
    });
    cells.collect()
}

/// A write does not look through the whole sheet. The bound leaves room for a busy machine:
/// 16 times as many writes took over 200 times as long when each one did.
#[test]
fn writes_into_many_spills_take_time_in_proportion() {
    let time = |count: u32| {
        let mut wb = Workbook::open_from_buffer(&file(&[stored_spills(count)])).unwrap();
        let elapsed = milliseconds(|| {
            for index in 0..count {
                wb.set_cell_value("D", &name(1, 2 + 5 * index), 9.0)
                    .unwrap();
            }
        });
        assert_eq!(shown(&wb, "A1"), CellValue::Error("#VALUE!".to_string()));
        assert_eq!(shown(&wb, "A3"), CellValue::Empty);
        elapsed
    };
    let (few, many) = (time(250).max(1.0), time(4_000));
    assert!(
        many < 100.0 * few,
        "{few} ms for 250 writes, {many} ms for 4000"
    );
}

/// A workbook with `count` tables of two columns below each other, as a file has them.
fn with_tables(count: u32) -> Workbook {
    let mut wb = Workbook::new();
    wb.set_sheet_name("Sheet1", "D").unwrap();
    for index in 0..count {
        let row = 1 + 3 * index;
        let columns = ["X", "Y"].map(|name| TableColumn {
            name: name.into(),
            totals_row_function: None,
            totals_row_label: None,
        });
        let config = TableConfig {
            name: format!("Part{index}"),
            display_name: format!("Part{index}"),
            range: format!("A{row}:B{}", row + 1),
            columns: columns.into(),
            ..TableConfig::default()
        };
        wb.add_table("D", &config).unwrap();
    }
    Workbook::open_from_buffer(&wb.save_to_buffer().unwrap()).unwrap()
}

/// The tables of a file are parsed for the first formula that needs the name of one only.
#[test]
fn formulas_in_many_tables_do_not_parse_all_tables_each_time() {
    let mut wb = with_tables(200);
    let table = |wb: &Workbook| {
        let bytes = wb.save_to_buffer().unwrap();
        part_text(&bytes, "xl/tables/table5.xml")
    };
    let stored = table(&wb);
    let mut write = |index: u32| {
        let cell = name(2, 2 + 3 * index);
        let elapsed = milliseconds(|| wb.set_cell_formula("D", &cell, "[@X]*2").unwrap());
        let expected = format!("Part{index}[[#This Row],[X]]*2");
        match wb.get_cell_value("D", &cell).unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, expected),
            other => panic!("{other:?}"),
        }
        elapsed
    };
    let first = write(0);
    let others: f64 = (1..200).map(&mut write).sum();
    // Before, each of them took as long as the first one.
    assert!(
        others < 60.0 * first,
        "{first} ms for the first, {others} ms for 199 others"
    );
    assert_eq!(table(&wb), stored);
}

/// Random edits of a sheet with dynamic arrays. A workbook that goes on and one that is
/// saved and opened after every step show the same, so that nothing which a workbook
/// remembers about its arrays is out of date.
#[test]
fn random_edits_give_the_same_after_every_save() {
    let mut state = 7_u64;
    let mut random = move |below: u32| {
        state = state
            .wrapping_mul(6_364_136_223_846_793_005)
            .wrapping_add(1);
        (state >> 33) as u32 % below
    };
    let reopened =
        |wb: &Workbook| Workbook::open_from_buffer(&wb.save_to_buffer().unwrap()).unwrap();
    for round in 0..40 {
        let mut wb = book(&[
            ("A1", "~A1=_xlfn.SEQUENCE(H1)"),
            ("C1", "~C1=_xlfn.SEQUENCE(H2,2)"),
            ("A8", "~A8=_xlfn.SEQUENCE(1,H1)"),
            ("E3", "~E3=TRANSPOSE(A1:A4)"),
            ("F9", "^F9:F11=_xlfn.SEQUENCE(3)"),
            ("H1", "3"),
            ("H2", "4"),
            ("I1", "=SUM(A1:F12)"),
            ("I2", "=COUNT(OFFSET(A1,0,0,H1,H2))"),
            ("I3", "=SUM(_xlfn.ANCHORARRAY(C1))"),
        ]);
        let mut saved = reopened(&wb);
        let mut steps = Vec::new();
        for _ in 0..25 {
            let cell = name(1 + random(7), 1 + random(12));
            let other = name(1 + random(7), 1 + random(12));
            let (kind, line, number) = (random(14), 1 + random(10), f64::from(1 + random(5)));
            let step = |wb: &mut Workbook| match kind {
                0 | 1 => wb.set_cell_value("D", &cell, number),
                2 | 3 => wb.set_cell_value("D", &cell, CellValue::Empty),
                4 => wb.set_cell_values(
                    "D",
                    vec![
                        (cell.clone(), number.into()),
                        (other.clone(), CellValue::Empty),
                    ],
                ),
                5 => wb.set_cell_formula("D", &cell, "H1+H2"),
                6 => wb.insert_rows("D", line, 1),
                7 => wb.remove_rows("D", line, 1),
                8 => wb.insert_cols("D", &cell[..1], 1),
                9 => wb.remove_col("D", &cell[..1]),
                10 => wb.duplicate_row("D", line),
                11 => wb.set_cell_value("D", if line % 2 == 0 { "H1" } else { "H2" }, number),
                _ => wb.calculate_all(),
            };
            steps.push(format!("{kind} {cell} {other} {line} {number}"));
            let (result, expected) = (step(&mut wb), step(&mut saved));
            assert_eq!(
                format!("{result:?}"),
                format!("{expected:?}"),
                "{round}: {steps:?}"
            );
            assert_eq!(xml(&wb), xml(&saved), "{round}: {steps:?}");
            saved = reopened(&saved);
            if kind > 11 && result.is_ok() {
                let calculated = xml(&wb);
                wb.calculate_all().unwrap();
                assert_eq!(xml(&wb), calculated, "{round}: {steps:?}");
            }
        }
    }
}

/// Dynamic arrays that need each other one by one end with a result or an error.
#[test]
fn long_chains_of_arrays_do_not_exhaust_the_stack() {
    for formula in [
        "INDIRECT(\"A{}\")*{1,2}",
        "A{}*{1,2}",
        "OFFSET($A$1,{}-1,0)*{1,2}",
        "SUM(A{}:$A$4000)*{1,2}",
    ] {
        let cells: Vec<(String, String)> = (1..4_000)
            .map(|row| {
                (
                    name(1, row),
                    format!("~A{row}={}", formula.replace("{}", &(row + 1).to_string())),
                )
            })
            .chain([("A4000".to_string(), "1".to_string())])
            .collect();
        let mut wb = Workbook::open_from_buffer(&file(&[cells])).unwrap();
        let evaluated = wb.evaluate_formula("D", "A1");
        let result = wb.calculate_all();
        // The limit on nesting ends the first one, or both give the same.
        if let (Ok(evaluated), Ok(())) = (evaluated, result) {
            assert_eq!(shown(&wb, "A1"), evaluated, "{formula}");
        }
    }
}

/// `evaluate_formula_array` gives the cells that a dynamic array with the formula fills.
#[test]
fn an_array_fills_the_cells_that_its_evaluation_gives() {
    let formulas = [
        "A1:A5",
        "A1:A5*2",
        "-A1:B5",
        "SUM(A1:A5)",
        "VLOOKUP(A1:A3,A1:C5,2,FALSE)",
        "INDEX(A1:C5,{1;2},2)",
        "INDEX(A1:C5,0,2)",
        "INDEX(A1:C5,2,0)",
        "_xlfn.TAKE(A1:C5,2)",
        "_xlfn.DROP(A1:C5,2,1)",
        "_xlfn.UNIQUE(C1:C5)",
        "_xlfn._xlws.SORT(C1:C5,1,-1)",
        "_xlfn._xlws.FILTER(A1:C5,A1:A5>2)",
        "_xlfn._xlws.FILTER(A1:C5,A1:A5>9,\"none\")",
        "IF(A1:A5>2,B1:B5,\"\")",
        "IF(TRUE,A1:A5)",
        "IF({1,0},A1:A5,C1:C5)",
        "CHOOSE({1,2},A1:A5,C1:C5)",
        "OFFSET(A1,1,0,3,2)",
        "INDIRECT(\"A1:B3\")",
        "_xlfn.SINGLE(A1:A5)",
        "_xlfn.ANCHORARRAY(P1)",
        "_xlfn.ANCHORARRAY(P1)*2",
        "TRANSPOSE(A1:C5)",
        "MMULT(A1:C3,A1:C3)",
        "ROW(A1:A5)",
        "ROW()",
        "ROW(1:4)",
        "_xlfn.LET(_xlpm.x,A1:A5,_xlpm.x*_xlpm.x)",
        "_xlfn.MAP(A1:A5,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1))",
        "_xlfn.BYROW(A1:C5,_xlfn.LAMBDA(_xlpm.r,SUM(_xlpm.r)))",
        "_xlfn.XLOOKUP(2,A1:A5,A1:C5)",
        "_xlfn.XLOOKUP(A1:A2,A1:A5,A1:C5)",
        "_xlfn.IFS(TRUE,A1:A5)",
        "_xlfn.SWITCH(1,1,A1:A5)",
        "_xlfn.VSTACK(A1:B2,C1:C3)",
        "_xlfn.SEQUENCE(2,3,5)",
        "_xlfn.TEXTSPLIT(\"a,b;c\",\",\",\";\")",
        "FREQUENCY(A1:A5,{2;3})",
        "LINEST(A1:A5,C1:C5)",
        "MODE.MULT(C1:C5)",
        "A1:A5&\"x\"",
        "A1:A5=C1:C5",
        "{1,2;3,4}",
        "{1,2}+{1;2}",
        "{1,2,3}+{1,2}",
        "A9:A10",
        "A1:A5 A2:C3",
        "(A1:A2,C1:C2)",
        "D!A1:A3",
        "D:E!A1",
        "SUM(D:E!A1:A2)",
        "Rng",
        "Rng*2",
        "Whole",
        "SUM(Whole)",
        "1/0",
        "NA()",
        "\"\"",
        "A9",
        "A1",
        "LEN(A1:A3)",
        "T(A1:A3)",
        "N(A1:A3)",
        "COUNTIF(C1:C5,C1:C5)",
        "SUMIF(C1:C5,C1:C5,A1:A5)",
        "MATCH(C1:C5,C1:C5,0)",
        "LOOKUP(A1:A3,A1:A5,C1:C5)",
        "IFERROR(1/A1:A5,0)",
        "SUBTOTAL(9,OFFSET(A1,{0;1},0))",
        "_xlfn.TOCOL(A1:C2)",
        "HYPERLINK(\"a\",A1:A2)",
        "MUNIT(2)",
        "_xlfn.MUNIT(2)",
        "MINVERSE({1,2;3,4})",
        "TREND(A1:A5)",
        "_xlfn.EXPAND(A1:A2,3,2,0)",
        "_xlfn.CHOOSECOLS(A1:C5,3,1)",
        "AND(A1:A5)",
    ];
    for formula in formulas {
        let array = format!("~R1={formula}");
        let mut cells: Vec<(String, String)> = vec![
            ("P1".into(), "~P1:P3=_xlfn.SEQUENCE(4)".into()),
            ("P2".into(), "2".into()),
            ("P3".into(), "3".into()),
            ("R1".into(), array),
        ];
        for (row, last) in (1..6).zip([2, 1, 2, 4, 1]) {
            cells.extend([
                (name(1, row), row.to_string()),
                (name(2, row), (10 * row).to_string()),
                (name(3, row), last.to_string()),
            ]);
        }
        let mut wb =
            Workbook::open_from_buffer(&file(&[cells, vec![("A1".into(), "100".into())]])).unwrap();
        wb.set_defined_name("Rng", "D!$A$1:$A$3", None, None)
            .unwrap();
        wb.set_defined_name("Whole", "D!$P$1#", None, None).unwrap();
        let evaluated = wb.evaluate_formula_array("D", formula);
        wb.calculate_all().unwrap();
        let xml = xml(&wb);
        let start = xml.find("<c r=\"R1\"").unwrap();
        let reference = xml[start..]
            .split(" ref=\"")
            .nth(1)
            .unwrap()
            .split('"')
            .next()
            .unwrap()
            .to_string();
        let (rows, columns) = match reference.split_once(':') {
            None => (1, 1),
            Some((_, last)) => {
                let (col, row) = cell_name_to_coordinates(last).unwrap();
                (row, col - 17)
            }
        };
        let blank = |value: CellValue| {
            if value == CellValue::Empty {
                CellValue::Number(0.0)
            } else {
                value
            }
        };
        let filled: Vec<Vec<CellValue>> = (1..=rows)
            .map(|row| {
                (18..18 + columns)
                    .map(|col| blank(shown(&wb, &name(col, row))))
                    .collect()
            })
            .collect();
        let evaluated = evaluated.map(|rows| {
            rows.into_iter()
                .map(|row| row.into_iter().map(blank).collect::<Vec<_>>())
                .collect::<Vec<_>>()
        });
        assert_eq!(evaluated.unwrap(), filled, "{formula} {reference}");
    }
}

/// Every array of a file is compared with the rows it covers, also when it keeps its
/// stored result, and these rows count.
#[test]
fn rows_under_many_kept_arrays_count() {
    const ARRAYS: u32 = 300;
    const ROWS: u32 = 5_000;
    let mut cells: Vec<(String, String)> = (1..=ARRAYS)
        .map(|col| {
            let first = name(col, 1);
            let range = format!("{first}:{}", name(col, ROWS));
            (first, format!("^{range}=WEBSERVICE(\"x\")"))
        })
        .collect();
    cells.extend((2..=ROWS).map(|row| (format!("XFD{row}"), "1".to_string())));
    let bytes = file(&[cells]);
    let calculate = |operation_evaluation_steps: u64| {
        let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
        let result = workbook.calculate_all_with_limits(FormulaLimits {
            operation_evaluation_steps,
            ..FormulaLimits::secure_default()
        });
        (result, shown(&workbook, "A1"))
    };
    let (result, value) = calculate(1 << 30);
    result.unwrap();
    assert_eq!(value, CellValue::Number(7.0));
    let (result, value) = calculate(100_000);
    assert!(
        matches!(result, Err(Error::ResourceLimitExceeded(_))),
        "{result:?}"
    );
    assert_eq!(value, CellValue::Number(7.0));
}
