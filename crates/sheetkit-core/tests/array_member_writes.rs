//! Writes into the cells of array formulas over several cells. Excel refuses to change
//! a part of such a range, and so does SheetKit; the first cell can be replaced.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::raw_transfer_write::cells_to_raw_buffer;
use sheetkit_core::rich_text::RichTextRun;
use sheetkit_core::style::Style;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::workbook::{OpenOptions, Workbook};

use support::package::{part_text, with_part};

const SHEET: &str = "Sheet1";

/// Rows 1 to 6 of a sheet: an array formula in A1:A3, a dynamic array in C1:D2, one over
/// a row in C4:E4, and numbers in B1, A5, and E1.
const ROWS: &str = concat!(
    r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">{10;20;30}</f><v>10</v></c>"#,
    r#"<c r="B1"><v>5</v></c>"#,
    r#"<c r="C1" cm="1"><f t="array" ref="C1:D2">{1,2;3,4}</f><v>1</v></c>"#,
    r#"<c r="D1"><v>2</v></c><c r="E1"><v>7</v></c></row>"#,
    r#"<row r="2"><c r="A2"><v>20</v></c><c r="C2"><v>3</v></c><c r="D2"><v>4</v></c></row>"#,
    r#"<row r="3"><c r="A3"><v>30</v></c></row>"#,
    r#"<row r="4"><c r="C4"><f t="array" ref="C4:E4">{6,7,8}</f><v>6</v></c>"#,
    r#"<c r="D4"><v>7</v></c><c r="E4"><v>8</v></c></row>"#,
    r#"<row r="5"><c r="A5"><v>50</v></c></row>"#,
);

fn package(rows: &str) -> Vec<u8> {
    let bytes = Workbook::new().save_to_buffer().unwrap();
    let part = "xl/worksheets/sheet1.xml";
    let xml = part_text(&bytes, part);
    let data = format!("<sheetData>{rows}</sheetData>");
    let patched = xml
        .replace("<sheetData></sheetData>", &data)
        .replace("<sheetData/>", &data);
    assert_ne!(patched, xml, "the new sheet has no empty sheetData");
    with_part(&bytes, part, patched)
}

fn workbook() -> Workbook {
    Workbook::open_from_buffer(&package(ROWS)).unwrap()
}

fn message(cell: &str, range: &str) -> String {
    let first = range.split(':').next().unwrap();
    format!(
        "invalid argument: cell {cell} is part of the array formula in {range}; \
         change {first}, or write the whole range"
    )
}

/// The values of the cells A1:F8.
fn values(workbook: &Workbook, sheet: &str) -> Vec<CellValue> {
    let cells =
        (1..=8).flat_map(|row| ["A", "B", "C", "D", "E", "F"].map(|col| format!("{col}{row}")));
    cells
        .map(|cell| workbook.get_cell_value(sheet, &cell).unwrap())
        .collect()
}

fn number(workbook: &Workbook, cell: &str) -> Option<f64> {
    match workbook.get_cell_value(SHEET, cell).unwrap() {
        CellValue::Number(value) => Some(value),
        CellValue::Formula { result, .. } => match result.as_deref() {
            Some(CellValue::Number(value)) => Some(*value),
            other => panic!("{cell} has the result {other:?}"),
        },
        CellValue::Empty => None,
        other => panic!("{cell} is {other:?}"),
    }
}

/// The numbers in the rows 1 to `count` of the column A.
fn column_a(workbook: &Workbook, count: u32) -> Vec<Option<f64>> {
    (1..=count)
        .map(|row| number(workbook, &format!("A{row}")))
        .collect()
}

fn formula(text: &str) -> CellValue {
    CellValue::Formula {
        expr: text.to_string(),
        result: None,
    }
}

/// Runs `write`, which must fail with the error for `cell` in `range` and change nothing.
#[track_caller]
fn refuses(
    cell: &str,
    range: &str,
    write: impl FnOnce(&mut Workbook) -> sheetkit_core::error::Result<()>,
) {
    let mut workbook = workbook();
    let before = (values(&workbook, SHEET), workbook.save_to_buffer().unwrap());
    let error = write(&mut workbook).unwrap_err();
    assert_eq!(error.to_string(), message(cell, range));
    assert_eq!(values(&workbook, SHEET), before.0);
    let part = "xl/worksheets/sheet1.xml";
    let after = workbook.save_to_buffer().unwrap();
    assert_eq!(part_text(&after, part), part_text(&before.1, part));
    assert_eq!(
        part_text(&after, "xl/styles.xml"),
        part_text(&before.1, "xl/styles.xml")
    );
}

#[test]
fn a_write_into_a_member_cell_is_refused() {
    let values = [
        CellValue::Number(99.0),
        CellValue::String("text".to_string()),
        CellValue::Date(45_000.0),
        CellValue::Bool(true),
        CellValue::Error("#N/A".to_string()),
        formula("1+1"),
        CellValue::Empty,
    ];
    for value in values {
        for (cell, range) in [
            ("A2", "A1:A3"),
            ("A3", "A1:A3"),
            ("D1", "C1:D2"),
            ("C2", "C1:D2"),
            ("E4", "C4:E4"),
        ] {
            let value = value.clone();
            refuses(cell, range, |workbook| {
                workbook.set_cell_value(SHEET, cell, value)
            });
        }
    }
    refuses("A2", "A1:A3", |workbook| {
        workbook.set_cell_formula(SHEET, "A2", "B1*2")
    });
    refuses("A2", "A1:A3", |workbook| {
        let run = RichTextRun {
            text: "rich".to_string(),
            font: None,
            size: None,
            bold: true,
            italic: false,
            color: None,
        };
        workbook.set_cell_rich_text(SHEET, "A2", vec![run])
    });
}

#[test]
fn the_first_cell_can_be_replaced() {
    for value in [CellValue::Number(1.0), formula("1+0"), CellValue::Empty] {
        let mut workbook = workbook();
        let expected = (value != CellValue::Empty).then_some(1.0);
        workbook.set_cell_value(SHEET, "A1", value).unwrap();
        workbook.calculate_all().unwrap();
        // The other cells are plain values now, which can be changed.
        assert_eq!(column_a(&workbook, 3), [expected, Some(20.0), Some(30.0)]);
        workbook.set_cell_value(SHEET, "A2", 99.0).unwrap();
        workbook
            .set_cell_value(SHEET, "A3", CellValue::Empty)
            .unwrap();
        workbook.calculate_all().unwrap();
        assert_eq!(column_a(&workbook, 3), [expected, Some(99.0), None]);
    }
    // The dynamic array, with its cell metadata.
    let mut workbook = workbook();
    workbook.set_cell_value(SHEET, "C1", 1.0).unwrap();
    workbook.set_cell_value(SHEET, "D2", 9.0).unwrap();
    assert_eq!(number(&workbook, "D2"), Some(9.0));
}

#[test]
fn cells_around_a_range_can_be_written() {
    let mut workbook = workbook();
    for cell in [
        "B1", "B2", "B3", "A4", "B4", "C3", "D3", "E1", "E2", "F4", "C5",
    ] {
        workbook.set_cell_value(SHEET, cell, 1.0).unwrap();
    }
    workbook.calculate_all().unwrap();
    assert_eq!(
        column_a(&workbook, 5),
        [Some(10.0), Some(20.0), Some(30.0), Some(1.0), Some(50.0)]
    );
}

fn entries(cells: &[&str]) -> Vec<(String, CellValue)> {
    let entry = |cell: &&str| (cell.to_string(), CellValue::Number(1.0));
    cells.iter().map(entry).collect()
}

#[test]
fn a_batch_without_the_first_cell_writes_nothing() {
    refuses("A2", "A1:A3", |workbook| {
        workbook.set_cell_values(SHEET, entries(&["B1", "A3", "A2", "F1"]))
    });
    // One whole range and a part of another one.
    refuses("D1", "C1:D2", |workbook| {
        workbook.set_cell_values(SHEET, entries(&["A2", "A1", "A3", "D2", "D1"]))
    });
    refuses("A3", "A1:A3", |workbook| {
        let cells = vec![
            ("B1".to_string(), CellValue::Number(1.0)),
            ("A3".to_string(), CellValue::Empty),
        ];
        workbook.set_cell_values(SHEET, cells)
    });
    refuses("A3", "A1:A3", |workbook| {
        let row = vec![CellValue::Empty, 1.0.into()];
        workbook.set_row_values(SHEET, 3, 1, row)
    });
    refuses("A2", "A1:A3", |workbook| {
        let data = vec![vec![1.0.into(), 2.0.into()], vec![3.0.into()]];
        workbook.set_sheet_data(SHEET, data, 2, 1)
    });
    refuses("A3", "A1:A3", |workbook| {
        let buffer = cells_to_raw_buffer(&[(1, vec![(1, 1.0.into())])]).unwrap();
        workbook.set_sheet_data_buffer(SHEET, &buffer, "A3")
    });
    refuses("A2", "A1:A3", |workbook| {
        workbook.fill_formula(SHEET, "A2:A9", "B1*2")
    });
    // The first cell of a range over a row is in another column.
    refuses("D4", "C4:E4", |workbook| {
        workbook.fill_formula(SHEET, "D3:D5", "B1*2")
    });
}

#[test]
fn a_table_header_into_a_member_cell_is_refused() {
    refuses("C2", "C1:D2", |workbook| {
        let column = |name: &str| TableColumn {
            name: name.to_string(),
            totals_row_function: None,
            totals_row_label: None,
        };
        workbook.add_table(
            SHEET,
            &TableConfig {
                name: "Table1".to_string(),
                display_name: "Table1".to_string(),
                range: "C2:D3".to_string(),
                columns: vec![column("First"), column("Second")],
                ..TableConfig::default()
            },
        )
    });
}

#[test]
fn a_batch_with_the_first_cell_replaces_the_range() {
    let orders: [&[&str]; 4] = [
        &["A1", "A2", "A3"],
        &["A3", "A2", "A1"],
        &["A2", "B2", "A1", "A3"],
        &["A3", "A1"],
    ];
    for cells in orders {
        let mut workbook = workbook();
        workbook.set_cell_values(SHEET, entries(cells)).unwrap();
        workbook.calculate_all().unwrap();
        let a2 = if cells.contains(&"A2") { 1.0 } else { 20.0 };
        assert_eq!(column_a(&workbook, 3), [Some(1.0), Some(a2), Some(1.0)]);
    }

    // To clear the first cell is to write it.
    let mut cleared = workbook();
    let cells = ["A2", "A3", "A1"].map(|cell| (cell.to_string(), CellValue::Empty));
    cleared.set_cell_values(SHEET, cells.to_vec()).unwrap();
    assert_eq!(column_a(&cleared, 3), [None, None, None]);

    let mut data = workbook();
    let block = vec![vec![1.0.into(); 5]; 4];
    data.set_sheet_data(SHEET, block, 1, 1).unwrap();
    data.calculate_all().unwrap();
    assert!((1..=4).all(|row| number(&data, &format!("D{row}")) == Some(1.0)));

    let mut buffer = workbook();
    let cells = (1..=3).map(|row| (row, vec![(1, CellValue::Number(4.0))]));
    let bytes = cells_to_raw_buffer(&cells.collect::<Vec<_>>()).unwrap();
    buffer.set_sheet_data_buffer(SHEET, &bytes, "A1").unwrap();
    assert_eq!(column_a(&buffer, 3), [Some(4.0); 3]);

    let mut filled = workbook();
    filled.fill_formula(SHEET, "A1:A3", "B$1*2").unwrap();
    filled.calculate_all().unwrap();
    assert_eq!(column_a(&filled, 3), [Some(10.0); 3]);
}

#[test]
fn styles_can_be_set_on_member_cells() {
    let mut workbook = workbook();
    let style = workbook.add_style(&Style::default()).unwrap();
    workbook.set_cell_style(SHEET, "A2", style).unwrap();
    workbook.set_row_style(SHEET, 3, style).unwrap();
    workbook.set_col_style(SHEET, "A", style).unwrap();
    workbook.calculate_all().unwrap();
    assert_eq!(column_a(&workbook, 3), [Some(10.0), Some(20.0), Some(30.0)]);
}

/// An edit of rows that an array formula fills.
struct RowEdit {
    name: &'static str,
    edit: fn(&mut Workbook) -> sheetkit_core::error::Result<()>,
    /// The rows 1 to 6 of the column A after a calculation.
    expected: [Option<f64>; 6],
    /// A cell that is refused afterwards, with its range.
    member: Option<(&'static str, &'static str)>,
}

#[test]
fn rows_through_an_array_leave_other_cells_alone() {
    let ten = Some(10.0);
    let (twenty, thirty, fifty) = (Some(20.0), Some(30.0), Some(50.0));
    let cases = [
        RowEdit {
            name: "insert above",
            edit: |workbook| workbook.insert_rows(SHEET, 1, 1),
            expected: [None, ten, twenty, thirty, None, fifty],
            member: Some(("A3", "A2:A4")),
        },
        RowEdit {
            name: "remove a member",
            edit: |workbook| workbook.remove_row(SHEET, 2),
            expected: [ten, twenty, None, fifty, None, None],
            member: Some(("A2", "A1:A2")),
        },
        RowEdit {
            name: "remove the last member",
            edit: |workbook| workbook.remove_row(SHEET, 3),
            expected: [ten, twenty, None, fifty, None, None],
            member: Some(("A2", "A1:A2")),
        },
        RowEdit {
            name: "remove the first cell",
            edit: |workbook| workbook.remove_row(SHEET, 1),
            expected: [twenty, thirty, None, fifty, None, None],
            member: None,
        },
        RowEdit {
            name: "remove the range",
            edit: |workbook| workbook.remove_rows(SHEET, 1, 3),
            expected: [None, fifty, None, None, None, None],
            member: None,
        },
    ];
    for case in cases {
        let RowEdit {
            name,
            edit,
            expected,
            member,
        } = case;
        let mut workbook = workbook();
        // The index of the ranges is older than the edit.
        workbook.set_cell_value(SHEET, "F1", 1.0).unwrap();
        edit(&mut workbook).unwrap();
        workbook.calculate_all().unwrap();
        assert_eq!(column_a(&workbook, 6), expected, "{name}");
        let Some((cell, range)) = member else {
            workbook.set_cell_value(SHEET, "A2", 99.0).unwrap();
            workbook.calculate_all().unwrap();
            assert_eq!(number(&workbook, "A2"), Some(99.0), "{name}");
            continue;
        };
        let error = workbook.set_cell_value(SHEET, cell, 1.0).unwrap_err();
        assert_eq!(error.to_string(), message(cell, range), "{name}");
    }
}

#[test]
fn a_row_inserted_into_an_array_belongs_to_it() {
    let mut workbook = workbook();
    workbook.insert_rows(SHEET, 2, 1).unwrap();
    let error = workbook.set_cell_value(SHEET, "A2", 1.0).unwrap_err();
    assert_eq!(error.to_string(), message("A2", "A1:A4"));
    workbook.set_cell_value(SHEET, "A5", 77.0).unwrap();
    workbook.calculate_all().unwrap();
    // Four cells for three elements.
    let missing = CellValue::Error("#N/A".to_string());
    assert_eq!(workbook.get_cell_value(SHEET, "A4").unwrap(), missing);
    assert_eq!(column_a(&workbook, 3), [Some(10.0), Some(20.0), Some(30.0)]);
    assert_eq!(number(&workbook, "A5"), Some(77.0));
}

#[test]
fn columns_through_an_array_leave_other_cells_alone() {
    let row =
        |workbook: &Workbook| ["B4", "C4", "D4", "E4", "F4"].map(|cell| number(workbook, cell));
    let mut removed = workbook();
    removed.set_cell_value(SHEET, "F4", 9.0).unwrap();
    removed.remove_col(SHEET, "D").unwrap();
    removed.calculate_all().unwrap();
    let expected = [None, Some(6.0), Some(7.0), Some(9.0), None];
    assert_eq!(row(&removed), expected);
    let error = removed.set_cell_value(SHEET, "D4", 1.0).unwrap_err();
    assert_eq!(error.to_string(), message("D4", "C4:D4"));

    let mut first = workbook();
    first.remove_col(SHEET, "C").unwrap();
    first.set_cell_value(SHEET, "D4", 99.0).unwrap();
    first.calculate_all().unwrap();
    assert_eq!(row(&first), [None, Some(7.0), Some(99.0), None, None]);

    let mut inserted = workbook();
    inserted.insert_cols(SHEET, "C", 1).unwrap();
    inserted.set_cell_value(SHEET, "C4", 1.0).unwrap();
    inserted.calculate_all().unwrap();
    let expected = [None, Some(1.0), Some(6.0), Some(7.0), Some(8.0)];
    assert_eq!(row(&inserted), expected);
}

/// The copy of a row has no part in an array formula over several rows. A formula over
/// one row is copied.
#[test]
fn a_duplicated_row_does_not_overlap_the_array() {
    for (row, expected) in [
        (1, [Some(10.0), Some(20.0), Some(30.0)]),
        (2, [Some(10.0), Some(20.0), Some(30.0)]),
    ] {
        let mut workbook = workbook();
        workbook.duplicate_row(SHEET, row).unwrap();
        workbook.calculate_all().unwrap();
        assert_eq!(column_a(&workbook, 3), expected);
        let error = workbook.set_cell_value(SHEET, "A2", 1.0).unwrap_err();
        assert_eq!(error.to_string(), message("A2", "A1:A4"));
        let saved = workbook.save_to_buffer().unwrap();
        let xml = part_text(&saved, "xl/worksheets/sheet1.xml");
        assert_eq!(xml.matches(r#"ref="A"#).count(), 1);
        assert_eq!(xml.matches(r#"cm="1""#).count(), 1);
    }

    let mut last = workbook();
    last.duplicate_row(SHEET, 3).unwrap();
    last.set_cell_value(SHEET, "A4", 99.0).unwrap();
    last.calculate_all().unwrap();
    let expected = [Some(10.0), Some(20.0), Some(30.0), Some(99.0)];
    assert_eq!(column_a(&last, 4), expected);

    let mut one_row = workbook();
    one_row.duplicate_row(SHEET, 4).unwrap();
    let error = one_row.set_cell_value(SHEET, "D5", 1.0).unwrap_err();
    assert_eq!(error.to_string(), message("D5", "C5:E5"));
    one_row.calculate_all().unwrap();
    assert_eq!(number(&one_row, "E5"), Some(8.0));
}

#[test]
fn sheets_keep_ranges_of_their_own() {
    let mut workbook = workbook();
    workbook.set_cell_value(SHEET, "F1", 1.0).unwrap();
    workbook.copy_sheet(SHEET, "Copy").unwrap();
    workbook.new_sheet("Plain").unwrap();
    workbook.set_cell_value("Plain", "A2", 1.0).unwrap();
    let refused = message("A2", "A1:A3");
    let error = workbook.set_cell_value("Copy", "A2", 1.0).unwrap_err();
    assert_eq!(error.to_string(), refused);

    // The other sheets move to other indexes.
    workbook.delete_sheet(SHEET).unwrap();
    workbook.set_cell_value("Plain", "A2", 2.0).unwrap();
    let error = workbook.set_cell_value("Copy", "A2", 1.0).unwrap_err();
    assert_eq!(error.to_string(), refused);
    workbook.set_sheet_name("Copy", "Renamed").unwrap();
    let error = workbook.set_cell_value("Renamed", "A2", 1.0).unwrap_err();
    assert_eq!(error.to_string(), refused);

    workbook.set_cell_value("Renamed", "A1", 1.0).unwrap();
    workbook.set_cell_value("Renamed", "A2", 1.0).unwrap();
}

/// SheetKit has no call that sorts or moves cells; a caller reads the rows and writes
/// them in another order or place.
#[test]
fn rows_can_be_sorted_and_moved_only_with_the_first_cell() {
    let read = |workbook: &Workbook, rows: std::ops::RangeInclusive<u32>| {
        rows.map(|row| vec![number(workbook, &format!("A{row}")).unwrap().into()])
            .collect::<Vec<Vec<CellValue>>>()
    };
    let mut sorted = workbook();
    let mut rows = read(&sorted, 1..=3);
    rows.reverse();
    sorted.set_sheet_data(SHEET, rows, 1, 1).unwrap();
    sorted.calculate_all().unwrap();
    assert_eq!(column_a(&sorted, 3), [Some(30.0), Some(20.0), Some(10.0)]);

    refuses("A2", "A1:A3", |workbook| {
        let mut rows = read(workbook, 2..=3);
        rows.reverse();
        workbook.set_sheet_data(SHEET, rows, 2, 1)
    });

    let mut moved = workbook();
    let rows = read(&moved, 1..=3);
    moved
        .set_sheet_data(SHEET, vec![vec![CellValue::Empty]; 3], 1, 1)
        .unwrap();
    moved.set_sheet_data(SHEET, rows, 3, 1).unwrap();
    moved.calculate_all().unwrap();
    let expected = [None, None, Some(10.0), Some(20.0), Some(30.0)];
    assert_eq!(column_a(&moved, 5), expected);
}

/// A sheet that is not read yet, or of which only some rows are, has the same ranges.
#[test]
fn sheets_that_are_read_later_refuse_the_same_writes() {
    let bytes = package(ROWS);
    for options in [
        OpenOptions::new().read_mode(sheetkit_core::workbook::ReadMode::Lazy),
        OpenOptions::new().sheet_rows(1),
        OpenOptions::new().sheet_rows(3),
    ] {
        let mut workbook = Workbook::open_from_buffer_with_options(&bytes, &options).unwrap();
        for (cell, range) in [("A2", "A1:A3"), ("E4", "C4:E4")] {
            let error = workbook.set_cell_value(SHEET, cell, 1.0).unwrap_err();
            assert_eq!(error.to_string(), message(cell, range));
        }
    }
}

/// Ranges that Excel writes in another way or that no formula can fill.
#[test]
fn unusual_ranges() {
    let rows = |range: &str| {
        format!(
            r#"<row r="1"><c r="A1"><f t="array" ref="{range}">{{1;2;3}}</f><v>1</v></c></row>"#
        )
    };
    for (range, shown) in [
        ("A3:A1", "A1:A3"),
        ("$A$1:$A$3", "A1:A3"),
        ("A1:XFD1048576", "A1:XFD1048576"),
    ] {
        let mut workbook = Workbook::open_from_buffer(&package(&rows(range))).unwrap();
        let error = workbook.set_cell_value(SHEET, "A2", 1.0).unwrap_err();
        assert_eq!(error.to_string(), message("A2", shown));
    }
    // One cell, a range elsewhere, and what is no range.
    for range in ["A1", "A1:A1", "B1:B3", "A1:ZZZ9", "A1:", ":", ""] {
        let mut workbook = Workbook::open_from_buffer(&package(&rows(range))).unwrap();
        workbook.set_cell_value(SHEET, "A2", 1.0).unwrap();
    }
    // Ranges that share a cell, in a file that Excel does not open.
    let shared = concat!(
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">1</f></c></row>"#,
        r#"<row r="2"><c r="A2"><f t="array" ref="A2:A4">1</f></c></row>"#,
    );
    let mut workbook = Workbook::open_from_buffer(&package(shared)).unwrap();
    workbook.set_cell_value(SHEET, "A3", 1.0).unwrap();
}

/// The kept index of the ranges still has the range of a formula that is gone.
#[test]
fn former_members_can_be_written_alone_and_in_a_batch() {
    let writes: [fn(&mut Workbook) -> sheetkit_core::error::Result<()>; 2] = [
        |workbook| workbook.set_cell_value(SHEET, "A1", 1.0),
        |workbook| workbook.set_cell_values(SHEET, entries(&["A1", "B1"])),
    ];
    for write in writes {
        let mut workbook = workbook();
        workbook.set_cell_value(SHEET, "A2", 9.0).unwrap_err();
        write(&mut workbook).unwrap();
        workbook.set_cell_values(SHEET, entries(&["A3"])).unwrap();
        workbook.set_cell_value(SHEET, "A2", 9.0).unwrap();
        workbook.calculate_all().unwrap();
        assert_eq!(column_a(&workbook, 3), [Some(1.0), Some(9.0), Some(1.0)]);
        // The other ranges are still there.
        let error = workbook
            .set_cell_values(SHEET, entries(&["D2"]))
            .unwrap_err();
        assert_eq!(error.to_string(), message("D2", "C1:D2"));
    }
}
