//! Rules for tables, slicers and sparklines: what `add_table`, `delete_table`
//! and `add_sparkline` refuse, and the colors of the sparkline presets.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::slicer::SlicerConfig;
use sheetkit_core::sparkline::SparklineConfig;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use support::package::{part_text, parts, with_part};

const SHEET_PART: &str = "xl/worksheets/sheet1.xml";

fn table(name: &str, range: &str, columns: &[&str]) -> TableConfig {
    TableConfig {
        name: name.to_string(),
        display_name: name.to_string(),
        range: range.to_string(),
        columns: columns
            .iter()
            .map(|name| TableColumn {
                name: name.to_string(),
                totals_row_function: None,
                totals_row_label: None,
            })
            .collect(),
        ..TableConfig::default()
    }
}

fn slicer(name: &str, table: &str, column: &str) -> SlicerConfig {
    SlicerConfig {
        name: name.to_string(),
        cell: "F2".to_string(),
        table_name: table.to_string(),
        column_name: column.to_string(),
        caption: None,
        style: None,
        width: None,
        height: None,
        show_caption: None,
        column_count: None,
    }
}

/// The same package opened lazily, eagerly, and with every part loaded.
fn open_in_every_mode(bytes: &[u8]) -> Vec<Workbook> {
    [
        OpenOptions::new(),
        OpenOptions::new().read_mode(ReadMode::Eager),
        OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad),
    ]
    .iter()
    .map(|options| Workbook::open_from_buffer_with_options(bytes, options).unwrap())
    .collect()
}

fn message(result: Result<(), Error>) -> String {
    match result {
        Err(Error::InvalidArgument(message)) => message,
        other => panic!("expected InvalidArgument, got {other:?}"),
    }
}

#[test]
fn a_table_with_a_slicer_cannot_be_deleted() {
    let mut created = Workbook::new();
    created.new_sheet("Dashboard").unwrap();
    created
        .add_table("Sheet1", &table("Other", "A10:B12", &["Id", "Name"]))
        .unwrap();
    created
        .add_table("Sheet1", &table("Sales", "A1:B4", &["Region", "Units"]))
        .unwrap();
    // The slicer sits on another sheet than its table.
    created
        .add_slicer("Dashboard", &slicer("RegionFilter", "Sales", "Region"))
        .unwrap();
    let before = created.save_to_buffer().unwrap();

    let mut workbooks = open_in_every_mode(&before);
    workbooks.push(created);
    for mut workbook in workbooks {
        let expected = parts(&workbook.save_to_buffer().unwrap());
        assert_eq!(
            message(workbook.delete_table("Sheet1", "Sales")),
            "table 'Sales' is used by slicer 'RegionFilter'; delete the slicer first"
        );
        assert_eq!(parts(&workbook.save_to_buffer().unwrap()), expected);

        // A table without a slicer is not held back by the slicer of another.
        workbook.delete_table("Sheet1", "Other").unwrap();
        workbook.delete_slicer("Dashboard", "RegionFilter").unwrap();
        workbook.delete_table("Sheet1", "Sales").unwrap();
        let saved = parts(&workbook.save_to_buffer().unwrap());
        assert!(!saved
            .keys()
            .any(|path| path.contains("/tables/") || path.contains("/slicer")));
    }
}

/// The cache of a slicer has a defined name, which is compared like any other
/// one. The defect: a slicer took over the name of the user.
#[test]
fn a_slicer_leaves_a_defined_name_in_other_letters_alone() {
    let mut wb = Workbook::new();
    wb.add_table("Sheet1", &table("Sales", "A1:B4", &["Region", "Units"]))
        .unwrap();
    let config = slicer("\u{c9}tat", "Sales", "Region");
    wb.set_defined_name("Slicer_\u{e9}tat", "Sheet1!$A$1", None, None)
        .unwrap();
    assert_eq!(
        message(wb.add_slicer("Sheet1", &config)),
        "slicer cache name already exists: Slicer_\u{c9}tat"
    );
    let names = wb.get_all_defined_names();
    assert_eq!(names.len(), 1);
    assert_eq!(names[0].value, "Sheet1!$A$1");

    // A deletion takes the name of the cache along, whatever its letters.
    wb.delete_defined_name(&names[0].name, None).unwrap();
    wb.add_slicer("Sheet1", &config).unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let part = "xl/workbook.xml";
    let xml = part_text(&bytes, part);
    let renamed = xml.replace("name=\"Slicer_\u{c9}tat\"", "name=\"Slicer_\u{e9}tat\"");
    assert_ne!(renamed, xml);
    for mut wb in open_in_every_mode(&with_part(&bytes, part, renamed)) {
        wb.delete_slicer("Sheet1", "\u{c9}tat").unwrap();
        assert_eq!(wb.get_all_defined_names().len(), 0);
    }
}

/// A workbook with the sheets Sheet1 and Dashboard and a table on Sheet1.
fn workbook_for_slicers() -> Workbook {
    let mut wb = Workbook::new();
    wb.new_sheet("Dashboard").unwrap();
    wb.add_table("Sheet1", &table("Sales", "A1:B4", &["Region", "Units"]))
        .unwrap();
    wb
}

/// `wb` itself and as it is after a save, opened in every mode.
fn with_reopened(wb: Workbook) -> Vec<Workbook> {
    let bytes = wb.save_to_buffer().unwrap();
    let mut workbooks = open_in_every_mode(&bytes);
    let stream = OpenOptions::new().read_mode(ReadMode::Stream);
    workbooks.push(Workbook::open_from_buffer_with_options(&bytes, &stream).unwrap());
    workbooks.push(wb);
    workbooks
}

/// Name, value and scope of every defined name, sorted.
fn names_of(wb: &Workbook) -> Vec<(String, String, String)> {
    let names = wb.get_all_defined_names().into_iter();
    let mut names: Vec<_> = names
        .map(|name| (name.name, name.value, format!("{:?}", name.scope)))
        .collect();
    names.sort();
    names
}

/// A slicer and names in the same and in other letters than its cache.
const SLICER_NAMES: [(&str, [&str; 2]); 2] = [
    ("Region", ["Slicer_Region", "slicer_REGION"]),
    ("\u{c9}tat", ["Slicer_\u{c9}tat", "SLICER_\u{e9}tat"]),
];

/// The cache of a slicer owns a name of the workbook. The defect: a deletion
/// took the names of single sheets along.
#[test]
fn a_deleted_slicer_leaves_the_names_of_sheets() {
    for (slicer_name, names) in SLICER_NAMES {
        for name in names {
            // The last value is the one that the name of a cache has.
            for value in ["Sheet1!$A$1", "#N/A"] {
                let mut wb = workbook_for_slicers();
                wb.add_slicer("Dashboard", &slicer(slicer_name, "Sales", "Region"))
                    .unwrap();
                for sheet in ["Sheet1", "Dashboard"] {
                    wb.set_defined_name(name, value, Some(sheet), Some("mine"))
                        .unwrap();
                }
                for mut wb in with_reopened(wb) {
                    assert_eq!(names_of(&wb).len(), 3);
                    wb.delete_slicer("Dashboard", slicer_name).unwrap();
                    let expected = ["Sheet(0)", "Sheet(1)"]
                        .map(|scope| (name.to_string(), value.to_string(), scope.to_string()));
                    for wb in with_reopened(wb) {
                        assert_eq!(names_of(&wb), expected);
                        let kept = wb.get_defined_name(name, Some("Sheet1")).unwrap().unwrap();
                        assert_eq!(kept.comment.as_deref(), Some("mine"));
                    }
                }
            }
        }
    }
}

/// `set_defined_name` finds the name of the cache and replaces its value. From
/// then on it belongs to the user.
#[test]
fn a_deleted_slicer_leaves_a_name_with_a_value_of_the_user() {
    for (slicer_name, names) in SLICER_NAMES {
        for name in names {
            let mut wb = workbook_for_slicers();
            wb.add_slicer("Dashboard", &slicer(slicer_name, "Sales", "Region"))
                .unwrap();
            wb.set_defined_name(name, "Sheet1!$A$1", None, None)
                .unwrap();
            for mut wb in with_reopened(wb) {
                let expected = names_of(&wb);
                assert_eq!(expected.len(), 1);
                wb.delete_slicer("Dashboard", slicer_name).unwrap();
                for wb in with_reopened(wb) {
                    assert_eq!(names_of(&wb), expected, "{name}");
                }
            }
        }
    }
}

/// The name of a sheet and that of a cache can exist together, as
/// `set_defined_name` allows. A name of the workbook refuses the slicer.
#[test]
fn a_slicer_can_be_added_beside_the_name_of_a_sheet() {
    for (slicer_name, names) in SLICER_NAMES {
        let config = slicer(slicer_name, "Sales", "Region");
        for name in names {
            let mut wb = workbook_for_slicers();
            wb.set_defined_name(name, "Sheet1!$A$1", None, None)
                .unwrap();
            for mut wb in with_reopened(wb) {
                let expected = names_of(&wb);
                let refusal = message(wb.add_slicer("Dashboard", &config));
                assert!(refusal.contains("already exists"), "{refusal}");
                assert_eq!(names_of(&wb), expected, "{name}");
            }

            let mut wb = workbook_for_slicers();
            for sheet in ["Sheet1", "Dashboard"] {
                wb.set_defined_name(name, "Sheet1!$A$1", Some(sheet), None)
                    .unwrap();
            }
            for mut wb in with_reopened(wb) {
                let before = names_of(&wb);
                assert_eq!(before.len(), 2);
                wb.add_slicer("Dashboard", &config).unwrap();
                for mut wb in with_reopened(wb) {
                    let cache = wb.get_defined_name(name, None).unwrap().unwrap();
                    assert_eq!(cache.value, "#N/A");
                    assert_eq!(names_of(&wb).len(), 3);
                    wb.delete_slicer("Dashboard", slicer_name).unwrap();
                    assert_eq!(names_of(&wb), before, "{name}");
                }
            }
        }
    }
}

/// Tables and defined names share one namespace. The defect: a slicer added the
/// name of its cache beside a table with that name.
#[test]
fn a_slicer_is_refused_when_a_table_has_the_name_of_its_cache() {
    for (slicer_name, names) in SLICER_NAMES {
        let config = slicer(slicer_name, "Sales", "Region");
        for name in names {
            // Either the name or only the display name of the table is taken.
            for (table_name, display_name) in [(name, name), ("Other", name), (name, "Other")] {
                let mut other = table(table_name, "D1:D4", &["Units"]);
                other.display_name = display_name.to_string();
                let mut wb = workbook_for_slicers();
                wb.add_table("Sheet1", &other).unwrap();
                for mut wb in with_reopened(wb) {
                    let before = parts(&wb.save_to_buffer().unwrap());
                    let refusal = message(wb.add_slicer("Dashboard", &config));
                    assert!(refusal.contains("conflicts with a table name"), "{refusal}");
                    assert!(names_of(&wb).is_empty());
                    assert_eq!(parts(&wb.save_to_buffer().unwrap()), before);

                    wb.delete_table("Sheet1", table_name).unwrap();
                    wb.add_slicer("Dashboard", &config).unwrap();
                    let refusal = message(wb.add_table("Sheet1", &other));
                    assert!(refusal.contains("conflicts with defined name"), "{refusal}");
                }
            }
        }
    }
}

/// The capital sigma has two lowercase letters. The defect: a comparison of
/// lowercase text took names with them for different names.
#[test]
fn new_names_conflict_in_every_lowercase_form() {
    let sigmas = ["\u{3a3}", "\u{3c3}", "\u{3c2}"];
    for (stored, new) in sigmas.iter().flat_map(|a| sigmas.map(|b| (*a, b))) {
        let [stored_name, new_name] = [stored, new].map(|sigma| format!("Slicer_{sigma}"));
        let new_slicer = slicer(new, "Sales", "Region");
        let other = table(&new_name, "D1:D4", &["Units"]);

        let mut wb = workbook_for_slicers();
        wb.add_table("Sheet1", &table(&stored_name, "F1:F4", &["Units"]))
            .unwrap();
        for mut wb in with_reopened(wb) {
            let refusal = message(wb.add_slicer("Dashboard", &new_slicer));
            assert!(refusal.contains("conflicts with a table name"), "{refusal}");
            wb.set_defined_name(&new_name, "Sheet1!$A$1", None, None)
                .unwrap_err();
            wb.add_table("Sheet1", &other).unwrap_err();
            assert!(names_of(&wb).is_empty());
        }

        let mut wb = workbook_for_slicers();
        wb.set_defined_name(&stored_name, "Sheet1!$A$1", None, None)
            .unwrap();
        for mut wb in with_reopened(wb) {
            let refusal = message(wb.add_slicer("Dashboard", &new_slicer));
            assert!(refusal.contains("already exists"), "{refusal}");
            let refusal = message(wb.add_table("Sheet1", &other));
            assert!(refusal.contains("conflicts with defined name"), "{refusal}");
            assert_eq!(names_of(&wb).len(), 1);
        }
    }

    // Different letters, although one capital or a pair of them is the same.
    for (stored, new) in [("\u{131}", "i"), ("\u{df}", "ss")] {
        let mut wb = workbook_for_slicers();
        wb.add_table(
            "Sheet1",
            &table(&format!("Slicer_{stored}"), "F1:F4", &["Units"]),
        )
        .unwrap();
        wb.add_slicer("Dashboard", &slicer(new, "Sales", "Region"))
            .unwrap();
    }
}

#[test]
fn tables_with_empty_or_repeated_column_names_are_rejected() {
    for (columns, expected) in [
        (["X", "x"], "\"x\" is repeated"),
        (["\u{c9}t\u{e9}", "\u{e9}t\u{e9}"], "is repeated"),
        (["X", ""], "table column 2 has an empty name"),
    ] {
        for show_header_row in [true, false] {
            let mut workbook = Workbook::new();
            let config = TableConfig {
                show_header_row,
                ..table("Sales", "A1:B4", &columns)
            };
            let message = message(workbook.add_table("Sheet1", &config));
            assert!(message.contains(expected), "{message}");
            assert!(workbook.get_tables("Sheet1").unwrap().is_empty());
            let cell = workbook.get_cell_value("Sheet1", "A1").unwrap();
            assert_eq!(cell, CellValue::Empty);
        }
    }
}

#[test]
fn tables_must_not_overlap_on_one_sheet() {
    let mut created = Workbook::new();
    created.new_sheet("Other").unwrap();
    created
        .add_table("Sheet1", &table("First", "C3:D6", &["A", "B"]))
        .unwrap();
    let bytes = created.save_to_buffer().unwrap();

    for mut workbook in open_in_every_mode(&bytes) {
        for range in ["C3:D6", "B2:C3", "D6:E9", "D1:E3", "D4:C5"] {
            let config = table("Second", range, &["A", "B"]);
            assert_eq!(
                message(workbook.add_table("Sheet1", &config)),
                format!("table range {range} overlaps table 'First' (C3:D6)")
            );
        }
        assert_eq!(workbook.get_tables("Sheet1").unwrap().len(), 1);

        // Touching ranges and the same range on another sheet are fine.
        for (sheet, name, range) in [
            ("Sheet1", "Left", "A3:B6"),
            ("Sheet1", "Right", "E3:F6"),
            ("Sheet1", "Above", "C1:D2"),
            ("Sheet1", "Below", "C7:D9"),
            ("Other", "Elsewhere", "C3:D6"),
        ] {
            workbook
                .add_table(sheet, &table(name, range, &["A", "B"]))
                .unwrap();
        }
    }
}

#[test]
fn sparkline_references_are_validated() {
    let mut workbook = Workbook::new();
    for location in ["not a cell", "B1:B2", "Sheet1!B1", "XFE1", "A0", "B"] {
        let config = SparklineConfig::new("Sheet1!A1:A10", location);
        let message = message(workbook.add_sparkline("Sheet1", &config));
        assert!(message.contains("sparkline location"), "{message}");
    }
    for range in [
        "garbage",
        "A1:",
        "A1:A9,C1:C9",
        "SUM(A1:A9)",
        "-A1",
        "Sheet1!A1:Sheet2!A9",
        "My Data!A1:A9",
        "A1:XFE9",
        "1",
        "#REF!",
    ] {
        let config = SparklineConfig::new(range, "B1");
        let message = message(workbook.add_sparkline("Sheet1", &config));
        assert!(message.contains("sparkline data range"), "{message}");
    }
    assert!(workbook.get_sparklines("Sheet1").unwrap().is_empty());

    for range in [
        "A1:A10",
        "A1",
        "Sheet1!$A$1:$A$10",
        "'My ''own'' data'!A1:J1",
        "Sheet1!A:A",
        "2:2",
    ] {
        workbook
            .add_sparkline("Sheet1", &SparklineConfig::new(range, "B1"))
            .unwrap_or_else(|error| panic!("{range}: {error}"));
    }
}

fn styled(style: Option<u32>, location: &str) -> SparklineConfig {
    SparklineConfig {
        style,
        ..SparklineConfig::new("Sheet1!A1:A5", location)
    }
}

#[test]
fn sparkline_presets_write_their_colors() {
    let group = |style| {
        let mut workbook = Workbook::new();
        workbook
            .add_sparkline("Sheet1", &styled(style, "B1"))
            .unwrap();
        let xml = part_text(&workbook.save_to_buffer().unwrap(), SHEET_PART);
        let (_, rest) = xml.split_once("<x14:sparklineGroup>").unwrap();
        let (colors, _) = rest.split_once("<x14:sparklines>").unwrap();
        colors.to_string()
    };
    assert_eq!(group(None), "");
    assert_eq!(
        group(Some(0)),
        concat!(
            r#"<x14:colorSeries theme="4" tint="-0.499984740745262"/>"#,
            r#"<x14:colorNegative theme="5"/>"#,
            r#"<x14:colorAxis rgb="FF000000"/>"#,
            r#"<x14:colorMarkers theme="4" tint="-0.499984740745262"/>"#,
            r#"<x14:colorFirst theme="4" tint="0.39997558519241921"/>"#,
            r#"<x14:colorLast theme="4" tint="0.39997558519241921"/>"#,
            r#"<x14:colorHigh theme="4"/>"#,
            r#"<x14:colorLow theme="4"/>"#,
        )
    );
    assert_eq!(
        group(Some(33)),
        concat!(
            r#"<x14:colorSeries rgb="FF00B050"/>"#,
            r#"<x14:colorNegative rgb="FFFF0000"/>"#,
            r#"<x14:colorAxis rgb="FF000000"/>"#,
            r#"<x14:colorMarkers rgb="FF0070C0"/>"#,
            r#"<x14:colorFirst rgb="FFFFC000"/>"#,
            r#"<x14:colorLast rgb="FFFFC000"/>"#,
            r#"<x14:colorHigh rgb="FF00B050"/>"#,
            r#"<x14:colorLow rgb="FFFF0000"/>"#,
        )
    );
}

#[test]
fn sparkline_presets_are_read_back() {
    let mut configs: Vec<SparklineConfig> = (0..36)
        .map(|style| styled(Some(style), &format!("B{}", style + 1)))
        .collect();
    configs.push(styled(None, "B37"));
    let mut created = Workbook::new();
    for config in &configs {
        created.add_sparkline("Sheet1", config).unwrap();
    }
    let bytes = created.save_to_buffer().unwrap();

    for mut workbook in open_in_every_mode(&bytes) {
        assert_eq!(workbook.get_sparklines("Sheet1").unwrap(), configs);
        // An added sparkline rewrites the extension; the presets stay.
        let added = styled(Some(35), "C1");
        workbook.add_sparkline("Sheet1", &added).unwrap();
        let saved = workbook.save_to_buffer().unwrap();
        let reopened = Workbook::open_from_buffer(&saved).unwrap();
        let mut expected = configs.clone();
        expected.push(added);
        assert_eq!(reopened.get_sparklines("Sheet1").unwrap(), expected);
    }
}

#[test]
fn sparkline_colors_that_are_no_preset_have_no_style() {
    let mut created = Workbook::new();
    created
        .add_sparkline("Sheet1", &styled(Some(28), "B1"))
        .unwrap();
    let bytes = created.save_to_buffer().unwrap();
    let xml = part_text(&bytes, SHEET_PART);
    for (from, to) in [
        ("<x14:colorSeries rgb=\"FF376092\"/>", ""),
        ("FF376092", "FF376093"),
        ("rgb=\"FF376092\"", "theme=\"4\""),
        ("rgb=\"FF376092\"", "rgb=\"FF376092\" tint=\"0.5\""),
    ] {
        let changed = xml.replacen(from, to, 1);
        assert_ne!(changed, xml);
        let workbook = Workbook::open_from_buffer(&with_part(&bytes, SHEET_PART, changed)).unwrap();
        assert_eq!(workbook.get_sparklines("Sheet1").unwrap()[0].style, None);
    }
}
