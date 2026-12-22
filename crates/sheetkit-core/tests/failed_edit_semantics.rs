//! A call that returns an error leaves the saved package as it was: no style,
//! string, relationship, part or rewritten sheet stays behind.

mod support;

use std::collections::BTreeMap;

use sheetkit_core::cell::CellValue;
use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::conditional::{ConditionalFormatRule, ConditionalFormatType, ConditionalStyle};
use sheetkit_core::control::FormControlConfig;
use sheetkit_core::doc_props::CustomPropertyValue;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::hyperlink::HyperlinkType;
use sheetkit_core::image::{ImageConfig, ImageFormat};
use sheetkit_core::page_layout::PageMarginsConfig;
use sheetkit_core::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
use sheetkit_core::sheet::{SheetViewOptions, SheetVisibility};
use sheetkit_core::slicer::SlicerConfig;
use sheetkit_core::sparkline::SparklineConfig;
use sheetkit_core::style::{FillStyle, FontStyle, NumFmtStyle, PatternType, Style, StyleColor};
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::validation::DataValidationConfig;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use support::package::{parts, replaced_once, with_part, CONTENT_TYPES};
use support::rich_fixture::{rich_workbook, DATA_SHEET, DRAWING_SHEET, NOTES_SHEET, PIVOT_SHEET};

type Edit = fn(&mut Workbook) -> Result<()>;

fn modes() -> [(&'static str, OpenOptions); 4] {
    let options = |mode, parts| OpenOptions::new().read_mode(mode).aux_parts(parts);
    [
        ("lazy", options(ReadMode::Lazy, AuxParts::Deferred)),
        ("lazy-aux", options(ReadMode::Lazy, AuxParts::EagerLoad)),
        ("eager", options(ReadMode::Eager, AuxParts::Deferred)),
        ("eager-aux", options(ReadMode::Eager, AuxParts::EagerLoad)),
    ]
}

/// The text of every part of a saved workbook. The content types may differ in
/// form: a part that was read gets an entry of its own.
fn saved(wb: &Workbook) -> BTreeMap<String, String> {
    parts(&wb.save_to_buffer().unwrap())
        .into_iter()
        .filter(|(name, _)| name != CONTENT_TYPES)
        .map(|(name, part)| (name, String::from_utf8_lossy(&part).into_owned()))
        .collect()
}

/// Checks that `edit` fails and that a save still writes the parts `before`.
fn assert_refused(
    label: &str,
    mut wb: Workbook,
    before: &BTreeMap<String, String>,
    edit: Edit,
) -> Error {
    let error = edit(&mut wb).expect_err(label);
    let after = saved(&wb);
    for path in before.keys().chain(after.keys()) {
        assert_eq!(before.get(path), after.get(path), "{label}: {path}");
    }
    error
}

const WRONG_CELL: &str = "XFE1";

fn custom_style() -> Style {
    Style {
        font: Some(FontStyle {
            bold: true,
            name: Some("Unused".into()),
            ..Default::default()
        }),
        num_fmt: Some(NumFmtStyle::Custom("0.0000\"x\"".into())),
        ..Default::default()
    }
}

fn chart() -> ChartConfig {
    ChartConfig {
        chart_type: ChartType::Col,
        title: None,
        series: vec![ChartSeries {
            name: "Data!$B$1".into(),
            categories: "Data!$A$2:$A$4".into(),
            values: "Data!$B$2:$B$4".into(),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: false,
        view_3d: None,
    }
}

fn image(cell: &str) -> ImageConfig {
    ImageConfig {
        data: vec![1, 2, 3],
        format: ImageFormat::Gif,
        from_cell: cell.into(),
        width_px: 10,
        height_px: 10,
    }
}

fn table(name: &str, range: &str, columns: &[&str]) -> TableConfig {
    TableConfig {
        name: name.into(),
        display_name: name.into(),
        range: range.into(),
        columns: columns
            .iter()
            .map(|name| TableColumn {
                name: (*name).into(),
                totals_row_function: None,
                totals_row_label: None,
            })
            .collect(),
        ..TableConfig::default()
    }
}

fn slicer(name: &str, cell: &str, table: &str, column: &str) -> SlicerConfig {
    SlicerConfig {
        name: name.into(),
        cell: cell.into(),
        table_name: table.into(),
        column_name: column.into(),
        caption: None,
        style: None,
        width: None,
        height: None,
        show_caption: None,
        column_count: None,
    }
}

fn pivot(range: &str, row: &str) -> PivotTableConfig {
    PivotTableConfig {
        name: "New".into(),
        source_sheet: DATA_SHEET.into(),
        source_range: range.into(),
        target_sheet: NOTES_SHEET.into(),
        target_cell: "K1".into(),
        rows: vec![PivotField { name: row.into() }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Amount".into(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    }
}

fn cf(color: &str) -> ConditionalFormatRule {
    ConditionalFormatRule {
        rule_type: ConditionalFormatType::Expression {
            formula: "TRUE".into(),
        },
        format: Some(ConditionalStyle {
            fill: Some(FillStyle {
                pattern: PatternType::Solid,
                fg_color: Some(StyleColor::Rgb(color.into())),
                bg_color: None,
                gradient: None,
            }),
            ..Default::default()
        }),
        priority: None,
        stop_if_true: false,
    }
}

/// Calls that fail on the rich workbook, each at its last check if it has several.
const FAILING: &[(&str, Edit)] = &[
    ("set_cell_value", |wb| {
        wb.set_cell_value(DATA_SHEET, WRONG_CELL, 1.0)
    }),
    ("set_cell_value nan", |wb| {
        wb.set_cell_value(DATA_SHEET, "A1", f64::NAN)
    }),
    ("set_cell_value long", |wb| {
        wb.set_cell_value(DATA_SHEET, "A1", "x".repeat(40_000))
    }),
    ("set_cell_formula long", |wb| {
        wb.set_cell_formula(DATA_SHEET, "A1", &"1".repeat(40_000))
    }),
    ("fill_formula", |wb| {
        wb.fill_formula(DATA_SHEET, "A1:B2", "A1")
    }),
    ("set_cell_values", |wb| {
        wb.set_cell_values(
            DATA_SHEET,
            vec![
                ("A1".into(), "fresh".into()),
                (WRONG_CELL.into(), "other".into()),
            ],
        )
    }),
    ("set_cell_values long", |wb| {
        wb.set_cell_values(
            DATA_SHEET,
            vec![
                ("A1".into(), "fresh".into()),
                ("A2".into(), "x".repeat(40_000).into()),
            ],
        )
    }),
    ("set_sheet_data", |wb| {
        wb.set_sheet_data(
            DATA_SHEET,
            vec![vec!["fresh".into()], vec![CellValue::Number(f64::NAN)]],
            1,
            1,
        )
    }),
    ("set_sheet_data edge", |wb| {
        wb.set_sheet_data(
            DATA_SHEET,
            vec![vec!["fresh".into(), "b".into()]],
            1,
            16_384,
        )
    }),
    ("set_row_values", |wb| {
        wb.set_row_values(DATA_SHEET, 0, 1, vec!["fresh".into()])
    }),
    ("set_sheet_data_buffer", |wb| {
        wb.set_sheet_data_buffer(DATA_SHEET, b"nonsense", "A1")
    }),
    ("set_cell_style cell", |wb| {
        wb.set_cell_style(DATA_SHEET, WRONG_CELL, 0)
    }),
    ("set_cell_style id", |wb| {
        wb.set_cell_style(DATA_SHEET, "A1", 9_999)
    }),
    ("add_style", |wb| {
        let mut style = custom_style();
        style.fill = Some(FillStyle {
            pattern: PatternType::Solid,
            fg_color: Some(StyleColor::Rgb("nope".into())),
            bg_color: None,
            gradient: None,
        });
        wb.add_style(&style).map(drop)
    }),
    ("add_style num_fmt", |wb| {
        let mut style = custom_style();
        style.num_fmt = Some(NumFmtStyle::Builtin(150));
        wb.add_style(&style).map(drop)
    }),
    ("merge_cells", |wb| wb.merge_cells(DATA_SHEET, "E3", "E4")),
    ("merge_cells cell", |wb| {
        wb.merge_cells(DATA_SHEET, "A20", WRONG_CELL)
    }),
    ("unmerge_cell", |wb| wb.unmerge_cell(DATA_SHEET, "Q1:Q2")),
    ("set_row_height", |wb| {
        wb.set_row_height(DATA_SHEET, 30, 1_000.0)
    }),
    ("set_row_height 0", |wb| {
        wb.set_row_height(DATA_SHEET, 0, 10.0)
    }),
    ("set_row_visible", |wb| {
        wb.set_row_visible(DATA_SHEET, 0, false)
    }),
    ("set_row_outline_level", |wb| {
        wb.set_row_outline_level(DATA_SHEET, 30, 9)
    }),
    ("set_row_style", |wb| wb.set_row_style(DATA_SHEET, 0, 0)),
    ("set_row_style id", |wb| {
        wb.set_row_style(DATA_SHEET, 1, 9_999)
    }),
    ("set_col_width", |wb| {
        wb.set_col_width(DATA_SHEET, "Z", 1_000.0)
    }),
    ("set_col_width col", |wb| {
        wb.set_col_width(DATA_SHEET, "1", 10.0)
    }),
    ("set_col_visible", |wb| {
        wb.set_col_visible(DATA_SHEET, "1", false)
    }),
    ("set_col_outline_level", |wb| {
        wb.set_col_outline_level(DATA_SHEET, "Z", 9)
    }),
    ("set_col_style", |wb| wb.set_col_style(DATA_SHEET, "1", 0)),
    ("set_cell_hyperlink", |wb| {
        wb.set_cell_hyperlink(
            DATA_SHEET,
            WRONG_CELL,
            HyperlinkType::External("https://e.com".into()),
            None,
            None,
        )
    }),
    ("set_cell_hyperlinks", |wb| {
        let good = HyperlinkType::External("https://e.com".into());
        let long = "x".repeat(3_000);
        wb.set_cell_hyperlinks(
            DATA_SHEET,
            &[
                ("Q1", good.clone(), None, None),
                ("Q2", good, None, Some(&long)),
            ],
        )
    }),
    ("set_panes", |wb| wb.set_panes(DATA_SHEET, "A1")),
    ("set_panes cell", |wb| wb.set_panes(DATA_SHEET, WRONG_CELL)),
    ("set_page_margins", |wb| {
        wb.set_page_margins(
            DATA_SHEET,
            &PageMarginsConfig {
                left: -1.0,
                ..Default::default()
            },
        )
    }),
    ("set_page_setup", |wb| {
        wb.set_page_setup(DATA_SHEET, None, None, Some(5), None, None)
    }),
    ("insert_page_break", |wb| {
        wb.insert_page_break(DATA_SHEET, 0)
    }),
    ("set_sheet_view_options", |wb| {
        wb.set_sheet_view_options(
            DATA_SHEET,
            &SheetViewOptions {
                show_gridlines: Some(false),
                zoom_scale: Some(5),
                ..Default::default()
            },
        )
    }),
    ("set_defined_name", |wb| {
        wb.set_defined_name("Bad Name", "1", None, None)
    }),
    ("set_defined_name value", |wb| {
        wb.set_defined_name("Fine", " ", None, None)
    }),
    ("set_defined_name scope", |wb| {
        wb.set_defined_name("Fine", "1", Some("Nope"), None)
    }),
    ("delete_defined_name", |wb| {
        wb.delete_defined_name("Nope", None)
    }),
    ("set_sheet_visibility", |wb| {
        wb.set_sheet_visibility("Nope", SheetVisibility::Hidden)
    }),
    ("add_table overlap", |wb| {
        wb.add_table(DATA_SHEET, &table("Fresh", "H2:J3", &["a", "b", "c"]))
    }),
    ("add_table name", |wb| {
        wb.add_table(NOTES_SHEET, &table("A1", "H2:J3", &["a", "b", "c"]))
    }),
    ("delete_table", |wb| wb.delete_table(DATA_SHEET, "Nope")),
    ("add_data_validation", |wb| {
        wb.add_data_validation(
            DATA_SHEET,
            &DataValidationConfig::whole_number("nope", 1, 2),
        )
    }),
    ("set_conditional_format", |wb| {
        wb.set_conditional_format(DATA_SHEET, "A1:A4", &[cf("FF112233"), cf("nope")])
    }),
    ("set_conditional_format ref", |wb| {
        wb.set_conditional_format(DATA_SHEET, "nope!", &[cf("FF112233")])
    }),
    ("add_form_control", |wb| {
        wb.add_form_control(DATA_SHEET, FormControlConfig::button(WRONG_CELL, "x"))
    }),
    ("delete_form_control", |wb| {
        wb.delete_form_control(DATA_SHEET, 77)
    }),
    ("add_comment", |wb| {
        wb.add_comment(
            NOTES_SHEET,
            &CommentConfig {
                cell: WRONG_CELL.into(),
                author: "New".into(),
                text: "x".into(),
            },
        )
    }),
    ("remove_comment", |wb| {
        wb.remove_comment(NOTES_SHEET, WRONG_CELL)
    }),
    ("add_threaded_comment parent", |wb| {
        wb.add_threaded_comment(
            NOTES_SHEET,
            "Q9",
            &ThreadedCommentInput {
                author: "New".into(),
                text: "x".into(),
                parent_id: Some("nope".into()),
            },
        )
        .map(drop)
    }),
    ("delete_threaded_comment", |wb| {
        wb.delete_threaded_comment(NOTES_SHEET, "nope")
    }),
    ("resolve_threaded_comment", |wb| {
        wb.resolve_threaded_comment(NOTES_SHEET, "nope", true)
    }),
    ("add_sparkline", |wb| {
        wb.add_sparkline(DATA_SHEET, &SparklineConfig::new("Data!B2:B4", "nope"))
    }),
    ("remove_sparkline", |wb| {
        wb.remove_sparkline(DATA_SHEET, "Q77")
    }),
    ("add_chart", |wb| {
        wb.add_chart(DRAWING_SHEET, "A1", WRONG_CELL, &chart())
    }),
    ("add_chart series", |wb| {
        wb.add_chart(
            NOTES_SHEET,
            "A1",
            "B9",
            &ChartConfig {
                chart_type: ChartType::StockHLC,
                ..chart()
            },
        )
    }),
    ("add_image", |wb| {
        wb.add_image(DRAWING_SHEET, &image(WRONG_CELL))
    }),
    ("add_image new", |wb| {
        wb.add_image(NOTES_SHEET, &image(WRONG_CELL))
    }),
    ("delete_chart", |wb| wb.delete_chart(DRAWING_SHEET, "Q77")),
    ("delete_picture", |wb| {
        wb.delete_picture(DRAWING_SHEET, "Q77")
    }),
    ("add_pivot_table", |wb| {
        wb.add_pivot_table(&pivot("A1:B4", "Nope"))
    }),
    ("add_pivot_table range", |wb| {
        wb.add_pivot_table(&pivot("A1", "Region"))
    }),
    ("delete_pivot_table", |wb| wb.delete_pivot_table("Nope")),
    ("add_slicer table", |wb| {
        wb.add_slicer(DATA_SHEET, &slicer("S", "Q1", "Nope", "a"))
    }),
    ("add_slicer cell", |wb| {
        let table = wb.get_tables(DATA_SHEET)?.remove(0);
        wb.add_slicer(
            DATA_SHEET,
            &slicer("S", WRONG_CELL, &table.name, &table.columns[0]),
        )
    }),
    ("delete_slicer", |wb| wb.delete_slicer(DATA_SHEET, "Nope")),
    ("new_sheet", |wb| wb.new_sheet(DATA_SHEET).map(drop)),
    ("delete_sheet", |wb| wb.delete_sheet(PIVOT_SHEET)),
    ("set_sheet_name", |wb| wb.set_sheet_name(DATA_SHEET, "a:b")),
    ("copy_sheet", |wb| {
        wb.copy_sheet(DATA_SHEET, "Fresh").map(drop)
    }),
    ("copy_sheet pivot", |wb| {
        wb.copy_sheet(PIVOT_SHEET, "Fresh").map(drop)
    }),
    ("copy_sheet name", |wb| {
        wb.copy_sheet(NOTES_SHEET, "a:b").map(drop)
    }),
    ("try_set_custom_property", |wb| {
        wb.try_set_custom_property("Rate", CustomPropertyValue::Float(f64::NAN))
    }),
    ("set_active_sheet", |wb| wb.set_active_sheet("Nope")),
    ("insert_rows", |wb| wb.insert_rows(DATA_SHEET, 1, 1_048_570)),
    ("insert_cols", |wb| wb.insert_cols(DATA_SHEET, "A", 16_380)),
    ("remove_rows", |wb| wb.remove_rows(DATA_SHEET, 1, 1)),
    ("remove_cols", |wb| wb.remove_cols(DATA_SHEET, "H", 3)),
    ("duplicate_row", |wb| wb.duplicate_row(DATA_SHEET, 77)),
];

/// A save copies an unchanged sheet from its source and writes a changed one from
/// its model, so the first round finds a sheet that is written again without need
/// and the second one a model that a call changed before it failed.
#[test]
fn a_failed_call_leaves_the_workbook_as_it_was() {
    let input = rich_workbook();
    for (mode, options) in modes() {
        let open = || Workbook::open_from_buffer_with_options(&input, &options).unwrap();
        let before = saved(&open());
        for (name, edit) in FAILING {
            assert_refused(&format!("{mode} {name}"), open(), &before, *edit);
        }
    }

    let changed = || {
        let mut wb = Workbook::open_from_buffer(&input).unwrap();
        for sheet in [DATA_SHEET, NOTES_SHEET, DRAWING_SHEET, PIVOT_SHEET] {
            wb.set_cell_value(sheet, "T40", "changed").unwrap();
        }
        wb
    };
    let before = saved(&changed());
    for (name, edit) in FAILING {
        assert_refused(name, changed(), &before, *edit);
    }
}

/// A sheet with a shared formula in each of the cells A1 and B1, which A2 and B2
/// share. The text of the second is over the formula limit of opened files.
fn workbook_with_long_shared_formula() -> Workbook {
    let long = format!("&quot;{}&quot;", "z".repeat(32_767));
    let master = |column: &str, group: u32, text: &str| {
        format!("<c r=\"{column}1\"><f t=\"shared\" ref=\"{column}1:{column}2\" si=\"{group}\">{text}</f></c>")
    };
    let sheet = format!(
        concat!(
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>",
            "<row r=\"1\">{}{}</row><row r=\"2\"><c r=\"A2\"><f t=\"shared\" si=\"0\"/></c>",
            "<c r=\"B2\"><f t=\"shared\" si=\"1\"/></c></row></sheetData></worksheet>"
        ),
        master("A", 0, "C1"),
        master("B", 1, &long),
    );
    let new = Workbook::new().save_to_buffer().unwrap();
    let bytes = with_part(&new, "xl/worksheets/sheet1.xml", sheet);
    Workbook::open_from_buffer(&bytes).unwrap()
}

/// The other cells of the group would have to get the long text. The date style,
/// the strings and the other header cell came first.
#[test]
fn a_shared_formula_that_cannot_be_replaced_leaves_no_trace() {
    let edits: [(&str, Edit); 5] = [
        ("date", |wb| {
            wb.set_cell_value("Sheet1", "B1", CellValue::Date(45_000.0))
        }),
        ("text", |wb| wb.set_cell_value("Sheet1", "B1", "fresh")),
        ("cells", |wb| {
            let date = ("B1".to_string(), CellValue::Date(45_000.0));
            wb.set_cell_values("Sheet1", vec![("A1".into(), "fresh".into()), date])
        }),
        ("rows", |wb| {
            wb.set_sheet_data("Sheet1", vec![vec!["fresh".into(), "other".into()]], 1, 1)
        }),
        ("table", |wb| {
            wb.add_table("Sheet1", &table("Fresh", "A1:B3", &["First", "Second"]))
        }),
    ];
    let before = saved(&workbook_with_long_shared_formula());
    for (name, edit) in edits {
        let error = assert_refused(name, workbook_with_long_shared_formula(), &before, edit);
        assert!(
            matches!(error, Error::ResourceLimitExceeded { .. }),
            "{name}: {error}"
        );
    }
}

/// The list of sparklines can be read without the cells, but not changed.
#[test]
fn a_sparkline_of_an_unreadable_sheet_stays() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", 1.0).unwrap();
    wb.add_sparkline("Sheet1", &SparklineConfig::new("Sheet1!A1:B1", "C1"))
        .unwrap();
    let sheet = "xl/worksheets/sheet1.xml";
    let bytes = replaced_once(
        &wb.save_to_buffer().unwrap(),
        sheet,
        r#"<row r="1""#,
        r#"<row r="x""#,
    );
    let mut wb = Workbook::open_from_buffer(&bytes).unwrap();
    wb.remove_sparkline("Sheet1", "C1").unwrap_err();
    assert_eq!(wb.get_sparklines("Sheet1").unwrap().len(), 1);
}
