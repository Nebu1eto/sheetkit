//! Conditional formats, data validation, page setup, hyperlinks and SVG
//! output: arguments are checked before anything changes, and stored values
//! read back with the meaning the file format gives them.

mod support;

use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::hyperlink::{CellHyperlink, HyperlinkType};
use sheetkit_core::page_layout::Orientation;
use sheetkit_core::render::RenderOptions;
use sheetkit_core::style::{
    BorderLineStyle, BorderSideStyle, BorderStyle, FillStyle, FontStyle, PatternType, Style,
    StyleColor,
};
use sheetkit_core::validation::{DataValidationConfig, ValidationOperator, ValidationType};
use sheetkit_core::workbook::Workbook;
use support::package::replaced;

const SHEET: &str = "Sheet1";
const SHEET_PART: &str = "xl/worksheets/sheet1.xml";

/// Save, replace `from` by `to` in one part, and open the result.
fn reopen_with(workbook: &Workbook, part: &str, from: &str, to: &str) -> Workbook {
    let saved = workbook.save_to_buffer().unwrap();
    Workbook::open_from_buffer(&replaced(&saved, part, from, to)).unwrap()
}

fn link(target: &str) -> HyperlinkType {
    HyperlinkType::External(target.to_string())
}

#[test]
fn streamed_rows_survive_rejected_presentation_edits() {
    let mut workbook = Workbook::new();
    let mut writer = workbook.new_stream_writer("Big").unwrap();
    for row in 1..=3 {
        writer.write_row(row, &[CellValue::from("text")]).unwrap();
    }
    workbook.apply_stream_writer(writer).unwrap();

    let entries = [("A1", link("https://example.com"), None, None)];
    let outcomes: [(&str, Result<()>); 4] = [
        (
            "set_conditional_format",
            workbook.set_conditional_format("Big", "A1:A3", &[]),
        ),
        (
            "set_cell_hyperlink",
            workbook.set_cell_hyperlink("Big", "A1", link("https://example.com"), None, None),
        ),
        (
            "set_cell_hyperlinks",
            workbook.set_cell_hyperlinks("Big", &entries),
        ),
        (
            "delete_cell_hyperlink",
            workbook.delete_cell_hyperlink("Big", "A1"),
        ),
    ];
    for (operation, outcome) in outcomes {
        assert!(
            matches!(&outcome, Err(Error::StreamedSheetMutation { sheet }) if sheet == "Big"),
            "{operation}: {outcome:?}"
        );
    }
    // Invalid references must not discard the rows either.
    assert!(workbook.set_conditional_format("Big", "bad!", &[]).is_err());
    assert!(workbook
        .set_cell_hyperlink("Big", "!!", link("https://example.com"), None, None)
        .is_err());

    let reopened = Workbook::open_from_buffer(&workbook.save_to_buffer().unwrap()).unwrap();
    assert_eq!(reopened.get_rows("Big").unwrap().len(), 3);
}

#[test]
fn validation_ranges_follow_the_conditional_format_rules() {
    let mut workbook = Workbook::new();
    for sqref in [
        "",
        "ZZZZ9999999999",
        "1A",
        "Sheet2!A1",
        "A1:B2:C3",
        "A<1",
        "A",
    ] {
        let error = workbook
            .add_data_validation(SHEET, &DataValidationConfig::whole_number(sqref, 1, 2))
            .unwrap_err();
        assert!(
            matches!(error, Error::InvalidReference { .. }),
            "{sqref:?}: {error:?}"
        );
    }
    assert!(workbook.get_data_validations(SHEET).unwrap().is_empty());

    for sqref in ["A:A", "B1:B3 D5"] {
        workbook
            .add_data_validation(SHEET, &DataValidationConfig::whole_number(sqref, 1, 2))
            .unwrap();
    }
    let stored: Vec<String> = workbook
        .get_data_validations(SHEET)
        .unwrap()
        .into_iter()
        .map(|rule| rule.sqref)
        .collect();
    assert_eq!(stored, ["A1:A1048576", "B1:B3 D5"]);

    workbook.remove_data_validation(SHEET, "A:A").unwrap();
    assert_eq!(workbook.get_data_validations(SHEET).unwrap().len(), 1);
}

#[test]
fn a_validation_without_an_operator_reads_as_between_and_can_be_added_again() {
    let mut workbook = Workbook::new();
    workbook
        .add_data_validation(SHEET, &DataValidationConfig::whole_number("A1", 1, 10))
        .unwrap();
    workbook
        .add_data_validation(SHEET, &DataValidationConfig::dropdown("B1", &["x", "y"]))
        .unwrap();
    let mut reopened = reopen_with(&workbook, SHEET_PART, r#" operator="between""#, "");

    let rules = reopened.get_data_validations(SHEET).unwrap();
    assert_eq!(rules[0].validation_type, ValidationType::Whole);
    assert_eq!(rules[0].operator, Some(ValidationOperator::Between));
    assert_eq!(rules[1].validation_type, ValidationType::List);
    assert_eq!(rules[1].operator, None);
    for rule in &rules {
        reopened.add_data_validation(SHEET, rule).unwrap();
    }
}

fn fit_to_page(workbook: &Workbook) -> Option<bool> {
    let sheet = workbook.worksheet_xml_ref(SHEET).unwrap();
    sheet
        .sheet_pr
        .as_ref()?
        .page_set_up_pr
        .as_ref()?
        .fit_to_page
}

#[test]
fn fit_to_page_counts_switch_the_fit_to_page_flag() {
    for (width, height) in [(Some(1), None), (None, Some(2)), (Some(1), Some(0))] {
        let mut workbook = Workbook::new();
        workbook
            .set_page_setup(SHEET, None, None, None, width, height)
            .unwrap();
        let mut reopened = Workbook::open_from_buffer(&workbook.save_to_buffer().unwrap()).unwrap();
        assert_eq!(fit_to_page(&reopened), Some(true), "{width:?} {height:?}");

        // Unrelated options leave the flag alone, and a count wins over a scale
        // of the same call; counts of 0 remove the flag.
        let landscape = Some(Orientation::Landscape);
        reopened
            .set_page_setup(SHEET, landscape, None, None, None, None)
            .unwrap();
        assert_eq!(fit_to_page(&reopened), Some(true));
        reopened
            .set_page_setup(SHEET, None, None, Some(50), width, height)
            .unwrap();
        assert_eq!(fit_to_page(&reopened), Some(true));
        reopened
            .set_page_setup(SHEET, None, None, None, Some(0), Some(0))
            .unwrap();
        assert!(reopened
            .worksheet_xml_ref(SHEET)
            .unwrap()
            .sheet_pr
            .is_none());
    }
}

#[test]
fn a_scale_without_counts_takes_effect_again() {
    let mut workbook = Workbook::new();
    workbook
        .set_page_setup(SHEET, None, None, None, Some(1), Some(0))
        .unwrap();
    workbook
        .set_page_setup(SHEET, None, None, Some(80), None, None)
        .unwrap();
    let mut reopened = Workbook::open_from_buffer(&workbook.save_to_buffer().unwrap()).unwrap();
    assert_eq!(fit_to_page(&reopened), None);
    // The counts stay stored and apply again with the next one that is set.
    let details = reopened.get_page_setup_details(SHEET).unwrap();
    assert_eq!(details, (Some(80), Some(1), Some(0)));
    reopened
        .set_page_setup(SHEET, None, None, None, Some(2), None)
        .unwrap();
    assert_eq!(fit_to_page(&reopened), Some(true));
}

#[test]
fn clearing_the_fit_to_page_flag_keeps_other_sheet_properties() {
    let mut workbook = Workbook::new();
    workbook
        .set_page_setup(SHEET, None, None, None, Some(1), Some(1))
        .unwrap();
    let mut reopened = reopen_with(
        &workbook,
        SHEET_PART,
        "<pageSetUpPr ",
        r#"<tabColor rgb="FF00FF00"/><pageSetUpPr autoPageBreaks="0" "#,
    );
    reopened
        .set_page_setup(SHEET, None, None, None, Some(0), Some(0))
        .unwrap();
    assert_eq!(fit_to_page(&reopened), None);
    let sheet_pr = reopened.worksheet_xml_ref(SHEET).unwrap().sheet_pr.clone();
    let sheet_pr = sheet_pr.unwrap();
    assert_eq!(sheet_pr.tab_color.unwrap().rgb.as_deref(), Some("FF00FF00"));
    assert_eq!(
        sheet_pr.page_set_up_pr.unwrap().auto_page_breaks,
        Some(false)
    );
}

#[test]
fn page_scale_must_be_a_percentage_excel_accepts() {
    let mut workbook = Workbook::new();
    for scale in [0, 9, 401, 5000] {
        let error = workbook
            .set_page_setup(SHEET, None, None, Some(scale), Some(1), None)
            .unwrap_err();
        assert!(
            matches!(error, Error::InvalidArgument(_)),
            "{scale}: {error:?}"
        );
    }
    let unchanged = workbook.get_page_setup_details(SHEET).unwrap();
    assert_eq!(unchanged, (None, None, None));
    for scale in [10, 400] {
        workbook
            .set_page_setup(SHEET, None, None, Some(scale), None, None)
            .unwrap();
        assert_eq!(
            workbook.get_page_setup_details(SHEET).unwrap().0,
            Some(scale)
        );
    }
}

#[test]
fn mail_links_are_recognized_in_any_letter_case() {
    let mut workbook = Workbook::new();
    let mail = HyperlinkType::Email("MAILTO:user@example.com".to_string());
    workbook
        .set_cell_hyperlink(SHEET, "A1", mail.clone(), None, None)
        .unwrap();
    let reopened = Workbook::open_from_buffer(&workbook.save_to_buffer().unwrap()).unwrap();
    let info = reopened.get_cell_hyperlink(SHEET, "A1").unwrap().unwrap();
    assert_eq!(info.link_type, mail);
}

#[test]
fn the_location_of_an_external_link_is_part_of_its_target() {
    for (target, expected) in [
        ("https://example.com/a", "https://example.com/a#part"),
        ("https://example.com/a#part", "https://example.com/a#part"),
    ] {
        let mut workbook = Workbook::new();
        workbook
            .set_cell_hyperlink(SHEET, "A1", link(target), None, None)
            .unwrap();
        let reopened = reopen_with(
            &workbook,
            SHEET_PART,
            "<hyperlink ",
            r#"<hyperlink location="part" "#,
        );
        let info = reopened.get_cell_hyperlink(SHEET, "A1").unwrap().unwrap();
        assert_eq!(info.link_type, link(expected));
    }
}

/// Every link of the sheet as (reference, target or location, display).
fn stored_links(workbook: &Workbook) -> Vec<(String, HyperlinkType, Option<String>)> {
    let sheet = workbook.worksheet_xml_ref(SHEET).unwrap();
    let links = sheet.hyperlinks.as_ref().unwrap();
    links
        .hyperlinks
        .iter()
        .map(|stored| {
            let info = workbook
                .get_cell_hyperlink(SHEET, &stored.reference)
                .unwrap()
                .unwrap();
            (stored.reference.clone(), info.link_type, info.display)
        })
        .collect()
}

#[test]
fn setting_links_together_equals_setting_them_one_by_one() {
    let base = || {
        let mut workbook = Workbook::new();
        for (cell, target) in [
            ("A1", "https://old.example/1"),
            ("B2", "https://kept.example"),
        ] {
            workbook
                .set_cell_hyperlink(SHEET, cell, link(target), None, None)
                .unwrap();
        }
        workbook
    };
    let entries: [CellHyperlink<'_>; 5] = [
        ("C3", link("https://new.example/1"), Some("one"), None),
        ("$a$1", link("https://new.example/2"), None, Some("tip")),
        (
            "D4:E5",
            HyperlinkType::Internal("Sheet1!A1".into()),
            None,
            None,
        ),
        ("c3", link("https://new.example/3"), Some("two"), None),
        (
            "F6",
            HyperlinkType::Email("mailto:a@example.com".into()),
            None,
            None,
        ),
    ];

    let mut together = base();
    together.set_cell_hyperlinks(SHEET, &entries).unwrap();
    let mut one_by_one = base();
    for (cell, target, display, tooltip) in entries.clone() {
        one_by_one
            .set_cell_hyperlink(SHEET, cell, target, display, tooltip)
            .unwrap();
    }
    let reopen = |workbook: &Workbook| {
        let saved = workbook.save_to_buffer().unwrap();
        support::package::assert_package_consistent(&saved);
        Workbook::open_from_buffer(&saved).unwrap()
    };
    let links = stored_links(&reopen(&together));
    assert_eq!(links.len(), 5);
    assert_eq!(links, stored_links(&reopen(&one_by_one)));

    // One invalid entry leaves every link as it was.
    let mut invalid = entries.to_vec();
    invalid.push(("not a cell", link("https://example.com"), None, None));
    assert!(together.set_cell_hyperlinks(SHEET, &invalid).is_err());
    assert_eq!(stored_links(&together), links);
}

/// The fastest of three runs that add `count` links to a new workbook.
fn fastest_link_run(count: u32) -> Duration {
    let cells: Vec<String> = (1..=count).map(|row| format!("A{row}")).collect();
    let entries: Vec<CellHyperlink<'_>> = cells
        .iter()
        .map(|cell| (cell.as_str(), link("https://example.com"), None, None))
        .collect();
    (0..3)
        .map(|_| {
            let mut workbook = Workbook::new();
            let started = Instant::now();
            workbook.set_cell_hyperlinks(SHEET, &entries).unwrap();
            started.elapsed()
        })
        .min()
        .unwrap()
}

#[test]
fn many_links_are_set_in_about_linear_time() {
    let small = fastest_link_run(4_000);
    let large = fastest_link_run(16_000);
    // Four times the links: 4 when linear, 16 when quadratic.
    assert!(
        large < small * 9,
        "4,000 links: {small:?}, 16,000 links: {large:?}"
    );
}

#[test]
fn svg_output_applies_theme_tints() {
    let mut workbook = Workbook::new();
    let side = || {
        Some(BorderSideStyle {
            style: BorderLineStyle::Thin,
            color: Some(StyleColor::Theme(6)),
        })
    };
    let style = Style {
        font: Some(FontStyle {
            color: Some(StyleColor::Theme(5)),
            ..Default::default()
        }),
        fill: Some(FillStyle {
            pattern: PatternType::Solid,
            fg_color: Some(StyleColor::Theme(4)),
            bg_color: None,
            gradient: None,
        }),
        border: Some(BorderStyle {
            left: side(),
            right: side(),
            top: side(),
            bottom: side(),
            diagonal: None,
        }),
        ..Default::default()
    };
    let style_id = workbook.add_style(&style).unwrap();
    workbook.set_cell_value(SHEET, "A1", "text").unwrap();
    workbook.set_cell_style(SHEET, "A1", style_id).unwrap();

    let mut workbook = workbook;
    for (theme, tint) in [(4, 0.8), (5, -0.25), (6, 0.4)] {
        workbook = reopen_with(
            &workbook,
            "xl/styles.xml",
            &format!(r#"theme="{theme}""#),
            &format!(r#"theme="{theme}" tint="{tint}""#),
        );
    }
    let options = RenderOptions {
        sheet_name: SHEET.to_string(),
        show_gridlines: false,
        show_headers: false,
        ..RenderOptions::default()
    };
    let svg = workbook.render_to_svg(&options).unwrap();
    let hex = |theme, tint| {
        let argb = workbook.get_theme_color(theme, Some(tint)).unwrap();
        format!("\"#{}\"", &argb[2..])
    };
    assert_eq!(hex(4, 0.8), "\"#DAE3F3\"");
    let count =
        |attribute: &str, color: String| svg.matches(&format!("{attribute}={color}")).count();
    assert_eq!(count("fill", hex(4, 0.8)), 1, "{svg}");
    assert_eq!(count("fill", hex(5, -0.25)), 1, "{svg}");
    assert_eq!(count("stroke", hex(6, 0.4)), 4, "{svg}");
}
