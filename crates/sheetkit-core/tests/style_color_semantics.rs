//! Colors, style deduplication, differential formats, and the date-style table.

mod support;

use std::time::{Duration, Instant};

use sheetkit_core::color::parse_argb;
use sheetkit_core::conditional::{
    CfValueType, ConditionalFormatRule, ConditionalFormatType, ConditionalStyle,
};
use sheetkit_core::error::{Error, Result};
use sheetkit_core::style::{
    add_style, compute_style_is_date, get_style, AlignmentStyle, BorderLineStyle, BorderSideStyle,
    BorderStyle, FillStyle, FontStyle, GradientFillStyle, GradientStop, GradientType, NumFmtStyle,
    PatternType, Style, StyleColor,
};
use sheetkit_core::workbook::Workbook;
use sheetkit_xml::styles::{parse_stylesheet_xml, StyleSheet};
use support::package::{part_text, with_part};

const STYLES: &str = "xl/styles.xml";
const SHEET: &str = "xl/worksheets/sheet1.xml";

fn rgb(value: &str) -> StyleColor {
    StyleColor::Rgb(value.to_string())
}

fn solid(color: &str) -> FillStyle {
    FillStyle {
        pattern: PatternType::Solid,
        fg_color: Some(rgb(color)),
        bg_color: None,
        gradient: None,
    }
}

fn gradient(color: &str) -> FillStyle {
    FillStyle {
        pattern: PatternType::None,
        fg_color: None,
        bg_color: None,
        gradient: Some(GradientFillStyle {
            gradient_type: GradientType::Linear,
            degree: Some(90.0),
            left: None,
            right: None,
            top: None,
            bottom: None,
            stops: vec![GradientStop {
                position: 0.0,
                color: rgb(color),
            }],
        }),
    }
}

fn thin(color: Option<&str>) -> Option<BorderSideStyle> {
    Some(BorderSideStyle {
        style: BorderLineStyle::Thin,
        color: color.map(rgb),
    })
}

fn rule(
    rule_type: ConditionalFormatType,
    format: Option<ConditionalStyle>,
) -> ConditionalFormatRule {
    ConditionalFormatRule {
        rule_type,
        format,
        priority: None,
        stop_if_true: false,
    }
}

fn styled_rule(format: ConditionalStyle) -> ConditionalFormatRule {
    rule(ConditionalFormatType::DuplicateValues, Some(format))
}

fn fill_rule(fill: FillStyle) -> ConditionalFormatRule {
    styled_rule(ConditionalStyle {
        fill: Some(fill),
        ..Default::default()
    })
}

fn data_bar(color: &str) -> ConditionalFormatRule {
    rule(
        ConditionalFormatType::DataBar {
            min_type: CfValueType::Min,
            min_value: None,
            max_type: CfValueType::Max,
            max_value: None,
            color: color.to_string(),
            show_value: true,
        },
        None,
    )
}

fn color_scale(min: &str, mid: Option<Option<&str>>, max: &str) -> ConditionalFormatRule {
    rule(
        ConditionalFormatType::ColorScale {
            min_type: CfValueType::Min,
            min_value: None,
            min_color: min.to_string(),
            mid_type: mid.map(|_| CfValueType::Percentile),
            mid_value: mid.map(|_| "50".to_string()),
            mid_color: mid.flatten().map(str::to_string),
            max_type: CfValueType::Max,
            max_value: None,
            max_color: max.to_string(),
        },
        None,
    )
}

fn set_rule(rule: ConditionalFormatRule) -> Result<Workbook> {
    let mut wb = Workbook::new();
    wb.set_conditional_format("Sheet1", "A1:A9", &[rule])?;
    Ok(wb)
}

/// Save a workbook with one rule and return its stylesheet and sheet XML.
fn saved(rule: ConditionalFormatRule) -> (String, String) {
    let bytes = set_rule(rule).unwrap().save_to_buffer().unwrap();
    (part_text(&bytes, STYLES), part_text(&bytes, SHEET))
}

/// The only rule format of a workbook whose single dxf is `dxf`.
fn read_dxf(dxf: &str) -> ConditionalStyle {
    let placeholder = fill_rule(solid("FF000000"));
    let bytes = set_rule(placeholder).unwrap().save_to_buffer().unwrap();
    let styles = part_text(&bytes, STYLES);
    let start = styles.find("<dxfs").unwrap();
    let end = styles.find("</dxfs>").unwrap();
    let styles = format!(
        "{}<dxfs count=\"1\"><dxf>{dxf}</dxf>{}",
        &styles[..start],
        &styles[end..]
    );
    let wb = Workbook::open_from_buffer(&with_part(&bytes, STYLES, styles)).unwrap();
    let mut formats = wb.get_conditional_formats("Sheet1").unwrap();
    formats.remove(0).1.remove(0).format.unwrap()
}

fn dxf_count(wb: &mut Workbook) -> usize {
    let styles = part_text(&wb.save_to_buffer().unwrap(), STYLES);
    let sheet = parse_stylesheet_xml(&styles).unwrap();
    sheet.dxfs.map_or(0, |dxfs| dxfs.dxfs.len())
}

/// A stylesheet whose font, border and cell format lists end with the given
/// elements after the default ones.
fn stylesheet(num_fmts: &str, font: &str, border: &str, xfs: &str) -> StyleSheet {
    parse_stylesheet_xml(&format!(
        r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <numFmts>{num_fmts}</numFmts>
        <fonts><font/>{font}</fonts>
        <fills><fill><patternFill patternType="none"/></fill></fills>
        <borders><border/>{border}</borders>
        <cellXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>{xfs}</cellXfs>
        </styleSheet>"#
    ))
    .unwrap()
}

fn assert_invalid<T: std::fmt::Debug>(result: Result<T>) {
    assert!(
        matches!(result, Err(Error::InvalidArgument(_))),
        "{result:?}"
    );
}

#[test]
fn argb_values_are_normalized_or_rejected() {
    for (input, expected) in [
        ("638EC6", "FF638EC6"),
        ("#638ec6", "FF638EC6"),
        ("80638ec6", "80638EC6"),
        ("#80638EC6", "80638EC6"),
    ] {
        assert_eq!(parse_argb(input).unwrap(), expected);
    }
    for input in [
        "",
        "#",
        "red",
        "#GGG",
        "#FFF",
        "##FF0000",
        "FF00000",
        "GG0000",
        "+F0000",
        "\u{e9}0000",
        "FF0000 ",
    ] {
        match parse_argb(input) {
            Err(Error::InvalidArgument(message)) => assert_eq!(
                message,
                format!("invalid colour '{input}': expected RRGGBB or AARRGGBB hex")
            ),
            other => panic!("{input}: {other:?}"),
        }
    }
}

#[test]
fn style_colors_are_normalized() {
    let mut sheet = StyleSheet::default();
    let id = add_style(
        &mut sheet,
        &Style {
            font: Some(FontStyle {
                color: Some(rgb("#638ec6")),
                ..Default::default()
            }),
            fill: Some(solid("#638EC6")),
            border: Some(BorderStyle {
                left: thin(Some("638EC6")),
                ..Default::default()
            }),
            ..Default::default()
        },
    )
    .unwrap();
    let style = get_style(&sheet, id).unwrap();
    let expected = Some(rgb("FF638EC6"));
    assert_eq!(style.font.unwrap().color, expected);
    assert_eq!(style.fill.unwrap().fg_color, expected);
    assert_eq!(style.border.unwrap().left.unwrap().color, expected);
}

#[test]
fn invalid_style_colors_are_rejected_without_a_change() {
    let font = FontStyle {
        color: Some(rgb("red")),
        ..Default::default()
    };
    let border = BorderStyle {
        diagonal: thin(Some("red")),
        ..Default::default()
    };
    let mut background = solid("FF0000");
    background.bg_color = Some(rgb("red"));
    let styles = [
        Style {
            font: Some(font),
            ..Default::default()
        },
        Style {
            fill: Some(solid("red")),
            ..Default::default()
        },
        Style {
            fill: Some(background),
            ..Default::default()
        },
        Style {
            fill: Some(gradient("red")),
            ..Default::default()
        },
        Style {
            font: Some(FontStyle::default()),
            num_fmt: Some(NumFmtStyle::Custom("0.000".to_string())),
            border: Some(border),
            ..Default::default()
        },
    ];
    let mut sheet = StyleSheet::default();
    for style in &styles {
        assert_invalid(add_style(&mut sheet, style));
    }
    assert_eq!(sheet, StyleSheet::default());
}

#[test]
fn conditional_colors_are_normalized() {
    let (_, sheet) = saved(data_bar("#638EC6"));
    assert!(sheet.contains(r#"<color rgb="FF638EC6"/>"#), "{sheet}");
    let (_, sheet) = saved(color_scale("#f8696b", Some(Some("FFEB84")), "#63BE7B"));
    for color in ["FFF8696B", "FFFFEB84", "FF63BE7B"] {
        assert!(
            sheet.contains(&format!(r#"<color rgb="{color}"/>"#)),
            "{sheet}"
        );
    }
}

#[test]
fn invalid_conditional_colors_are_rejected_without_a_change() {
    let mut bad_background = solid("FF0000");
    bad_background.bg_color = Some(rgb("red"));
    for bad in [
        data_bar("red"),
        data_bar(""),
        color_scale("", None, ""),
        color_scale("FF0000", None, "red"),
        color_scale("FF0000", Some(None), "00FF00"),
        color_scale("FF0000", Some(Some("red")), "00FF00"),
        fill_rule(solid("red")),
        fill_rule(bad_background),
        fill_rule(gradient("red")),
        styled_rule(ConditionalStyle {
            font: Some(FontStyle {
                color: Some(rgb("red")),
                ..Default::default()
            }),
            ..Default::default()
        }),
        styled_rule(ConditionalStyle {
            border: Some(BorderStyle {
                top: thin(Some("red")),
                ..Default::default()
            }),
            ..Default::default()
        }),
    ] {
        let mut wb = Workbook::new();
        // The valid first rule must not be kept either.
        let rules = [fill_rule(solid("00FF00")), bad];
        assert_invalid(wb.set_conditional_format("Sheet1", "A1:A9", &rules));
        assert!(wb.get_conditional_formats("Sheet1").unwrap().is_empty());
        assert_eq!(dxf_count(&mut wb), 0);
    }
}

#[test]
fn invalid_colors_in_a_file_survive_a_rewrite() {
    let mut wb = Workbook::new();
    wb.add_style(&Style {
        fill: Some(solid("FF123456")),
        ..Default::default()
    })
    .unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let styles = part_text(&bytes, STYLES).replace("FF123456", "#123456");
    let mut wb = Workbook::open_from_buffer(&with_part(&bytes, STYLES, styles)).unwrap();
    wb.add_style(&Style {
        fill: Some(solid("FF654321")),
        ..Default::default()
    })
    .unwrap();
    let styles = part_text(&wb.save_to_buffer().unwrap(), STYLES);
    assert!(styles.contains(r##"rgb="#123456""##), "{styles}");
}

#[test]
fn dxf_font_flags_are_read_by_value() {
    let format = read_dxf(r#"<font><b/><i val="0"/><strike val="0"/><u val="none"/></font>"#);
    let font = format.font.unwrap();
    assert!(font.bold);
    assert!(!font.italic);
    assert!(!font.strikethrough);
    assert!(!font.underline);
    let format = read_dxf(r#"<font><u val="double"/></font>"#);
    assert!(format.font.unwrap().underline);
}

#[test]
fn dxf_solid_fill_uses_the_background_color() {
    let (styles, _) = saved(fill_rule(solid("#FFFF00")));
    assert!(
        styles.contains(
            r#"<patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor rgb="FFFFFF00"/>"#
        ),
        "{styles}"
    );

    // Excel writes a solid highlight without a pattern type.
    for (xml, expected) in [
        (r#"<bgColor rgb="FF00FF00"/>"#, "FF00FF00"),
        (r#"<fgColor rgb="FF0000FF"/>"#, "FF0000FF"),
        (
            r#"<fgColor rgb="FF0000FF"/><bgColor rgb="FF00FF00"/>"#,
            "FF00FF00",
        ),
    ] {
        for attribute in ["", r#" patternType="solid""#] {
            let dxf = format!("<fill><patternFill{attribute}>{xml}</patternFill></fill>");
            let fill = read_dxf(&dxf).fill.unwrap();
            assert_eq!(fill.pattern, PatternType::Solid);
            assert_eq!(fill.fg_color, Some(rgb(expected)), "{dxf}");
        }
    }
}

#[test]
fn dxf_keeps_an_explicit_background_and_pattern_fills() {
    let mut fill = solid("FF0000");
    fill.bg_color = Some(rgb("0000FF"));
    let (styles, _) = saved(fill_rule(fill));
    assert!(
        styles.contains(r#"<fgColor rgb="FFFF0000"/><bgColor rgb="FF0000FF"/>"#),
        "{styles}"
    );
    let mut fill = solid("FF0000");
    fill.pattern = PatternType::Gray125;
    let wb = set_rule(fill_rule(fill)).unwrap();
    let formats = wb.get_conditional_formats("Sheet1").unwrap();
    let fill = formats[0].1[0].format.clone().unwrap().fill.unwrap();
    assert_eq!(fill.fg_color, Some(rgb("FFFF0000")));
    assert_eq!(fill.bg_color, None);
}

#[test]
fn dxf_gradient_fill_is_written_and_read() {
    let wb = set_rule(fill_rule(gradient("#FF0000"))).unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let wb = Workbook::open_from_buffer(&bytes).unwrap();
    let formats = wb.get_conditional_formats("Sheet1").unwrap();
    let fill = formats[0].1[0].format.clone().unwrap().fill.unwrap();
    let gradient = fill.gradient.unwrap();
    assert_eq!(gradient.degree, Some(90.0));
    assert_eq!(gradient.stops[0].color, rgb("FFFF0000"));
}

#[test]
fn dxf_builtin_number_format_has_a_code() {
    let builtin = |id| {
        styled_rule(ConditionalStyle {
            num_fmt: Some(NumFmtStyle::Builtin(id)),
            ..Default::default()
        })
    };
    let wb = set_rule(builtin(10)).unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let styles = part_text(&bytes, STYLES);
    assert!(
        styles.contains(r#"<numFmt numFmtId="10" formatCode="0.00%"/>"#),
        "{styles}"
    );
    let formats = wb.get_conditional_formats("Sheet1").unwrap();
    let format = formats[0].1[0].format.clone().unwrap();
    assert!(matches!(format.num_fmt, Some(NumFmtStyle::Builtin(10))));
    assert_invalid(set_rule(builtin(9999)).map(|_| ()));
}

#[test]
fn diagonal_borders_have_a_direction() {
    let border = BorderStyle {
        diagonal: thin(None),
        ..Default::default()
    };
    let mut wb = set_rule(styled_rule(ConditionalStyle {
        border: Some(border.clone()),
        ..Default::default()
    }))
    .unwrap();
    wb.add_style(&Style {
        border: Some(border),
        ..Default::default()
    })
    .unwrap();
    let styles = part_text(&wb.save_to_buffer().unwrap(), STYLES);
    let sheet = parse_stylesheet_xml(&styles).unwrap();
    let cell = sheet.borders.borders.last().unwrap();
    let conditional = sheet.dxfs.as_ref().unwrap().dxfs[0].border.as_ref();
    for border in [cell, conditional.unwrap()] {
        assert!(border.diagonal.is_some());
        assert_eq!(border.diagonal_up, Some(true));
        assert_eq!(border.diagonal_down, Some(true));
    }
}

#[test]
fn a_request_does_not_reuse_a_font_that_looks_different() {
    let request = Style {
        font: Some(FontStyle {
            name: Some("Arial".to_string()),
            size: Some(14.0),
            bold: true,
            underline: true,
            ..Default::default()
        }),
        ..Default::default()
    };
    let base = r#"<sz val="14"/><name val="Arial"/>"#;
    let on = "<b/><u/>";
    for different in [
        r#"<b val="0"/><u/>"#.to_string(),
        r#"<b/><u val="double"/>"#.to_string(),
        r#"<b/><u val="none"/>"#.to_string(),
        format!(r#"{on}<vertAlign val="superscript"/>"#),
        format!("{on}<outline/>"),
        format!("{on}<shadow/>"),
        format!("{on}<condense/>"),
        format!("{on}<extend/>"),
        format!(r#"{on}<family val="2"/>"#),
        format!(r#"{on}<charset val="128"/>"#),
        format!(r#"{on}<scheme val="minor"/>"#),
    ] {
        let mut sheet = stylesheet("", &format!("<font>{different}{base}</font>"), "", "");
        let id = add_style(&mut sheet, &request).unwrap();
        assert_eq!(
            sheet.cell_xfs.xfs[id as usize].font_id,
            Some(2),
            "{different}"
        );
        assert!(get_style(&sheet, id).unwrap().font.unwrap().bold);
    }
    // The same look written differently is still shared.
    let same = r#"<b val="1"/><i val="0"/><outline val="0"/><u val="single"/>
        <vertAlign val="baseline"/><family val="0"/><scheme val="none"/>"#;
    let mut sheet = stylesheet("", &format!("<font>{same}{base}</font>"), "", "");
    let id = add_style(&mut sheet, &request).unwrap();
    assert_eq!(sheet.cell_xfs.xfs[id as usize].font_id, Some(1));
}

#[test]
fn a_request_does_not_reuse_a_border_that_looks_different() {
    let request = Style {
        border: Some(BorderStyle {
            left: thin(None),
            diagonal: thin(None),
            ..Default::default()
        }),
        ..Default::default()
    };
    let sides = r#"<left style="thin"/><diagonal style="thin"/>"#;
    let both = r#"diagonalUp="1" diagonalDown="1""#;
    for (attributes, extra, expected) in [
        (both, "", 1),
        (r#"diagonalUp="1""#, "", 2),
        (r#"diagonalDown="1""#, "", 2),
        ("", "", 2),
        (r#"diagonalUp="1" diagonalDown="1" outline="0""#, "", 2),
        (both, r#"<vertical style="thin"/>"#, 2),
        (both, r#"<horizontal style="thin"/>"#, 2),
        (both, r#"<start style="thin"/>"#, 2),
        (both, r#"<end style="thin"/>"#, 2),
    ] {
        let border = format!("<border {attributes}>{sides}{extra}</border>");
        let mut sheet = stylesheet("", "", &border, "");
        let id = add_style(&mut sheet, &request).unwrap();
        assert_eq!(
            sheet.cell_xfs.xfs[id as usize].border_id,
            Some(expected),
            "{border}"
        );
    }
}

#[test]
fn a_request_does_not_reuse_a_pivot_button_format() {
    let xf = r#"<xf numFmtId="14" fontId="0" fillId="0" borderId="0" pivotButton="1"/>"#;
    let mut sheet = stylesheet("", "", "", xf);
    let style = Style {
        num_fmt: Some(NumFmtStyle::Builtin(14)),
        ..Default::default()
    };
    assert_eq!(add_style(&mut sheet, &style).unwrap(), 2);
}

#[test]
fn add_style_rejects_undefined_formats_and_alignment_out_of_range() {
    let mut sheet = stylesheet(r#"<numFmt numFmtId="200" formatCode="0.0"/>"#, "", "", "");
    let before = sheet.clone();
    let num_fmt = |id| Style {
        num_fmt: Some(NumFmtStyle::Builtin(id)),
        ..Default::default()
    };
    let alignment = |text_rotation, indent| Style {
        alignment: Some(AlignmentStyle {
            text_rotation,
            indent,
            ..Default::default()
        }),
        ..Default::default()
    };
    for style in [
        num_fmt(9999),
        num_fmt(164),
        num_fmt(100),
        alignment(Some(181), None),
        alignment(Some(254), None),
        alignment(Some(256), None),
        alignment(None, Some(251)),
    ] {
        assert_invalid(add_style(&mut sheet, &style));
    }
    assert_eq!(sheet, before);
    // 30 and 59 are locale formats without a fixed code, 200 is defined above.
    for style in [
        num_fmt(0),
        num_fmt(14),
        num_fmt(30),
        num_fmt(59),
        num_fmt(200),
        alignment(Some(0), Some(0)),
        alignment(Some(180), Some(250)),
        alignment(Some(255), None),
    ] {
        add_style(&mut sheet, &style).unwrap();
    }
}

#[test]
fn equal_conditional_formats_share_a_differential_format() {
    let mut wb = Workbook::new();
    let rule = styled_rule(ConditionalStyle {
        fill: Some(solid("FFFF00")),
        num_fmt: Some(NumFmtStyle::Custom("0.000".to_string())),
        ..Default::default()
    });
    for _ in 0..5 {
        wb.set_conditional_format("Sheet1", "A1:A9", std::slice::from_ref(&rule))
            .unwrap();
        wb.delete_conditional_format("Sheet1", "A1:A9").unwrap();
    }
    assert_eq!(dxf_count(&mut wb), 1);

    // Color scales and data bars have no use for one.
    let mut bar = data_bar("FF0000");
    bar.format = Some(ConditionalStyle {
        fill: Some(solid("00FF00")),
        ..Default::default()
    });
    wb.set_conditional_format("Sheet1", "B1:B9", &[bar])
        .unwrap();
    assert_eq!(dxf_count(&mut wb), 1);
}

#[test]
fn a_conditional_format_does_not_share_one_with_other_content() {
    let request = styled_rule(ConditionalStyle {
        font: Some(FontStyle {
            bold: true,
            ..Default::default()
        }),
        ..Default::default()
    });
    let text = r#"<ext uri="{1}"/>"#;
    for (dxf, expected) in [
        ("<font><b/></font>".to_string(), 0),
        (
            r#"<font><b/><vertAlign val="superscript"/></font>"#.to_string(),
            1,
        ),
        (
            r#"<font><b/></font><alignment readingOrder="2"/>"#.to_string(),
            1,
        ),
        (
            r#"<font><b/></font><protection locked="0"/>"#.to_string(),
            1,
        ),
        (format!("<font><b/></font><extLst>{text}</extLst>"), 1),
    ] {
        let mut sheet = stylesheet("", "", "", "");
        let source = parse_stylesheet_xml(&format!(
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <fonts/><fills/><borders/><cellXfs/><dxfs><dxf>{dxf}</dxf></dxfs></styleSheet>"#
        ))
        .unwrap();
        sheet.dxfs = source.dxfs;
        let mut ws = sheetkit_xml::worksheet::WorksheetXml::default();
        sheetkit_core::conditional::set_conditional_format(
            &mut ws,
            &mut sheet,
            "A1",
            std::slice::from_ref(&request),
        )
        .unwrap();
        let id = ws.conditional_formatting[0].cf_rules[0].dxf_id;
        assert_eq!(id, Some(expected), "{dxf}");
    }
}

/// Fastest of five runs, to keep other load on the machine out of a ratio.
fn fastest(mut run: impl FnMut()) -> Duration {
    (0..5)
        .map(|_| {
            let start = Instant::now();
            run();
            start.elapsed()
        })
        .min()
        .unwrap()
}

#[test]
fn a_shared_format_code_is_parsed_once() {
    let xf = r#"<xf numFmtId="164" fontId="0" fillId="0" borderId="0"/>"#;
    let sheet = |code: &str| {
        let num_fmt = format!(r#"<numFmt numFmtId="164" formatCode="{code}"/>"#);
        stylesheet(&num_fmt, "", "", &xf.repeat(20_000))
    };
    // As long as a code that is still interpreted can be.
    let (short, long) = (sheet("#0"), sheet(&"#0".repeat(2_048)));
    let short_time = fastest(|| assert!(!compute_style_is_date(&short)[1]));
    let long_time = fastest(|| assert!(!compute_style_is_date(&long)[1]));
    assert!(
        long_time < short_time * 20 + Duration::from_millis(5),
        "short code: {short_time:?}, long code: {long_time:?}"
    );
}

#[test]
fn a_workbook_with_a_huge_shared_format_code_opens() {
    let mut wb = Workbook::new();
    let style = wb
        .add_style(&Style {
            num_fmt: Some(NumFmtStyle::Custom("0.000".to_string())),
            ..Default::default()
        })
        .unwrap();
    wb.set_cell_value("Sheet1", "A1", 1.5).unwrap();
    wb.set_cell_style("Sheet1", "A1", style).unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let xf = r#"<xf numFmtId="164" fontId="0" fillId="0" borderId="0"/>"#;
    let styles = part_text(&bytes, STYLES)
        .replace("0.000", &"yy".repeat(1 << 19))
        .replace("</cellXfs>", &format!("{}</cellXfs>", xf.repeat(10_000)));
    let wb = Workbook::open_from_buffer(&with_part(&bytes, STYLES, styles)).unwrap();
    let rows = wb.get_rows("Sheet1").unwrap();
    // A code over the length limit is never a date.
    assert_eq!(rows[0].1[0].1, sheetkit_core::cell::CellValue::Number(1.5));
}
