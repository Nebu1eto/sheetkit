//! Number-format rendering through the public API: digit placement, rounding,
//! dates and times, the text section, and which codes make a cell a date.
//!
//! Expected texts follow the placeholder rules of ECMA-376 Part 1, 18.8.31.
//! Results measured in Excel itself are in `excel_measured_results.rs`. Two
//! audit expectations are left out because the rounding rule is not documented:
//! whether `h:mm` cuts off or rounds 12:29:59.9997 and 0:00:59.9.

mod support;

use sheetkit_core::cell::{is_date_format_code, CellValue, DateSystem};
use sheetkit_core::conditional::{ConditionalFormatRule, ConditionalFormatType, ConditionalStyle};
use sheetkit_core::error::Error;
use sheetkit_core::numfmt::{builtin_format_code, format_number};
use sheetkit_core::rich_text::RichTextRun;
use sheetkit_core::style::{NumFmtStyle, Style};
use sheetkit_core::workbook::Workbook;
use support::package::{part_text, replaced_once, with_part};

/// Checks every `(value, code, expected text)` row and reports all mismatches.
fn check(rows: &[(f64, &str, &str)]) {
    let mismatches: Vec<String> = rows
        .iter()
        .filter_map(|(value, code, expected)| {
            let actual = format_number(*value, code);
            (actual != *expected)
                .then(|| format!("{value:?} as {code:?}: got {actual:?}, expected {expected:?}"))
        })
        .collect();
    assert!(mismatches.is_empty(), "{}", mismatches.join("\n"));
}

#[test]
fn digits_fill_placeholders_from_the_right() {
    check(&[
        (1234.0, "00000", "01234"),
        (5.0, "000", "005"),
        (0.0, "000", "000"),
        (7.0, "00.0", "07.0"),
        (12.0, "0,000", "0,012"),
        (0.0, "#", ""),
        (0.0, "#,###", ""),
        (0.5, "#.##", ".5"),
        (5.0, "#.##", "5."),
        (0.0, "0.##", "0."),
        (0.5, "#.00", ".50"),
        (5.0, "???", "  5"),
        (5.0, "?,???", "    5"),
        (3.5, "0.0?", "3.5 "),
        (12.5, "??.??", "12.5 "),
        (1.0, "0.#0", "1.00"),
        (0.0, "0,###", "0,000"),
    ]);
}

#[test]
fn literals_keep_their_place_between_digits() {
    check(&[
        (5_551_234_567.0, "(000) 000-0000", "(555) 123-4567"),
        (
            5_551_234_567.0,
            "[<=9999999]###-####;(###) ###-####",
            "(555) 123-4567",
        ),
        (
            -5_551_234.0,
            "[<=9999999]###-####;(###) ###-####",
            "-555-1234",
        ),
        (123_456_789.0, "000-00-0000", "123-45-6789"),
        (1_234_567.0, "0\"-\"000\"-\"000", "1-234-567"),
        (5.0, "0.00\"E\"", "5.00E"),
        (5.0, "\"[Red]\"0", "[Red]5"),
        (5.0, "0 \u{20ac}", "5 \u{20ac}"),
        (5.0, "\\\u{e9}0", "\u{e9}5"),
    ]);
}

#[test]
fn commas_and_percents_scale_the_value() {
    check(&[
        (1_234_567.0, "0.0,,\"M\"", "1.2M"),
        (1_234_567.0, "0,\"K\"", "1235K"),
        (1_234_567.0, "#,##0,", "1,235"),
        (0.123, "0.0%", "12.3%"),
        (0.5, "0%%", "5000%%"),
        (-0.5, "0%", "-50%"),
    ]);
    // Scaling moves the decimal point, so no number of tokens overflows.
    let percents = "%".repeat(400);
    let expected = format!("1{}{percents}", "0".repeat(800));
    assert_eq!(format_number(1.0, &format!("0{percents}")), expected);
}

#[test]
fn signs_currency_and_colors() {
    check(&[
        (1234.5, "[$$-409]#,##0.00", "$1,234.50"),
        (1234.5, "#,##0.00 [$\u{20ac}-1]", "1,234.50 \u{20ac}"),
        (5.0, "[$USD] 0", "USD 5"),
        (-5.0, "$0.00", "-$5.00"),
        (-1234.5, "\"$\"#,##0.00", "-$1,234.50"),
        (-5.0, "\"Loss \"0", "-Loss 5"),
        (-1234.5, "0.00;(0.00)", "(1234.50)"),
        (-5.0, "0.00;@", "-5.00"),
        (-0.0, "0.00", "0.00"),
        (42.0, "[Color11]0", "42"),
        (42.0, "[Color 3]0", "42"),
    ]);
}

#[test]
fn sections_with_only_literals_or_text() {
    check(&[
        (5.0, "\"text\"", "text"),
        (0.0, "0;-0;;@", ""),
        (-5.0, "0;\"below zero\"", "below zero"),
        (-5.0, "[<0]\"below zero\";0", "below zero"),
        (5.0, "\"x: \"@", "5"),
        (-5.0, "@", "-5"),
    ]);
}

/// Measured in Excel 16.118.
#[test]
fn a_number_shows_once_under_a_text_code() {
    check(&[
        (5.0, "@", "5"),
        (5.0, "@@", "5"),
        (1.5, "@@", "1.5"),
        (5.0, "@\"x\"@", "5"),
        (5.0, "0;-0;0;@@", "5"),
        // Excel cannot read this one; the sign must not get lost.
        (-5.0, "[<0]\"(\"@\")\";0", "-5"),
    ]);
}

/// Measured in Excel 16.118: a digit 1 to 9 before the bar is a literal, and
/// the fraction leaves no blanks when it rounds to zero.
#[test]
fn a_spelled_out_numerator_is_shown_as_written() {
    check(&[
        (0.0, "0 1/2", "0"),
        (0.2, "0 1/2", "0"),
        (0.5, "0 1/2", "0 1/2"),
        (1.25, "0 1/2", "1 1/2"),
        (1.5, "0 1/2", "1 1/2"),
        (1.75, "0 1/2", "2"),
        (2.0, "0 1/2", "2"),
        (-0.2, "0 1/2", "-0"),
        (-1.5, "0 1/2", "-1 1/2"),
        (0.0, "# 1/2", "0"),
        (0.2, "# 1/2", "0"),
        (1.5, "# 1/2", "1 1/2"),
        (1.75, "# 1/2", "2"),
        (2.0, "# 1/2", "2"),
        (1.5, "# ?/2", "1 1/2"),
        (1.5, "0 3/4", "1 3/4"),
        (1.5, "# 1/3", "1 1/3"),
        (1.4, "0 1/3", "1 1/3"),
        (1.6, "0 2/3", "1 2/3"),
        (1.5, "0 5/10", "1 5/10"),
        (1.5, "0 1/?", "1 1/2"),
        (1.25, "0 1/?", "1 1/4"),
        (1.3, "0 1/?", "1 1/3"),
        // Without a whole number, all of it is literal.
        (1.5, "1/2", "1/2"),
        (2.0, "1/2", "1/2"),
        // A closing 0 is a placeholder.
        (1.5, "0 10/16", "1 18/16"),
        (0.5, "# 10/16", "8/16"),
        (-0.2, "# ?/?", "- 1/5"),
        (0.5, "# 1/2", " 1/2"),
        (0.5, "# 3/4", " 3/4"),
        (-0.5, "# 1/2", "- 1/2"),
    ]);
}

/// Measured in Excel 16.118: without a digit of the whole number, the text
/// between it and the numerator is blank.
#[test]
fn text_after_a_hidden_whole_number_is_blank() {
    check(&[
        (0.5, "#\\ ?/2", " 1/2"),
        (0.5, "#\" and \"?/2", "     1/2"),
        (0.5, "#\"x\"?/2", " 1/2"),
        (0.5, "# \"x\"?/2", "  1/2"),
        (0.5, "#   ?/2", "   1/2"),
        (0.0, "#\" and \"?/2", "0        "),
        (1.0, "#\" and \"?/2", "1        "),
        (1.5, "#\" and \"?/2", "1 and 1/2"),
        (-0.5, "# ?/2", "- 1/2"),
        (0.5, "0 ?/2", "0 1/2"),
        (0.5, "#,##0 ?/2", "0 1/2"),
        (0.5, "?? ?/2", "   1/2"),
        (1.0, "0 ?/2\" in\"", "1     in"),
        (0.5, "\"a\" # ?/2", "a  1/2"),
    ]);
}

#[test]
fn accounting_formats_pad_and_ignore_the_fill() {
    let [plain, dollar] = [43, 44].map(|id| builtin_format_code(id).unwrap());
    check(&[
        (0.0, plain, " -   "),
        (1234.5, plain, " 1,234.50 "),
        (-1234.5, plain, " (1,234.50)"),
        (0.0, dollar, " $-   "),
        (-1234.5, dollar, " $(1,234.50)"),
    ]);
}

#[test]
fn values_round_half_away_from_zero_at_fifteen_digits() {
    check(&[
        (0.285, "0%", "29%"),
        (0.145, "0%", "15%"),
        (1.005, "0.00", "1.01"),
        (-1.005, "0.00", "-1.01"),
        (8.325, "0.00", "8.33"),
        (2.5, "0", "3"),
        (1e20, "0", "100000000000000000000"),
        (2e19, "#,##0", "20,000,000,000,000,000,000"),
        (999.96, "##0.0E+0", "1.0E+3"),
        (9.996, "0.00E+00", "1.00E+01"),
    ]);
}

#[test]
fn general_uses_at_most_eleven_characters() {
    check(&[
        (1_234_567.1, "General", "1234567.1"),
        (12_345_678.9, "General", "12345678.9"),
        (1.0 / 3.0, "General", "0.333333333"),
        (0.1 + 0.2, "General", "0.3"),
        (12_345_678_901.0, "General", "12345678901"),
        (99_999_999_999.9, "General", "1E+11"),
        (123_456_789_012.0, "General", "1.23457E+11"),
        (-1e20, "General", "-1E+20"),
        (1e-5, "General", "0.00001"),
        (1.234_56e-5, "General", "1.23456E-05"),
        (1.234_567e-200, "General", "1.2346E-200"),
        (0.0001, "General", "0.0001"),
        (5.0, "[Red]General", "5"),
        (1234.5, "General\" units\"", "1234.5 units"),
        (-5.0, "General;-General", "-5"),
    ]);
}

#[test]
fn scientific_and_fraction_formats_keep_their_literals() {
    check(&[
        (5e-10, "0.0E+0\" J\"", "5.0E-10 J"),
        (0.0, "0.00E+00", "0.00E+00"),
        (1_234_567.0, "##0.0E+0", "1.2E+6"),
        (1500.0, "0.0E-0", "1.5E3"),
        (1.5, "# ?/?", "1 1/2"),
        (0.5, "# ?/?", " 1/2"),
        (2.0, "# ?/?", "2    "),
        (0.0, "# ?/?", "0    "),
        (1.999_999, "# ?/?", "2    "),
        (0.75, "#\\ ?/4", " 3/4"),
        (5.25, "# ?/?\" in\"", "5 1/4 in"),
        (-1.25, "# ?/?", "-1 1/4"),
        (2.14159, "# ??/??", "2 14/99"),
        (1.5, "?/?", "3/2"),
        (
            900_000_000_000_000.0,
            "?/99999",
            "89999100000000000000/99999",
        ),
        (0.5, "# ?/100", " 50/100"),
        (12.0, "0\"/\"0", "1/2"),
    ]);
}

#[test]
fn minutes_and_months_are_told_apart() {
    let afternoon = 45_306.687_5; // 2024-01-15 16:30
    check(&[
        (
            afternoon,
            "h\"\u{c2dc}\" mm\"\u{bd84}\"",
            "16\u{c2dc} 30\u{bd84}",
        ),
        (afternoon, "h\"h\"mm", "16h30"),
        (afternoon, "h\\:mm", "16:30"),
        (afternoon, "[h]\".\"mm", "1087360.30"),
        (afternoon, "mm\" min \"ss", "30 min 00"),
        (afternoon, "h:mm m/d", "16:30 1/15"),
        (afternoon, "yyyy-mm-dd hh:mm", "2024-01-15 16:30"),
        (afternoon, "h:mmm", "16:Jan"),
        (afternoon, "mmmmm", "J"),
        (afternoon, "h a/p", "4 p"),
        (afternoon, "[$-409]mmmm\\ d\\,\\ yyyy;@", "January 15, 2024"),
        (afternoon, "[$-F800]dddd, mmm dd", "Monday, Jan 15"),
    ]);
}

#[test]
fn seconds_round_once_and_carry() {
    let seconds = |seconds: f64| seconds / 86_400.0;
    check(&[
        (seconds(1.7), builtin_format_code(47).unwrap(), "00:01.7"),
        (seconds(1.5), "ss.00", "01.50"),
        (seconds(0.999), "ss.000", "00.999"),
        (seconds(59.96), "mm:ss.0", "01:00.0"),
        (seconds(3_599.96), "h:mm:ss.0", "1:00:00.0"),
        (seconds(1.25), "h:mm:ss.000", "0:00:01.250"),
        (45_292.0 + seconds(86_399.99), "d h:mm:ss.0", "2 0:00:00.0"),
        (1.5, "[h]:mm:ss", "36:00:00"),
        (0.0625, "[hh]:mm", "01:30"),
        (0.0625, "[mm]:ss", "90:00"),
        (-0.0625, "[h]:mm", "-1:30"),
        (seconds(75.25), "[s].00", "75.25"),
    ]);
}

/// The sign belongs to the rounded value, so a part of a second keeps it and a
/// value that rounds to zero has none.
#[test]
fn negative_times_keep_their_sign_below_one_second() {
    // Seconds, format code, the text without a sign, and whether an elapsed
    // time below zero has one in the 1900 system. There TEXT gives #VALUE!, and
    // other date sections have no sign. In the 1904 system the sign comes first
    // in every date section that has no section of its own for it.
    let cases = [
        (0.25, "[s].000", "0.250", true),
        (0.25, "[h]:mm:ss.0", "0:00:00.3", true),
        (0.25, "[mm]:ss.00", "00:00.25", true),
        (0.25, "[s]", "0", false),
        (0.5, "[s]", "1", true),
        (0.0004, "[s].000", "0.000", false),
        (0.0005, "[s].000", "0.001", true),
        (0.9996, "[s].000", "1.000", true),
        (0.9996, "[s].0", "1.0", true),
        (1.25, "[s].000", "1.250", true),
        (86_400.25, "[h]:mm:ss.00", "24:00:00.25", true),
        (0.25, "hh:mm:ss.000", "00:00:00.250", true),
        (0.04, "hh:mm:ss.0", "00:00:00.0", false),
        (0.25, "hh:mm:ss", "00:00:00", false),
        (0.25, "[s].000;[s].000", "0.250", false),
    ];
    let mut wb = Workbook::new();
    let bytes = wb.save_to_buffer().unwrap();
    let xml = part_text(&bytes, "xl/workbook.xml");
    let xml = xml.replacen("<workbookPr ", "<workbookPr date1904=\"1\" ", 1);
    let wb_1904 = Workbook::open_from_buffer(&with_part(&bytes, "xl/workbook.xml", xml)).unwrap();
    assert_eq!(wb_1904.date_system(), DateSystem::V1904);
    wb.set_cell_value("Sheet1", "A1", 0.0).unwrap();
    for (seconds, code, text, negative) in cases {
        let has_own_section = code.contains(';');
        let shown = |sign: &str| CellValue::String(format!("{sign}{text}"));
        let negative_1904 = shown(if has_own_section { "" } else { "-" });
        let no_date = CellValue::Error("#VALUE!".to_string());
        for (wb, below_zero) in [(&wb, no_date), (&wb_1904, negative_1904)] {
            for (sign, expected) in [("", shown("")), ("-", below_zero)] {
                let formula = format!("TEXT({sign}{seconds}/86400,\"{code}\")");
                let result = wb.evaluate_formula("Sheet1", &formula).unwrap();
                assert_eq!(result, expected, "{formula}, {:?}", wb.date_system());
            }
        }
        let sign = if negative && code.starts_with('[') {
            "-"
        } else {
            ""
        };
        let formatted = format_number(-seconds / 86_400.0, code);
        assert_eq!(formatted, format!("{sign}{text}"), "{code}");
    }
}

#[test]
fn text_function_uses_the_same_renderer() {
    let mut wb = Workbook::new();
    wb.set_cell_formula("Sheet1", "A1", "TEXT(1234,\"00000\")")
        .unwrap();
    wb.calculate_all().unwrap();
    match wb.get_cell_value("Sheet1", "A1").unwrap() {
        CellValue::Formula {
            result: Some(result),
            ..
        } => assert_eq!(*result, CellValue::String("01234".to_string())),
        other => panic!("expected a calculated formula, got {other:?}"),
    }
}

/// Stores 1234.5 with a custom number format, saves, and reads it back.
fn reopened_value(code: &str) -> CellValue {
    let mut wb = Workbook::new();
    let style = wb
        .add_style(&Style {
            num_fmt: Some(NumFmtStyle::Custom(code.to_string())),
            ..Style::default()
        })
        .unwrap();
    wb.set_cell_value("Sheet1", "A1", 1234.5).unwrap();
    wb.set_cell_style("Sheet1", "A1", style).unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let wb = Workbook::open_from_buffer(&bytes).unwrap();
    wb.get_cell_value("Sheet1", "A1").unwrap()
}

#[test]
fn brackets_and_padding_do_not_make_a_number_a_date() {
    for code in [
        "[Red]0.00",
        "#,##0.00;[Red]-#,##0.00",
        "[$USD] #,##0",
        "0.00_d",
        "0*d",
    ] {
        assert_eq!(reopened_value(code), CellValue::Number(1234.5), "{code}");
    }
    for code in ["[h]:mm", "[$-409]d-mmm", "[Red]yyyy", "0;d"] {
        assert_eq!(reopened_value(code), CellValue::Date(1234.5), "{code}");
    }
}

#[test]
fn only_the_first_two_sections_decide_on_a_date() {
    assert!(is_date_format_code("yyyy;@"));
    assert!(!is_date_format_code("0;-0;d"));
    // Codes past the 4,096-byte limit are not interpreted at all.
    assert!(!is_date_format_code(&"d".repeat(4097)));
}

/// Codes with the text that a cell holding `abc` shows.
const TEXT_SECTIONS: [(&str, &str); 16] = [
    ("0;-0;0;\"<\"@\">\"", "<abc>"),
    ("0;-0;0;[Red]\\<@\\>", "<abc>"),
    ("0;0;0;@\"/\"@", "abc/abc"),
    ("0;0;0;General", "abc"),
    ("0.00;-0.00;0;\"text\"", "text"),
    ("0.00;;;", ""),
    (";;;", ""),
    // The text section comes last when there are fewer than four.
    ("\"x: \"@", "x: abc"),
    ("0.00;@\" (text)\"", "abc (text)"),
    ("@", "abc"),
    // Without one, text is shown as it is.
    ("0.00", "abc"),
    ("0.00;", "abc"),
    ("0.00;-0.00;\"zero\"", "abc"),
    ("\"@\"0", "abc"),
    ("yyyy-mm-dd", "abc"),
    ("General", "abc"),
];

#[test]
fn text_goes_through_the_text_section() {
    let mut wb = Workbook::new();
    let mut failures = Vec::new();
    let mut rows = TEXT_SECTIONS.to_vec();
    let accounting = builtin_format_code(43).unwrap();
    rows.push((accounting, " abc "));
    let long = "@".repeat(4097);
    rows.push((&long, "abc"));
    for (code, expected) in rows {
        let style = Style {
            num_fmt: Some(NumFmtStyle::Custom(code.to_string())),
            ..Style::default()
        };
        let runs = ["a", "bc"].map(|text| RichTextRun {
            text: text.to_string(),
            font: None,
            size: None,
            bold: false,
            italic: false,
            color: None,
        });
        let formula = CellValue::Formula {
            expr: "\"abc\"".to_string(),
            result: Some(Box::new(CellValue::String("abc".to_string()))),
        };
        wb.set_cell_value("Sheet1", "A1", "abc").unwrap();
        wb.set_cell_value("Sheet1", "A2", formula).unwrap();
        wb.set_cell_value("Sheet1", "A3", CellValue::RichString(runs.to_vec()))
            .unwrap();
        // A logical value goes through the section as its text.
        wb.set_cell_value("Sheet1", "A4", true).unwrap();
        let logical = expected.replace("abc", "TRUE");
        // The long code is checked through TEXT only: a style refuses it.
        if code.len() <= 255 {
            let style = wb.add_style(&style).unwrap();
            for (cell, expected) in [
                ("A1", expected),
                ("A2", expected),
                ("A3", expected),
                ("A4", logical.as_str()),
            ] {
                wb.set_cell_style("Sheet1", cell, style).unwrap();
                let shown = wb.get_cell_formatted_value("Sheet1", cell).unwrap();
                if shown != expected {
                    failures.push(format!("{cell} as {code}: {shown:?}, not {expected:?}"));
                }
            }
        }
        wb.set_cell_value("Sheet1", "B1", code).unwrap();
        for formula in ["TEXT(\"abc\",B1)", "TEXT(A1,B1)"] {
            let shown = wb.evaluate_formula("Sheet1", formula).unwrap();
            if shown != CellValue::String(expected.to_string()) {
                failures.push(format!("{formula} as {code}: {shown:?}, not {expected:?}"));
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

/// A code can repeat the text thousands of times.
#[test]
fn a_text_section_cannot_blow_up_the_text() {
    let mut wb = Workbook::new();
    let text = "a".repeat(32_767);
    wb.set_cell_value("Sheet1", "A1", text.as_str()).unwrap();
    wb.set_cell_value("Sheet1", "A2", "@".repeat(4096)).unwrap();
    assert_eq!(
        wb.evaluate_formula("Sheet1", "TEXT(A1,A2)").unwrap(),
        CellValue::Error("#VALUE!".to_string())
    );
    let style = wb.add_style(&custom("0.0000")).unwrap();
    wb.set_cell_style("Sheet1", "A1", style).unwrap();
    // A style refuses a code of this length, so it comes from the file.
    let bytes = wb.save_to_buffer().unwrap();
    let code = "@".repeat(255);
    let bytes = replaced_once(
        &bytes,
        "xl/styles.xml",
        "\"0.0000\"",
        &format!("\"{code}\""),
    );
    let wb = Workbook::open_from_buffer(&bytes).unwrap();
    assert_eq!(wb.get_cell_formatted_value("Sheet1", "A1").unwrap(), text);
}

/// A style with nothing but the custom number format `code`.
fn custom(code: &str) -> Style {
    Style {
        num_fmt: Some(NumFmtStyle::Custom(code.to_string())),
        ..Style::default()
    }
}

/// Excel reports a workbook with this code as damaged, because the fourth
/// section is for text. The validator tests list all measured codes.
const REFUSED: &str = "0;0;0;0@";

const REFUSAL: &str = "invalid argument: number format code '0;0;0;0@' has a digit or date \
    placeholder in its fourth section, which is for text; Excel reports a workbook with such a \
    code as damaged";

fn conditional_rule(num_fmt: NumFmtStyle) -> ConditionalFormatRule {
    ConditionalFormatRule {
        rule_type: ConditionalFormatType::DuplicateValues,
        format: Some(ConditionalStyle {
            num_fmt: Some(num_fmt),
            ..ConditionalStyle::default()
        }),
        priority: None,
        stop_if_true: false,
    }
}

#[test]
fn a_code_that_excel_refuses_cannot_be_added() {
    let mut wb = Workbook::new();
    let before = part_text(&wb.save_to_buffer().unwrap(), "xl/styles.xml");
    let error = wb.add_style(&custom(REFUSED)).unwrap_err();
    assert!(matches!(error, Error::InvalidArgument(_)));
    assert_eq!(error.to_string(), REFUSAL);

    // The first rule is valid, and must not leave its format behind.
    let rules = ["0.0", REFUSED].map(|code| conditional_rule(NumFmtStyle::Custom(code.into())));
    let error = wb
        .set_conditional_format("Sheet1", "A1:A3", &rules)
        .unwrap_err();
    assert_eq!(error.to_string(), REFUSAL);
    assert!(wb.get_conditional_formats("Sheet1").unwrap().is_empty());
    let after = part_text(&wb.save_to_buffer().unwrap(), "xl/styles.xml");
    assert_eq!(after, before);

    // Showing a value never fails.
    assert_eq!(format_number(5.0, REFUSED), "5");
    assert_eq!(
        wb.evaluate_formula("Sheet1", "TEXT(5,\"0;0;0;0@\")")
            .unwrap(),
        CellValue::String("5".to_string())
    );
}

#[test]
fn a_refused_code_in_a_file_is_kept() {
    let mut wb = Workbook::new();
    let style = wb.add_style(&custom("0.0000")).unwrap();
    wb.set_cell_value("Sheet1", "A1", 5.0).unwrap();
    wb.set_cell_style("Sheet1", "A1", style).unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let to = format!("\"{REFUSED}\"");
    let bytes = replaced_once(&bytes, "xl/styles.xml", "\"0.0000\"", &to);

    let mut wb = Workbook::open_from_buffer(&bytes).unwrap();
    assert_eq!(wb.get_cell_formatted_value("Sheet1", "A1").unwrap(), "5");
    // The style can be used again by its ID, but not be added again.
    wb.set_cell_value("Sheet1", "A2", 7.0).unwrap();
    wb.set_cell_style("Sheet1", "A2", style).unwrap();
    assert_eq!(
        wb.add_style(&custom(REFUSED)).unwrap_err().to_string(),
        REFUSAL
    );
    // Another style does not touch the code.
    wb.add_style(&custom("0.000")).unwrap();

    let saved = wb.save_to_buffer().unwrap();
    let styles = part_text(&saved, "xl/styles.xml");
    assert_eq!(styles.matches(&format!("formatCode={to}")).count(), 1);
    let wb = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(wb.get_cell_formatted_value("Sheet1", "A2").unwrap(), "7");
}
