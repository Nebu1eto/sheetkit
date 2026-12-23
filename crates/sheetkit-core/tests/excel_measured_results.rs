//! Formula results and number formats measured in Excel 16.118 for Mac.
//!
//! Every expected value is what Excel calculated or showed for the same
//! formula, cell, and format code. The results of the 1904 date system are in
//! `date_1904_semantics.rs`.

use sheetkit_core::cell::CellValue;
use sheetkit_core::numfmt::format_number;
use sheetkit_core::style::{NumFmtStyle, Style};
use sheetkit_core::utils::cell_ref::coordinates_to_cell_name;
use sheetkit_core::workbook::Workbook;

const SHEET: &str = "Sheet1";
const NEAR_ONE: f64 = 1.000_000_000_000_000_2;
const NEAR_THREE_TENTHS: f64 = 0.300_000_000_000_000_04;

/// A workbook with cells that are close to each other, of every type, or
/// blank.
fn workbook() -> Workbook {
    let mut workbook = Workbook::new();
    let numbers = [
        ("D1", 1.0),
        ("D2", NEAR_ONE),
        ("D3", 2.0),
        ("D4", 3.0),
        ("D5", 3.0),
        ("J1", 0.1),
        ("J2", 0.2),
        ("J3", 0.3),
        ("J4", NEAR_THREE_TENTHS),
        ("J5", 0.4),
        ("L1", 1.999_999_999_999_999_8),
        ("L2", -1.999_999_999_999_999_8),
        ("L3", -2.000_000_000_000_000_4),
        ("C1", -1.0),
        ("C3", 5.0),
        ("G4", 1.0),
    ];
    for (cell, number) in numbers {
        workbook.set_cell_value(SHEET, cell, number).unwrap();
    }
    let texts = [
        ("C4", "apple"),
        ("C5", "a*b"),
        ("C6", ""),
        ("C7", "axb"),
        ("G2", "text"),
        ("P1", "a"),
        ("P2", ""),
        ("P4", "b"),
    ];
    for (cell, text) in texts {
        workbook.set_cell_value(SHEET, cell, text).unwrap();
    }
    workbook.set_cell_value(SHEET, "G1", true).unwrap();
    workbook.set_cell_formula(SHEET, "C2", "1/0").unwrap();
    workbook.calculate_all().unwrap();
    workbook
}

/// Asserts the result of each formula, written as in a cell: `TRUE`, `#N/A`,
/// a number, or text after an apostrophe.
fn assert_results(cases: &[(&str, &str)]) {
    let workbook = workbook();
    for (formula, expected) in cases {
        let result = match workbook.evaluate_formula(SHEET, formula).unwrap() {
            CellValue::Bool(truth) => truth.to_string().to_uppercase(),
            CellValue::String(text) => format!("'{text}"),
            CellValue::Error(code) => code,
            CellValue::Number(number) => number.to_string(),
            other => panic!("{formula} gives {other:?}"),
        };
        assert_eq!(result, *expected, "{formula}");
    }
}

fn assert_formats(cases: &[(f64, &str, &str)]) {
    for (value, code, expected) in cases {
        assert_eq!(format_number(*value, code), *expected, "{value} as {code}");
    }
}

#[test]
fn logical_functions_ignore_text_that_is_no_logical_value() {
    assert_results(&[
        ("OR(TRUE,\"x\")", "TRUE"),
        ("AND(FALSE,\"x\")", "FALSE"),
        ("AND(TRUE,\"x\")", "TRUE"),
        ("OR(\"x\",TRUE)", "TRUE"),
        ("AND(1,\"x\",0)", "FALSE"),
        ("OR(FALSE,\"1\")", "FALSE"),
        ("OR(\"0\",FALSE)", "FALSE"),
        ("OR(\"\",TRUE)", "TRUE"),
        ("AND(\"x\",\"TRUE\")", "TRUE"),
        ("AND(\"true\",1)", "TRUE"),
        ("AND(\"FALSE\",TRUE)", "FALSE"),
        ("AND(G2,\"x\",TRUE)", "TRUE"),
        ("_xlfn.XOR(TRUE,\"x\")", "TRUE"),
        ("_xlfn.XOR(TRUE,\"TRUE\")", "FALSE"),
        ("_xlfn.XOR(G1:G4)", "FALSE"),
        ("OR(\"x\")", "#VALUE!"),
        ("AND(\"x\")", "#VALUE!"),
        ("_xlfn.XOR(\"x\")", "#VALUE!"),
        ("OR(\"1\")", "#VALUE!"),
        ("OR(\"\")", "#VALUE!"),
        ("OR(G2,G3)", "#VALUE!"),
        ("AND(0,\"x\",1/0)", "#DIV/0!"),
        ("OR(TRUE,1/0)", "#DIV/0!"),
        ("NOT(\"x\")", "#VALUE!"),
        ("IF(\"x\",1,2)", "#VALUE!"),
    ]);
}

#[test]
fn floor_of_zero_accepts_a_significance_of_zero() {
    assert_results(&[
        ("FLOOR(0,0)", "0"),
        ("FLOOR(1,0)", "#DIV/0!"),
        ("FLOOR(-1,0)", "#DIV/0!"),
        ("CEILING(1,0)", "0"),
    ]);
}

#[test]
fn lookups_and_ranks_tell_neighbouring_numbers_apart() {
    assert_results(&[
        ("MATCH(1,D2:D5,0)", "#N/A"),
        ("MATCH(0.1+0.2,J1:J3,0)", "#N/A"),
        ("MATCH(J3,J4:J5,0)", "#N/A"),
        ("MATCH(J4,J1:J3,1)", "3"),
        ("MATCH(J3,J1:J2,1)", "2"),
        ("MATCH(J3,J4:J5,1)", "#N/A"),
        ("VLOOKUP(J4,J1:J3,1,FALSE)", "#N/A"),
        ("VLOOKUP(J3,J4:J5,1,TRUE)", "#N/A"),
        ("LOOKUP(J3,J4:J5)", "#N/A"),
        ("LOOKUP(J3,J2:J4)", "0.3"),
        ("MODE(D1:D5)", "3"),
        ("MODE(D1:D3)", "#N/A"),
        ("MODE(J3:J4)", "#N/A"),
        ("RANK(J3,J1:J5)", "3"),
        // Operators and criteria compare at 15 digits.
        ("D1=D2", "TRUE"),
        ("J4>J3", "FALSE"),
        ("COUNTIF(D1:D5,1)", "2"),
        ("COUNTIF(D1:D5,\">1\")", "3"),
        ("COUNTIF(J1:J5,\"<=0.3\")", "4"),
        ("SUMIF(D1:D5,1)", "2"),
        ("COUNTIFS(D1:D5,1)", "2"),
    ]);
}

#[test]
fn hlookup_compares_like_vlookup() {
    let mut workbook = Workbook::new();
    workbook.set_cell_value(SHEET, "A1", NEAR_ONE).unwrap();
    for formula in ["HLOOKUP(1,A1:B1,1,FALSE)", "HLOOKUP(1,A1:B1,1,TRUE)"] {
        let result = workbook.evaluate_formula(SHEET, formula).unwrap();
        assert_eq!(result, CellValue::Error("#N/A".to_string()), "{formula}");
    }
}

#[test]
fn criteria_match_only_cells_of_their_type() {
    assert_results(&[
        ("COUNTIF(C1:C7,\"<0\")", "1"),
        ("COUNTIF(C6:C6,\"<0\")", "0"),
        ("COUNTIF(C1:C7,\"*\")", "4"),
        ("COUNTIF(C1:C1,\"*\")", "0"),
        ("COUNTIF(C2:C2,\"*\")", "0"),
        ("COUNTIF(C6:C6,\"*\")", "1"),
        ("COUNTIF(C8:C8,\"*\")", "0"),
        ("COUNTIF(C1:C7,\"a*\")", "3"),
        ("COUNTIF(P1:P5,\"\")", "3"),
        ("COUNTIF(P1:P5,\"<>\")", "3"),
        ("COUNTIF(P1:P5,\"=\")", "2"),
        ("COUNTIF(P1:P5,\"?*\")", "2"),
    ]);
}

#[test]
fn int_and_mod_follow_excel_near_integers() {
    assert_results(&[
        ("INT(4.1*100)", "410"),
        ("INT(-4.1*100)", "-410"),
        ("INT(L1)", "2"),
        ("INT(L2)", "-2"),
        ("INT(L3)", "-2"),
        ("INT(1.99999999999999)", "1"),
        ("INT(0.999999999999999)", "0"),
        ("INT(-0.5)", "-1"),
        ("INT(1E15+0.7)", "1000000000000000"),
        ("MOD(1,0.1)", "0.09999999999999995"),
        ("MOD(1,0.2)", "0.19999999999999996"),
        ("MOD(-1,0.1)", "0.00000000000000005551115123125783"),
        ("MOD(1,-0.1)", "-0.00000000000000005551115123125783"),
        ("MOD(4.5,1.5)", "0"),
        ("MOD(5,-3)", "-1"),
        ("MOD(-5,3)", "1"),
        ("MOD(5,0)", "#DIV/0!"),
        ("MOD(1E12+0.5,1)", "0.5"),
        ("MOD(2^41*3,3)", "#NUM!"),
        ("MOD(1E13,1)", "#NUM!"),
        ("MOD(1E15,0.1)", "#NUM!"),
    ]);
}

#[test]
fn numbers_join_text_in_up_to_twenty_characters() {
    assert_results(&[
        ("1E15&\"\"", "'1000000000000000"),
        ("1E19&\"\"", "'10000000000000000000"),
        ("-1E19&\"\"", "'-10000000000000000000"),
        ("1E20&\"\"", "'1E+20"),
        ("1.23456789012345E17&\"\"", "'123456789012345000"),
        ("1E-10&\"\"", "'0.0000000001"),
        ("1E-18&\"\"", "'0.000000000000000001"),
        ("-1.5E-17&\"\"", "'-0.000000000000000015"),
        ("1E-19&\"\"", "'1E-19"),
        ("1.2345E-15&\"\"", "'1.2345E-15"),
        ("1.234567890123E-5&\"\"", "'0.00001234567890123"),
        ("1.23456789012345E-4&\"\"", "'0.000123456789012345"),
        ("1.23456789012345E-5&\"\"", "'1.23456789012345E-05"),
        ("1E-5/3&\"\"", "'3.33333333333333E-06"),
        ("2/3&\"\"", "'0.666666666666667"),
        ("LEN(1E15)", "16"),
    ]);
}

#[test]
fn general_writes_small_numbers_with_up_to_nine_decimals() {
    assert_formats(&[
        (1e-5, "General", "0.00001"),
        (-1e-5, "General", "-0.00001"),
        (1.5e-5, "General", "0.000015"),
        (0.0000999, "General", "0.0000999"),
        (1.23e-7, "General", "0.000000123"),
        (1e-9, "General", "0.000000001"),
        (-1e-9, "General", "-0.000000001"),
        (1.234e-7, "General", "1.234E-07"),
        (1.5e-9, "General", "1.5E-09"),
        (1.23456e-5, "General", "1.23456E-05"),
        (9.99999e-5, "General", "9.99999E-05"),
        (1e-5 * 1.000_000_000_000_1, "General", "1E-05"),
        (1e-10, "General", "1E-10"),
        (0.00012, "General", "0.00012"),
        (0.000_123_456_78, "General", "0.000123457"),
    ]);
    assert_results(&[("TEXT(1.23E-7,\"General\")", "'0.000000123")]);
}

#[test]
fn a_number_that_rounds_to_zero_has_no_automatic_minus() {
    assert_formats(&[
        (-0.001, "0.00", "0.00"),
        (-0.0005, "0.000", "-0.001"),
        (-0.4, "0", "0"),
        (-0.5, "0", "-1"),
        (-0.4, "#", ""),
        (-0.4, "?0", " 0"),
        (-0.4, "??", "  "),
        (-0.4, "#.##", "-.4"),
        (-0.004, "#.##", "."),
        (-0.4, "$0", "$0"),
        (-0.4, "(0)", "(0)"),
        (-0.001, "0.00\"m\"", "0.00m"),
        (-0.001, "[Red]0.00", "0.00"),
        (-0.001, "[<0]0.00;0.0", "0.00"),
        (-0.001, "[>5]0.00;0.0", "0.0"),
        (-0.00001, "0.00%", "0.00%"),
        (-499.0, "0,", "0"),
        (-600.0, "0,", "-1"),
        (-0.001, "+0.00", "+0.00"),
        // The code spells the sign.
        (-0.001, "-0.00", "-0.00"),
        (-0.001, "#,##0.00;-#,##0.00", "-0.00"),
        (-0.001, "0.00;(0.00)", "(0.00)"),
        (-0.001, "# ?/?", "-0    "),
        (-0.0000001, "0.00E+00", "-1.00E-07"),
    ]);
}

#[test]
fn a_zero_placeholder_shows_a_numerator_of_zero() {
    assert_formats(&[
        (2.0, "0 0/8", "2 0/8"),
        (0.0, "0 0/8", "0 0/8"),
        (0.001, "0 0/8", "0 0/8"),
        (-0.001, "0 0/8", "-0 0/8"),
        (1.5, "0 0/8", "1 4/8"),
        (2.0, "0 ??/8", "2     "),
        (0.001, "# ?/8", "0    "),
    ]);
}

#[test]
fn text_of_a_number_without_a_date_is_an_error() {
    assert_results(&[
        ("TEXT(-1,\"h:mm\")", "#VALUE!"),
        ("TEXT(-0.5,\"[h]:mm\")", "#VALUE!"),
        ("TEXT(-0.00001,\"h:mm\")", "#VALUE!"),
        ("TEXT(-1.25/86400,\"[s].000\")", "#VALUE!"),
        ("TEXT(-0.0001/86400,\"[s].000\")", "#VALUE!"),
        ("TEXT(-1,\"0;yyyy\")", "#VALUE!"),
        ("TEXT(-1,\"yyyy;0\")", "'1"),
        ("TEXT(2958466,\"yyyy\")", "#VALUE!"),
        ("TEXT(2958465,\"yyyy\")", "'9999"),
        ("TEXT(-0.5,\"0.0\")", "'-0.5"),
    ]);
}

#[test]
fn text_with_an_empty_format_or_a_logical_value() {
    assert_results(&[
        ("TEXT(0.5,\"\")", "'"),
        ("TEXT(0,\"\")", "'"),
        ("TEXT(\"a\",\"\")", "'a"),
        ("TEXT(TRUE,\"\")", "'TRUE"),
        ("TEXT(TRUE,\"\"\"a\"\"@\")", "'aTRUE"),
        ("TEXT(TRUE,\"0;0;0;\"\"t\"\"\")", "'t"),
        ("TEXT(TRUE,\"0\")", "'TRUE"),
        ("TEXT(FALSE,\"@\")", "'FALSE"),
    ]);
}

#[test]
fn logical_cells_show_the_text_section() {
    for (truth, code, expected) in [
        (true, "0.00", "TRUE"),
        (true, "General", "TRUE"),
        (true, "0;0;0;\"t\"", "t"),
        (true, "\"a\"@", "aTRUE"),
        (true, "0.00;;;", ""),
        (false, "0;0;0;@\"!\"", "FALSE!"),
    ] {
        let mut workbook = Workbook::new();
        let style = Style {
            num_fmt: Some(NumFmtStyle::Custom(code.to_string())),
            ..Style::default()
        };
        let style = workbook.add_style(&style).unwrap();
        workbook.set_cell_value(SHEET, "A1", truth).unwrap();
        workbook.set_cell_style(SHEET, "A1", style).unwrap();
        let shown = workbook.get_cell_formatted_value(SHEET, "A1").unwrap();
        assert_eq!(shown, expected, "{truth} as {code}");
    }
}

#[test]
fn date_functions_follow_the_1900_calendar_of_excel() {
    assert_results(&[
        ("YEAR(0)", "1900"),
        ("YEAR(H9)", "1900"),
        ("MONTH(0.76)", "1"),
        ("DAY(0)", "0"),
        ("DAY(0.5)", "0"),
        ("DAY(1)", "1"),
        ("DAY(60)", "29"),
        ("MONTH(60)", "2"),
        ("DAY(61)", "1"),
        ("MONTH(61)", "3"),
        ("HOUR(0.5)", "12"),
        ("HOUR(0.76)", "18"),
        ("MINUTE(0.76)", "14"),
        ("SECOND(0.76)", "24"),
        ("HOUR(H9)", "0"),
        ("WEEKDAY(0)", "7"),
        ("WEEKDAY(0.5)", "7"),
        ("WEEKDAY(0,2)", "6"),
        ("WEEKDAY(0,3)", "5"),
        ("WEEKDAY(1)", "1"),
        ("WEEKDAY(60)", "4"),
        ("WEEKDAY(61)", "5"),
        ("WEEKNUM(0)", "0"),
        ("WEEKNUM(0,2)", "1"),
        ("WEEKNUM(0,21)", "52"),
        ("WEEKNUM(1)", "1"),
        ("WEEKNUM(60)", "9"),
        ("WEEKNUM(61)", "9"),
        ("DATE(1900,2,29)+0", "60"),
        ("DATE(1900,3,1)+0", "61"),
        ("DATE(1900,1,0)+0", "0"),
        ("DAY(DATE(1900,1,0))", "0"),
        ("EDATE(0,1)+0", "31"),
        ("EDATE(0.5,1)+0", "31"),
        ("EOMONTH(0,0)+0", "31"),
        ("WORKDAY(0,1)+0", "2"),
    ]);
}

#[test]
fn date_differences_accept_serial_0_and_no_serial_without_a_date() {
    assert_results(&[
        ("DATEDIF(0,5,\"d\")", "5"),
        ("DATEDIF(0,40,\"m\")", "1"),
        ("DATEDIF(-1,5,\"d\")", "#NUM!"),
        ("DATEDIF(1,2958466,\"y\")", "#NUM!"),
        ("DATEDIF(5,1,\"d\")", "#NUM!"),
        ("NETWORKDAYS(0,5)", "4"),
        ("NETWORKDAYS(-1,5)", "#NUM!"),
    ]);
}

#[test]
fn text_shows_the_1900_calendar_of_excel() {
    assert_results(&[
        ("TEXT(0,\"yyyy-mm-dd\")", "'1900-01-00"),
        ("TEXT(0,\"m/d/yyyy\")", "'1/0/1900"),
        ("TEXT(0,\"d\")", "'0"),
        ("TEXT(0.5,\"d\")", "'0"),
        ("TEXT(0,\"dddd\")", "'Saturday"),
        ("TEXT(0,\"h:mm\")", "'0:00"),
        ("TEXT(0.5,\"h:mm\")", "'12:00"),
        ("TEXT(59,\"yyyy-mm-dd\")", "'1900-02-28"),
        ("TEXT(60,\"yyyy-mm-dd\")", "'1900-02-29"),
        ("TEXT(60,\"d\")", "'29"),
    ]);
    // The weekday follows the serial, as in WEEKDAY.
    let names = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
    for (serial, name) in (1..=70).zip(names.into_iter().cycle()) {
        assert_eq!(format_number(f64::from(serial), "ddd"), name, "{serial}");
    }
}

#[test]
fn text_reads_a_number_as_a_format() {
    assert_results(&[
        ("TEXT(5,0)", "'5"),
        ("TEXT(5,1)", "'1"),
        ("TEXT(5,H9)", "'"),
        ("TEXT(5,TRUE)", "#VALUE!"),
    ]);
}

#[test]
fn date_parts_round_the_time_to_the_second_first() {
    // Serial, then YEAR, MONTH, DAY, WEEKDAY, HOUR, MINUTE, and SECOND of it.
    for (serial, parts) in [
        ("0.9999999", ["1900", "1", "1", "1", "0", "0", "0"]),
        ("0.99999", ["1900", "1", "0", "7", "23", "59", "59"]),
        ("0.999994", ["1900", "1", "0", "7", "23", "59", "59"]),
        ("45000.9999999", ["2023", "3", "16", "5", "0", "0", "0"]),
        ("45000.5000001", ["2023", "3", "15", "4", "12", "0", "0"]),
        ("2958465.9999999", ["#NUM!"; 7]),
    ] {
        let names = [
            "YEAR", "MONTH", "DAY", "WEEKDAY", "HOUR", "MINUTE", "SECOND",
        ];
        for (name, part) in names.into_iter().zip(parts) {
            assert_results(&[(&format!("{name}({serial})"), part)]);
        }
    }
    assert_results(&[
        ("HOUR(0.5-1/86400/4)", "12"),
        ("MINUTE(0.5-1/86400/4)", "0"),
        ("SECOND(0.5-1/86400/4)", "0"),
        ("HOUR(23/24+59/1440+59.7/86400)", "0"),
        ("WEEKNUM(0.9999999)", "1"),
        ("WEEKNUM(2958465.9999999)", "#NUM!"),
        ("TEXT(0.9999999,\"h:mm:ss\")", "'0:00:00"),
        ("TEXT(45000.9999999,\"h:mm\")", "'0:00"),
        (
            "TEXT(45000.9999999,\"yyyy-mm-dd h:mm:ss\")",
            "'2023-03-16 0:00:00",
        ),
        ("TEXT(45000.9999999,\"yyyy-mm-dd\")", "'2023-03-16"),
        ("TEXT(0.9999999,\"[h]:mm:ss\")", "'24:00:00"),
    ]);
}

#[test]
fn months_and_differences_around_february_1900() {
    assert_results(&[
        ("EDATE(60,0)+0", "59"),
        ("EDATE(31,1)+0", "59"),
        ("EDATE(60,1)+0", "89"),
        ("EDATE(61,-1)+0", "32"),
        ("EDATE(91,-1)+0", "59"),
        ("EDATE(0,2)+0", "60"),
        ("EOMONTH(31,1)+0", "59"),
        ("EOMONTH(60,0)+0", "59"),
        ("EOMONTH(61,-1)+0", "59"),
        ("EOMONTH(1,0)+0", "31"),
        ("DATEVALUE(\"1900-02-29\")+0", "60"),
        ("DATEVALUE(\"1900-01-01\")+0", "1"),
        ("DATEVALUE(\"2/29/1900\")", "#VALUE!"),
        ("WEEKNUM(1,21)", "52"),
        ("WEEKNUM(2,21)", "1"),
        ("WEEKNUM(60,21)", "9"),
        ("DATEDIF(1,61,\"yd\")", "60"),
        ("DATEDIF(31,61,\"md\")", "-1"),
        ("DATEDIF(59,61,\"d\")", "2"),
    ]);
}

#[test]
fn criteria_with_an_operator_match_cells_of_the_operand_type() {
    let mut workbook = Workbook::new();
    let cells = [
        ("A1", CellValue::Number(1.0)),
        ("A2", "a".into()),
        ("A3", "c".into()),
        ("A4", true.into()),
        ("A5", "".into()),
        ("A8", "B".into()),
    ];
    for (cell, value) in cells {
        workbook.set_cell_value(SHEET, cell, value).unwrap();
    }
    workbook.set_cell_formula(SHEET, "A6", "1/0").unwrap();
    for row in 1..=9 {
        let cell = format!("B{row}");
        workbook.set_cell_value(SHEET, &cell, 1.0).unwrap();
    }
    workbook.calculate_all().unwrap();
    for (criteria, count) in [
        ("<b", 2.0),
        ("<=b", 3.0),
        (">b", 1.0),
        (">=b", 2.0),
        ("<>b", 8.0),
        ("=b", 1.0),
        ("b", 1.0),
        ("<>", 7.0),
        ("=", 2.0),
        ("<>1", 8.0),
        (">0", 1.0),
        ("<2", 1.0),
        ("<TRUE", 0.0),
        ("TRUE", 1.0),
        ("<>TRUE", 8.0),
        (">=TRUE", 1.0),
    ] {
        // Every value to add is 1, so the sums are the counts, too.
        for formula in [
            format!("COUNTIF(A1:A9,\"{criteria}\")"),
            format!("COUNTIFS(A1:A9,\"{criteria}\")"),
            format!("SUMIF(A1:A9,\"{criteria}\",B1:B9)"),
            format!("SUMIFS(B1:B9,A1:A9,\"{criteria}\")"),
        ] {
            let result = workbook.evaluate_formula(SHEET, &formula).unwrap();
            assert_eq!(result, CellValue::Number(count), "{formula}");
        }
        let average = if count > 0.0 {
            CellValue::Number(1.0)
        } else {
            CellValue::Error("#DIV/0!".to_string())
        };
        for formula in [
            format!("AVERAGEIF(A1:A9,\"{criteria}\",B1:B9)"),
            format!("AVERAGEIFS(B1:B9,A1:A9,\"{criteria}\")"),
        ] {
            let result = workbook.evaluate_formula(SHEET, &formula).unwrap();
            assert_eq!(result, average, "{formula}");
        }
    }
}

#[test]
fn address_quotes_the_sheet_names_that_excel_quotes() {
    let plain = [
        "A1",
        "a1",
        "A01",
        "XFD1",
        "XFE1",
        "ABC123",
        "Rate1",
        "a.b",
        "_x",
        "a_1",
        "a\\b",
        "\\a",
        "a?",
        "[b.xlsx]S",
        "\u{4e2d}",
        "\u{c9}t\u{e9}",
    ];
    let quoted = [
        "TRUE", "true", "FALSE", "R1C1", "R", "C", "RC", "R1", "C5", "r5", "rc5", "1abc", "2024",
        "a b", "a-b", "a!b", "a$b", ".a", "?a", "a#", "\u{20ac}",
    ];
    let workbook = Workbook::new();
    let address = |name: &str| {
        let formula = format!("ADDRESS(1,1,1,TRUE,\"{name}\")");
        workbook.evaluate_formula(SHEET, &formula).unwrap()
    };
    for name in plain {
        assert_eq!(address(name), CellValue::String(format!("{name}!$A$1")));
    }
    for name in quoted {
        assert_eq!(address(name), CellValue::String(format!("'{name}'!$A$1")));
    }
}

/// [`assert_measured_over`] with the numbers and texts of most tables.
fn assert_measured(cases: &[(&str, &str)]) {
    let data = [
        ("A1", "0.1"),
        ("A2", "0.2"),
        ("A3", "0.3"),
        ("A4", "'12%"),
        ("A5", "'5"),
        ("A6", "1.1"),
        ("A7", "1"),
        ("A8", "'abc"),
        ("I1", "1000.1"),
        ("I2", "-1000"),
        ("I3", "-0.1"),
        ("J1", "0.1"),
        ("J2", "0.2"),
        ("J3", "-0.3"),
    ];
    assert_measured_over(&data, cases);
}

/// The value of a cell as the tables write it: text after an apostrophe, a
/// formula after an equals sign, a logical value, or a number.
fn cell_value(text: &str) -> CellValue {
    if let Some(text) = text.strip_prefix('\'') {
        return CellValue::String(text.to_string());
    }
    if let Some(formula) = text.strip_prefix('=') {
        return CellValue::Formula {
            expr: formula.to_string(),
            result: None,
        };
    }
    match text {
        "TRUE" => CellValue::Bool(true),
        "FALSE" => CellValue::Bool(false),
        _ => CellValue::Number(text.parse().unwrap()),
    }
}

/// Asserts results as Excel gave them, to 13 digits or more, of formulas over
/// `data`, the cells of the sheet D.
fn assert_measured_over(data: &[(&str, &str)], cases: &[(&str, &str)]) {
    let mut workbook = Workbook::new();
    workbook.new_sheet("D").unwrap();
    for (cell, value) in data {
        workbook
            .set_cell_value("D", cell, cell_value(value))
            .unwrap();
    }
    for (row, (formula, _)) in (1..).zip(cases) {
        workbook
            .set_cell_formula(SHEET, &format!("A{row}"), formula)
            .unwrap();
    }
    workbook.calculate_all().unwrap();
    for (row, (formula, expected)) in (1..).zip(cases) {
        let stored = |cell: String| match workbook.get_cell_value(SHEET, &cell).unwrap() {
            CellValue::Formula {
                result: Some(result),
                ..
            } => *result,
            other => panic!("{formula} is stored as {other:?}"),
        };
        for result in [
            workbook.evaluate_formula(SHEET, formula).unwrap(),
            // Calculates the formula of the cell on demand.
            workbook
                .evaluate_formula(SHEET, &format!("A{row}"))
                .unwrap(),
            stored(format!("A{row}")),
        ] {
            match result {
                CellValue::Number(number) | CellValue::Date(number) => {
                    let expected: f64 = expected.parse().unwrap_or(f64::NAN);
                    assert!(
                        (number - expected).abs() <= 1e-11 * expected.abs(),
                        "{formula} gives {number:e}, not {expected:e}"
                    );
                }
                CellValue::Bool(truth) => {
                    assert_eq!(truth.to_string().to_uppercase(), *expected, "{formula}");
                }
                CellValue::String(text) => assert_eq!(format!("'{text}"), *expected, "{formula}"),
                CellValue::Error(code) => assert_eq!(code, *expected, "{formula}"),
                // A formula cell never holds a blank, which reads as 0.
                CellValue::Empty => assert_eq!(*expected, "0", "{formula}"),
                other => panic!("{formula} gives {other:?}"),
            }
        }
    }
}

#[test]
fn sums_that_cancel_out_are_zero() {
    assert_measured(&[
        ("0.1+0.2-0.3", "0"),
        ("(0.1+0.2-0.3)", "5.551115123126E-17"),
        ("(0.1+0.2)-0.3", "0"),
        ("0.3-0.2-0.1", "0"),
        ("1.1-1-0.1", "0"),
        ("-0.3+0.2+0.1", "0"),
        ("-0.3+(0.1+0.2)", "0"),
        ("1-0.9-0.1", "0"),
        ("1000.1-1000-0.1", "2.27318164292E-14"),
        ("1.1-1.1000000000000001", "0"),
        ("D!A1+D!A2-D!A3", "0"),
        ("D!A1+D!A2-D!A3=0", "FALSE"),
        ("IF(D!A1+D!A2-D!A3=0,1,2)", "2"),
        ("ABS(D!A1+D!A2-D!A3)", "5.551115123126E-17"),
        ("(D!A1+D!A2-D!A3)*1E17", "5.551115123126"),
        ("D!A1+D!A2-D!A3&\"\"", "'5.55111512312578E-17"),
        ("ROUND(0.1+0.2-0.3,20)", "5.551E-17"),
        ("SUM(0.1,0.2,-0.3)", "0"),
        ("SUM(D!A1:A2,-0.3)", "0"),
        ("SUM(D!A1:A2)-0.3", "0"),
        ("SUM(D!A1:A2)-D!A3+0", "5.551115123126E-17"),
        ("1*(0.1+0.2-0.3)", "5.551115123126E-17"),
        ("1/3+1/3+1/3-1", "0"),
        ("4/3-1-1/3", "0"),
        ("(4/3-1)*3-1", "0"),
        ("1E16+1-1E16", "0"),
        ("100000.1-100000-0.1", "5.820760540232E-12"),
        ("1.0000000000001-1", "9.992007221626E-14"),
        ("1.00000000000001-1", "9.992007221626E-15"),
        ("1.000000000000001-1", "0"),
        ("SUM(1.1,-1,-0.1)", "0"),
        ("AVERAGE(0.1,0.2,-0.3)", "0"),
        ("SUM(0.1,0.2,-0.3)*1E17", "0"),
        ("SUM(1000.1,-1000,-0.1)", "2.27318164292E-14"),
        ("SUM(D!I1:I3)", "2.27318164292E-14"),
        ("SUM(D!I1:I3)*1E14", "2.27318164292"),
        ("SUM(-0.1,1000.1,-1000)", "0"),
        ("SUM(-1000,1000.1,-0.1)", "2.27318164292E-14"),
        ("1000.1-1000-0.1", "2.27318164292E-14"),
        ("SUM(D!J1:J3)", "0"),
        ("SUM(D!J1:J3)*1E17", "0"),
        ("SUMIF(D!J1:J3,\"<>9\")*1E17", "5.551115123126"),
        ("SUMIF(D!J1:J3,\"<>9\")", "5.551115123126E-17"),
        ("SUMIFS(D!J1:J3,D!J1:J3,\"<>9\")*1E17", "5.551115123126"),
        ("AVERAGE(D!J1:J3)*1E17", "0"),
        ("AVERAGE(D!I1:I3)*1E14", "0.757727214307"),
        ("SUM(D!J1:J2,D!J3)*1E17", "0"),
        ("SUM(SUM(D!J1:J2),D!J3)*1E17", "0"),
        ("SUM(0.1,0.2,-0.3,0)*1E17", "5.551115123126"),
        ("SUM(0,0.1,0.2,-0.3)*1E17", "0"),
        ("SUM(0.1,0.2,-0.3,1E-17)*1E17", "6.551115123126"),
        ("SUM(1,-1,0.1,0.2,-0.3)*1E17", "0"),
        ("AVERAGE(0.1,0.2,-0.3)*1E17", "0"),
        ("SUM(0.3,-0.2,-0.1)*1E17", "0"),
        ("SUM(1,1E-16,-1)*1E17", "0"),
        ("-(0.1+0.2-0.3)", "-5.551115123126E-17"),
        ("+0.1+0.2-0.3", "0"),
        ("-0.3+0.1+0.2", "0"),
        ("(0.1+0.2)-(0.3)", "0"),
        ("0.1+0.2+-0.3", "0"),
        ("IF(TRUE,0.1+0.2-0.3)", "5.551115123126E-17"),
        ("IF(TRUE,0.1+0.2-0.3)*1E17", "5.551115123126"),
        ("0.1+0.2-0.3%", "0.297"),
        ("((0.1+0.2-0.3))", "5.551115123126E-17"),
    ]);
}

#[test]
fn a_difference_is_zero_fifty_binary_exponents_below_its_operands() {
    let cases = [
        (1.0, 1.000_000_000_000_028_4, false),
        (1.0, 1.000_000_000_000_014_2, false),
        (1.0, 1.000_000_000_000_007, false),
        (1.0, 1.000_000_000_000_003_6, false),
        (1.0, 1.000_000_000_000_001_8, false),
        (1.0, 1.000_000_000_000_000_9, true),
        (1.0, 1.000_000_000_000_000_4, true),
        (1.0, 1.000_000_000_000_000_2, true),
        (1.5, 1.500_000_000_000_028_4, false),
        (1.5, 1.500_000_000_000_014_2, false),
        (1.5, 1.500_000_000_000_007, false),
        (1.5, 1.500_000_000_000_003_6, false),
        (1.5, 1.500_000_000_000_001_8, false),
        (1.5, 1.500_000_000_000_000_9, true),
        (1.5, 1.500_000_000_000_000_4, true),
        (1.5, 1.500_000_000_000_000_2, true),
        (1.999, 1.999_000_000_000_028_5, false),
        (1.999, 1.999_000_000_000_014_3, false),
        (1.999, 1.999_000_000_000_007_2, false),
        (1.999, 1.999_000_000_000_003_7, false),
        (1.999, 1.999_000_000_000_001_9, false),
        (1.999, 1.999_000_000_000_001, true),
        (1.999, 1.999_000_000_000_000_6, true),
        (1.999, 1.999_000_000_000_000_3, true),
        (3.0, 3.000_000_000_000_057, false),
        (3.0, 3.000_000_000_000_028_4, false),
        (3.0, 3.000_000_000_000_014, false),
        (3.0, 3.000_000_000_000_007, false),
        (3.0, 3.000_000_000_000_003_6, false),
        (3.0, 3.000_000_000_000_001_8, true),
        (3.0, 3.000_000_000_000_001, true),
        (3.0, 3.000_000_000_000_000_4, true),
        (1_000.0, 1_000.000_000_000_014_6, false),
        (1_000.0, 1_000.000_000_000_007_3, false),
        (1_000.0, 1_000.000_000_000_003_6, false),
        (1_000.0, 1_000.000_000_000_001_8, false),
        (1_000.0, 1_000.000_000_000_000_9, false),
        (1_000.0, 1_000.000_000_000_000_5, true),
        (1_000.0, 1_000.000_000_000_000_2, true),
        (1_000.0, 1_000.000_000_000_000_1, true),
        (0.1, 0.100_000_000_000_001_78, false),
        (0.1, 0.100_000_000_000_000_9, false),
        (0.1, 0.100_000_000_000_000_45, false),
        (0.1, 0.100_000_000_000_000_23, false),
        (0.1, 0.100_000_000_000_000_12, false),
        (0.1, 0.100_000_000_000_000_06, true),
        (0.1, 0.100_000_000_000_000_03, true),
        (0.1, 0.100_000_000_000_000_02, true),
    ];
    for (a, b, cancels) in cases {
        let mut workbook = Workbook::new();
        for (cell, number) in [("A1", a), ("B1", b), ("C1", -b)] {
            workbook.set_cell_value(SHEET, cell, number).unwrap();
        }
        for (formula, difference) in [
            ("A1-B1", a - b),
            ("B1-A1", b - a),
            ("SUM(A1,-B1)", a - b),
            ("A1+C1", a - b),
        ] {
            let expected = if cancels { 0.0 } else { difference };
            assert_eq!(
                workbook.evaluate_formula(SHEET, formula).unwrap(),
                CellValue::Number(expected),
                "{formula} for {a} and {b}"
            );
        }
    }
}

#[test]
fn odd_roots_of_negative_numbers_are_real() {
    assert_measured(&[
        ("(-8)^(1/3)", "-2"),
        ("POWER(-8,1/3)", "-2"),
        ("(-32)^(1/5)", "-2"),
        ("(-32)^0.2", "-2"),
        ("(-4)^0.5", "#NUM!"),
        ("(-8)^(2/3)", "#NUM!"),
        ("(-1)^(1/7)", "-1"),
        ("(-27)^0.333333333333333", "-3"),
        ("(-27)^0.3333", "#NUM!"),
        ("(-8)^(-1/3)", "-0.5"),
    ]);
}

#[test]
fn text_compares_without_case_width_or_kana() {
    assert_measured(&[
        ("\"ß\"=\"ss\"", "TRUE"),
        ("\"æ\"=\"ae\"", "FALSE"),
        ("\"œ\"=\"oe\"", "FALSE"),
        ("\"é\"=\"e\"", "FALSE"),
        ("\"ﬁ\"=\"fi\"", "TRUE"),
        ("\"ı\"=\"i\"", "FALSE"),
        ("\"a-b\"=\"ab\"", "FALSE"),
        ("\"-a\"<\"a\"", "TRUE"),
        ("\"a\"<\"B\"", "TRUE"),
        ("\"_\"<\"a\"", "TRUE"),
        ("\"1\"<\"a\"", "TRUE"),
        ("\"é\"<\"f\"", "TRUE"),
        ("\"ａ\"=\"a\"", "TRUE"),
        ("\"ア\"=\"ｱ\"", "TRUE"),
        ("\"あ\"=\"ア\"", "TRUE"),
    ]);
}

#[test]
fn text_becomes_the_number_it_spells() {
    assert_measured(&[
        ("VALUE(\"12%\")", "0.12"),
        ("VALUE(\" 12% \")", "0.12"),
        ("VALUE(\"1,234\")", "1234"),
        ("VALUE(\"1,23\")", "#VALUE!"),
        ("VALUE(\"1,2,3\")", "#VALUE!"),
        ("VALUE(\"(5)\")", "-5"),
        ("VALUE(\"(5%)\")", "-0.05"),
        ("VALUE(\"+5\")", "5"),
        ("VALUE(\"--5\")", "#VALUE!"),
        ("VALUE(\"1e3\")", "1000"),
        ("VALUE(\"1E+3\")", "1000"),
        ("VALUE(\"1 1/2\")", "1.5"),
        ("VALUE(\"0 3/4\")", "0.75"),
        ("VALUE(\"12:30\")", "0.520833333333"),
        ("VALUE(\"1:2:3\")", "0.043090277778"),
        ("VALUE(\"25:00\")", "1.041666666667"),
        ("VALUE(\"12:30 PM\")", "0.520833333333"),
        ("VALUE(\"2024-01-02\")", "45293"),
        ("VALUE(\"2024-01-02 12:00\")", "45293.5"),
        ("VALUE(\"2 Jan 2024\")", "45293"),
        ("VALUE(\"\")", "#VALUE!"),
        ("VALUE(\" \")", "#VALUE!"),
        ("VALUE(\"5-\")", "#VALUE!"),
        ("VALUE(\"% 5\")", "0.05"),
        ("VALUE(\"0x10\")", "#VALUE!"),
        ("VALUE(\"TRUE\")", "#VALUE!"),
        ("VALUE(\"１２\")", "#VALUE!"),
        ("VALUE(\"1 234\")", "#VALUE!"),
        ("VALUE(\"5 %\")", "0.05"),
        ("VALUE(\"1,234.5%\")", "12.345"),
        ("VALUE(\"30/1/2024\")", "#VALUE!"),
        ("VALUE(\"13/13/2024\")", "#VALUE!"),
        ("VALUE(\"1900-01-01\")", "1"),
        ("VALUE(\"1899-12-31\")", "#VALUE!"),
        ("VALUE(\"24:00\")", "1"),
        ("VALUE(\"0:0\")", "0"),
        ("VALUE(\"1:60\")", "0.083333333333"),
        ("VALUE(\"1:2:60\")", "0.04375"),
        ("VALUE(\"12 AM\")", "0"),
        ("VALUE(\"1.5:30\")", "#VALUE!"),
        ("\"12%\"+0", "0.12"),
        ("\"1,234\"*1", "1234"),
        ("-\"5\"", "-5"),
        ("\"12:30\"+0", "0.520833333333"),
        ("SUM(\"12%\",1)", "1.12"),
        ("SUM(D!A4:A5,1)", "1"),
        ("SUM(D!A4,1)", "1"),
        (
            "COUNT(\"12%\",\"x\",\"1,234\",\"12:30\",\" 3 \",\"(5)\")",
            "5",
        ),
        ("COUNT(D!A4:A5)", "0"),
        ("HOUR(\"12:30 PM\")", "12"),
        ("ABS(\"(5)\")", "5"),
        ("SUM(\"x\",1)", "#VALUE!"),
        ("MAX(\"12%\",0)", "0.12"),
        ("AVERAGE(\"50%\",\"1\")", "0.75"),
        ("N(\"5\")", "0"),
        ("\"5\"=5", "FALSE"),
        ("IF(\"TRUE\",1,2)", "1"),
        ("\"TRUE\"+0", "#VALUE!"),
        ("NOT(\"FALSE\")", "TRUE"),
        ("IF(\"1\",1,2)", "#VALUE!"),
        ("DATEVALUE(\"12:30\")", "0"),
        ("DATEVALUE(\"2024-01-02 12:00\")", "45293"),
    ]);
}

#[test]
fn numbers_in_formulas_have_fifteen_digits() {
    assert_measured(&[
        ("ROUND(1.4999999999999998,0)", "1"),
        ("123456789012345678&\"\"", "'123456789012345000"),
        ("0.1234567890123456789*1E15", "123456789012300"),
        ("999999999999999999&\"\"", "'999999999999999000"),
        ("1.23456789012345678E+20", "1.234567890123E+20"),
    ]);
}

#[test]
fn date_counts_days_outside_16_bits_as_the_largest() {
    assert_measured(&[
        ("DATE(2024,1,40000)", "78058"),
        ("DATE(2024,1,-40000)", "78058"),
        ("DATE(2024,40000,1)", "#NUM!"),
        ("DATE(2024,-40000,1)", "#NUM!"),
    ]);
}

#[test]
fn approximate_lookups_and_result_vectors() {
    let data = [
        ("B1", "1"),
        ("B2", "'a"),
        ("B3", "3"),
        ("B4", "TRUE"),
        ("B5", "'b"),
        ("B6", "5"),
        ("C1", "10"),
        ("C2", "20"),
        ("C3", "30"),
        ("C4", "40"),
        ("C5", "50"),
        ("C6", "60"),
        ("D1", "1"),
        ("D2", "5"),
        ("D3", "3"),
        ("D4", "7"),
        ("D5", "2"),
        ("D6", "9"),
        ("D7", "4"),
        ("E1", "9"),
        ("E2", "7"),
        ("E3", "7"),
        ("E4", "4"),
        ("E5", "1"),
        ("H1", "=1/0"),
        ("H2", "2"),
        ("H3", "3"),
        ("K1", "1"),
        ("K2", "11"),
        ("K3", "100"),
        ("L1", "2"),
        ("L2", "22"),
        ("L3", "200"),
        ("M1", "3"),
        ("M2", "33"),
        ("M3", "300"),
        ("N1", "4"),
        ("N2", "44"),
        ("N3", "400"),
        ("O1", "5"),
        ("O2", "55"),
        ("O3", "500"),
        ("P1", "6"),
        ("P2", "66"),
        ("P3", "600"),
        ("XFD1", "8"),
        ("XFD2", "9"),
        ("R1", "1"),
        ("R2", "2"),
        ("R3", "3"),
        ("S1", "10"),
        ("S3", "=D!R3*100"),
        ("S4", "'"),
    ];
    assert_measured_over(
        &data,
        &[
            ("MATCH(4,D!D1:D7,2)", "1"),
            ("MATCH(4,D!D1:D7,-2)", "#N/A"),
            ("MATCH(4,D!D1:D7,0.5)", "1"),
            ("MATCH(4,D!D1:D7,-0.5)", "#N/A"),
            ("MATCH(4,D!D1:D7,1.9)", "1"),
            ("MATCH(4,D!D1:D7,100)", "1"),
            ("MATCH(4,D!D1:D7,TRUE)", "1"),
            ("MATCH(4,D!D1:D7,\"\")", "#VALUE!"),
            ("MATCH(4,D!D1:D7,)", "7"),
            ("MATCH(4,D!D1:D7)", "1"),
            ("MATCH(1,D!D1,0)", "1"),
            ("MATCH(1,D!D1,1)", "1"),
            ("VLOOKUP(1,D!D1,1,FALSE)", "1"),
            ("VLOOKUP(1,D!D1,1)", "1"),
            ("HLOOKUP(1,D!D1,1,FALSE)", "1"),
            ("LOOKUP(1,D!D1)", "1"),
            ("LOOKUP(1,D!D1,D!C1)", "10"),
            ("MATCH(4,D!D1:E7,1)", "#N/A"),
            ("MATCH(4,D!D1:E7,0)", "#N/A"),
            ("LOOKUP(3,D!R1:R3,D!S1)", "0"),
            ("LOOKUP(3,D!R1:R3,D!S1:S1)", "0"),
            ("LOOKUP(3,D!R1:R3,D!S1:S2)", "300"),
            ("LOOKUP(2,D!R1:R3,D!S1:S3)", "0"),
            ("LOOKUP(3,D!R1:R3,D!K2:L2)", "33"),
            ("LOOKUP(3,D!R1:R3,D!XFC1:XFD1)", "0"),
            ("LOOKUP(3,D!R1:R3,D!XFD1)", "0"),
            ("LOOKUP(2,D!K1:P1,D!R1:R2)", "2"),
            ("LOOKUP(4,D!K1:P1,D!C1:C2)", "40"),
            ("LOOKUP(4,D!K1:P1,D!C1)", "0"),
            ("LOOKUP(2,D!K1:M2,D!C1:C3)", "20"),
            ("LOOKUP(3,D!K1:P3)", "300"),
            ("LOOKUP(4,D!K1:P3,D!C1:C6)", "40"),
            ("LOOKUP(4,D!K1:P3,D!K2:P2)", "44"),
            ("LOOKUP(2,D!K1:L2)", "2"),
            ("LOOKUP(1,D!K1:M3)", "3"),
            ("LOOKUP(11,D!K1:M3)", "33"),
            ("LOOKUP(0,D!R1:R3,D!B1:C3)", "#N/A"),
            ("LOOKUP(3,D!R1:R3,D!C1:XFD1)", "9"),
            ("LOOKUP(1,D!H1:H3)", "#N/A"),
            ("LOOKUP(3,D!R1:R3,D!H1:H2)", "3"),
            ("LOOKUP(1,D!R1:R3,D!H1:H2)", "#DIV/0!"),
            ("LOOKUP(D!Z1,D!D1:D7)", "#N/A"),
            ("LOOKUP(\"b\",D!B1:B6,D!C1:C6)", "50"),
            ("LOOKUP(3,D!R1:R3,D!A1048576)", "0"),
            ("LOOKUP(3,D!R1:R3,D!A1048575:A1048576)", "0"),
            ("LOOKUP(1/0,D!R1:R3)", "#DIV/0!"),
            ("HLOOKUP(4,D!K1:P3,2)", "44"),
            ("HLOOKUP(4.5,D!K1:P3,3,TRUE)", "400"),
            ("HLOOKUP(TRUE,D!K1:P3,3,TRUE)", "#N/A"),
            ("VLOOKUP(TRUE,D!B1:C6,2)", "40"),
            ("VLOOKUP(\"a\",D!B1:C6,2)", "20"),
            ("VLOOKUP(4,D!D1:E7,2)", "9"),
            ("VLOOKUP(0,D!B1:C6,2)", "#N/A"),
            ("VLOOKUP(9,D!B1:C6,3)", "#REF!"),
            ("VLOOKUP(0,D!B1:C6,3)", "#N/A"),
        ],
    );
}

#[test]
fn criteria_ranges_need_one_shape() {
    let data = [
        ("G1", "1"),
        ("G2", "2"),
        ("G3", "3"),
        ("H1", "=1/0"),
        ("H2", "2"),
        ("H3", "3"),
        ("K1", "1"),
        ("K2", "11"),
        ("K3", "100"),
        ("L1", "2"),
        ("L2", "22"),
        ("L3", "200"),
        ("M1", "3"),
        ("M2", "33"),
        ("M3", "300"),
        ("N1", "4"),
        ("N2", "44"),
        ("N3", "400"),
        ("R1", "1"),
        ("R2", "2"),
        ("R3", "3"),
        ("S1", "10"),
        ("S3", "=D!R3*100"),
        ("S4", "'"),
    ];
    assert_measured_over(
        &data,
        &[
            ("SUMIFS(D!G1:G3,D!R1:R2,\">0\")", "#VALUE!"),
            ("SUMIFS(D!H1:H3,D!R1:R2,\">0\")", "#VALUE!"),
            ("SUMIFS(D!G1:G3,D!R1:R2,1/0)", "#VALUE!"),
            ("SUMIFS(D!G1:G3,D!R1:R3,\">0\",D!S1:S2,\">0\")", "#VALUE!"),
            ("SUMIFS(D!G1:G3,D!K1:M1,\">0\")", "#VALUE!"),
            ("SUMIFS(D!G1:H2,D!K1:L2,\">0\")", "#DIV/0!"),
            ("SUMIFS(D!G1:H2,D!K1:N1,\">0\")", "#VALUE!"),
            ("COUNTIFS(D!G1:G3,\"x\",D!R1:R2,\">0\")", "#VALUE!"),
            ("COUNTIFS(D!G1:G3,\">0\",D!R1,\">0\")", "#VALUE!"),
            ("COUNTIFS(D!G1,\">0\",D!R1,\">0\")", "1"),
            ("COUNTIFS(D!G1,\">0\",D!R1:R2,\">0\")", "#VALUE!"),
            ("AVERAGEIFS(D!G1:G3,D!R1:R2,\"x\")", "#VALUE!"),
            ("AVERAGEIFS(D!G1:G3,D!R1:R4,\">0\")", "#VALUE!"),
            ("SUMIFS(D!G:G,D!R:R,\">0\")", "6"),
            ("SUMIFS(D!G1:G3,D!R:R,\">0\")", "#VALUE!"),
            ("SUMIFS(D!G1:G3,D!R1:R2,D!H1)", "#VALUE!"),
            ("SUMIFS(D!H1:H3,D!R1:R3,\">0\")", "#DIV/0!"),
            ("IFERROR(SUMIFS(D!G1:G3,D!R1:R2,\">0\"),\"e\")", "'e"),
            ("AVERAGEIF(D!R1:R3,\">0\",D!G1)", "2"),
        ],
    );
}

#[test]
fn numbers_dates_and_times_in_text() {
    let data = [];
    assert_measured_over(
        &data,
        &[
            ("VALUE(\"-  5\")", "-5"),
            ("VALUE(\"+ 5\")", "5"),
            ("VALUE(\"- 5%\")", "-0.05"),
            ("VALUE(\"- 1 1/2\")", "-1.5"),
            ("VALUE(\"1,2345\")", "12345"),
            ("VALUE(\"12345,678\")", "12345678"),
            ("VALUE(\"1,234,56\")", "#VALUE!"),
            ("VALUE(\"0,123\")", "#VALUE!"),
            ("VALUE(\"0,000\")", "#VALUE!"),
            ("VALUE(\"1234,567,890\")", "1234567890"),
            ("VALUE(\"12,34,567\")", "#VALUE!"),
            ("VALUE(\"1,234567\")", "1234567"),
            ("VALUE(\"(1234,567)\")", "-1234567"),
            ("VALUE(\"1234,567 1/2\")", "1234567.5"),
            ("VALUE(\"2024-01-02 24:00\")", "45294"),
            ("VALUE(\"2024-01-02 12:60\")", "45293.541666666664"),
            ("VALUE(\"2024-01-02 12:00:60\")", "45293.50069444445"),
            ("VALUE(\"2024-01-02 9999:00\")", "45709.625"),
            ("VALUE(\"2024-01-02 10000:00\")", "#VALUE!"),
            ("VALUE(\"2024-01-02 13:00 PM\")", "#VALUE!"),
            ("DATEVALUE(\"2024-01-02 25:00\")", "45294"),
            ("DATEVALUE(\"25:00\")", "1"),
            ("DATE(2024,1,1E10)", "78058"),
            ("DATE(2024,1,1E300)", "78058"),
            ("DATE(2024,1,-1E300)", "78058"),
            ("DATE(2024,1,2147483648)", "78058"),
            ("DATE(2024,3E9,1)", "#NUM!"),
            ("DATE(3E9,1,1)", "#NUM!"),
            ("VALUE(\"12:9999\")", "7.44375"),
            ("VALUE(\"1:10000\")", "#VALUE!"),
            ("VALUE(\"25:60\")", "#VALUE!"),
            ("VALUE(\"1:60:60\")", "#VALUE!"),
            ("VALUE(\"0:60:00\")", "0.041666666666666664"),
            ("VALUE(\"0:99:99\")", "#VALUE!"),
            ("VALUE(\"01,234\")", "1234"),
            ("VALUE(\"0,1234\")", "#VALUE!"),
            ("VALUE(\"1,2345,678\")", "12345678"),
            ("VALUE(\"00,123\")", "#VALUE!"),
            ("VALUE(\"001,234\")", "1234"),
            ("VALUE(\"10,000\")", "10000"),
            ("VALUE(\"0123,456\")", "123456"),
            ("VALUE(\"1234567,890\")", "1234567890"),
            ("VALUE(\"1,234567,890\")", "1234567890"),
            ("VALUE(\"-0,123\")", "#VALUE!"),
            ("VALUE(\"1,2345.5\")", "12345.5"),
            ("VALUE(\"1,234.5,6\")", "#VALUE!"),
            ("VALUE(\"0,123.5\")", "#VALUE!"),
            ("VALUE(\"1,234,5678\")", "12345678"),
            ("VALUE(\"(- 5)\")", "#VALUE!"),
            ("VALUE(\"24:60\")", "#VALUE!"),
            ("VALUE(\"23:60\")", "1"),
            ("VALUE(\"2024-01-02 25:60\")", "#VALUE!"),
            ("VALUE(\"2024-01-02 12:9999\")", "45300.44375"),
            ("VALUE(\"12:60 PM\")", "#VALUE!"),
            ("VALUE(\"1:2:9999\")", "0.15878472222222223"),
            ("VALUE(\"24:00:60\")", "#VALUE!"),
            ("VALUE(\"12:00:60 PM\")", "#VALUE!"),
            ("VALUE(\"2024-01-02 12:60 PM\")", "#VALUE!"),
            ("VALUE(\"1:2:60.5\")", "#VALUE!"),
            ("VALUE(\"1:60:00.5\")", "#VALUE!"),
        ],
    );
}

#[test]
fn table_lines_and_match_flags() {
    let data = [
        ("A1", "1"),
        ("A2", "3"),
        ("A3", "5"),
        ("B1", "10"),
        ("B2", "30"),
        ("B3", "50"),
        ("C1", "'ａbc"),
        ("C2", "'straße"),
        ("C3", "'アイ"),
        ("C4", "'ﬁn"),
        ("C5", "'ｶﾞ"),
        ("C6", "'éa"),
        ("C7", "'ſa"),
        ("E1", "=1/0"),
        ("E2", "=NA()"),
        ("E3", "2"),
    ];
    assert_measured_over(
        &data,
        &[
            ("VLOOKUP(3,D!A1:B3,0)", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,-1)", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,3)", "#REF!"),
            ("VLOOKUP(3,D!A1:B3,2)", "30"),
            ("VLOOKUP(3,D!A1:B3,0.9)", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,\"\")", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,0,TRUE)", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,-1,TRUE)", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,3,TRUE)", "#REF!"),
            ("VLOOKUP(3,D!A1:B3,2,TRUE)", "30"),
            ("VLOOKUP(3,D!A1:B3,0.9,TRUE)", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,\"\",TRUE)", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,0,FALSE)", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,-1,FALSE)", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,3,FALSE)", "#REF!"),
            ("VLOOKUP(3,D!A1:B3,2,FALSE)", "30"),
            ("VLOOKUP(3,D!A1:B3,0.9,FALSE)", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,\"\",FALSE)", "#VALUE!"),
            ("VLOOKUP(0,D!A1:B3,0)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,-1)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,3)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,2)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,0.9)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,\"\")", "#VALUE!"),
            ("VLOOKUP(0,D!A1:B3,0,TRUE)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,-1,TRUE)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,3,TRUE)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,2,TRUE)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,0.9,TRUE)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,\"\",TRUE)", "#VALUE!"),
            ("VLOOKUP(0,D!A1:B3,0,FALSE)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,-1,FALSE)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,3,FALSE)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,2,FALSE)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,0.9,FALSE)", "#N/A"),
            ("VLOOKUP(0,D!A1:B3,\"\",FALSE)", "#VALUE!"),
            ("VLOOKUP(2,D!A1:B3,0)", "#VALUE!"),
            ("VLOOKUP(2,D!A1:B3,-1)", "#VALUE!"),
            ("VLOOKUP(2,D!A1:B3,3)", "#REF!"),
            ("VLOOKUP(2,D!A1:B3,2)", "10"),
            ("VLOOKUP(2,D!A1:B3,0.9)", "#VALUE!"),
            ("VLOOKUP(2,D!A1:B3,\"\")", "#VALUE!"),
            ("VLOOKUP(2,D!A1:B3,0,TRUE)", "#VALUE!"),
            ("VLOOKUP(2,D!A1:B3,-1,TRUE)", "#VALUE!"),
            ("VLOOKUP(2,D!A1:B3,3,TRUE)", "#REF!"),
            ("VLOOKUP(2,D!A1:B3,2,TRUE)", "10"),
            ("VLOOKUP(2,D!A1:B3,0.9,TRUE)", "#VALUE!"),
            ("VLOOKUP(2,D!A1:B3,\"\",TRUE)", "#VALUE!"),
            ("VLOOKUP(2,D!A1:B3,0,FALSE)", "#N/A"),
            ("VLOOKUP(2,D!A1:B3,-1,FALSE)", "#N/A"),
            ("VLOOKUP(2,D!A1:B3,3,FALSE)", "#N/A"),
            ("VLOOKUP(2,D!A1:B3,2,FALSE)", "#N/A"),
            ("VLOOKUP(2,D!A1:B3,0.9,FALSE)", "#N/A"),
            ("VLOOKUP(2,D!A1:B3,\"\",FALSE)", "#VALUE!"),
            ("HLOOKUP(1,D!A1:B3,0)", "#VALUE!"),
            ("HLOOKUP(0,D!A1:B3,0)", "#N/A"),
            ("HLOOKUP(0,D!A1:B3,0,FALSE)", "#N/A"),
            ("HLOOKUP(1,D!A1:B3,4)", "#REF!"),
            ("HLOOKUP(0,D!A1:B3,4)", "#N/A"),
            ("HLOOKUP(0,D!A1:B3,4,FALSE)", "#N/A"),
            ("HLOOKUP(1,D!A1:B3,2)", "3"),
            ("HLOOKUP(0,D!A1:B3,2)", "#N/A"),
            ("HLOOKUP(0,D!A1:B3,2,FALSE)", "#N/A"),
            ("LOOKUP(1,D!E1:E3,D!A1:B2)", "#N/A"),
            ("LOOKUP(9,D!A1:A3,D!A1:B2)", "#N/A"),
            ("LOOKUP(0,D!A1:A3,D!B1)", "#N/A"),
            ("LOOKUP(9,D!A1:A3,D!A1:B1)", "'ａbc"),
            ("LOOKUP(\"x\",D!A1:A3)", "#N/A"),
            ("MATCH(D!E2,D!A1:A3,1)", "#N/A"),
            ("MATCH(9,D!A1:A3,\"1\")", "3"),
            ("MATCH(9,D!A1:A3,\"x\")", "#VALUE!"),
            ("MATCH(3,D!A1:A3,1/0)", "#DIV/0!"),
            ("MATCH(3,D!A1:B3,1/0)", "#DIV/0!"),
            ("VLOOKUP(0,D!A1:B3,1/0)", "#DIV/0!"),
            ("VLOOKUP(3,D!A1:B3,2,\"x\")", "#VALUE!"),
            ("VLOOKUP(3,D!A1:B3,2,\"FALSE\")", "30"),
            ("VLOOKUP(2,D!A1:B3,2,\"FALSE\")", "#N/A"),
            ("VLOOKUP(2,D!A1:B3,2,\"0\")", "#VALUE!"),
        ],
    );
}

#[test]
fn characters_match_one_by_one() {
    let data = [
        ("C1", "'ａbc"),
        ("C2", "'straße"),
        ("C3", "'アイ"),
        ("C4", "'ﬁn"),
        ("C5", "'ｶﾞ"),
        ("C6", "'éa"),
        ("C7", "'ſa"),
        ("H1", "'x"),
        ("H2", "'X"),
        ("H3", "'a*b"),
        ("I1", "'ß"),
        ("I2", "'ss"),
        ("I3", "'ß"),
    ];
    assert_measured_over(
        &data,
        &[
            ("SEARCH(\"a\",D!C1)", "1"),
            ("SEARCH(\"A\",D!C1)", "1"),
            ("SEARCH(\"ａ\",D!C1)", "1"),
            ("SEARCH(\"ss\",D!C2)", "#VALUE!"),
            ("SEARCH(\"ß\",D!C2)", "5"),
            ("SEARCH(\"ẞ\",D!C2)", "5"),
            ("SEARCH(\"あ\",D!C3)", "1"),
            ("SEARCH(\"ｱ\",D!C3)", "1"),
            ("SEARCH(\"ア\",D!C3)", "1"),
            ("SEARCH(\"fi\",D!C4)", "#VALUE!"),
            ("SEARCH(\"ﬁ\",D!C4)", "1"),
            ("SEARCH(\"ガ\",D!C5)", "#VALUE!"),
            ("SEARCH(\"カ\",D!C5)", "1"),
            ("SEARCH(\"ｶ\",D!C5)", "1"),
            ("SEARCH(\"か\",D!C5)", "1"),
            ("SEARCH(\"e\",D!C6)", "#VALUE!"),
            ("SEARCH(\"É\",D!C6)", "1"),
            ("SEARCH(\"s\",D!C7)", "1"),
            ("SEARCH(\"S\",D!C7)", "1"),
            ("SEARCH(\"？b\",D!C1)", "#VALUE!"),
            ("SEARCH(\"?b\",D!C1)", "1"),
            ("COUNTIF(D!C1,\"＊\")", "0"),
            ("MATCH(\"＊\",D!C1,0)", "#N/A"),
            ("COUNTIF(D!C1,\"ａ？c\")", "0"),
            ("MATCH(\"ａ？c\",D!C1,0)", "#N/A"),
            ("COUNTIF(D!C1,\"a?c\")", "1"),
            ("MATCH(\"a?c\",D!C1,0)", "1"),
            ("COUNTIF(D!C1,\"*a~\")", "0"),
            ("MATCH(\"*a~\",D!C1,0)", "#N/A"),
            ("COUNTIF(D!C3,\"ｱ*\")", "1"),
            ("MATCH(\"ｱ*\",D!C3,0)", "1"),
            ("COUNTIF(D!C5,\"カ*\")", "1"),
            ("MATCH(\"カ*\",D!C5,0)", "1"),
            ("COUNTIF(D!C5,\"ガ*\")", "0"),
            ("MATCH(\"ガ*\",D!C5,0)", "#N/A"),
            ("COUNTIF(D!H3,\"*~*b\")", "1"),
            ("MATCH(\"*~*b\",D!H3,0)", "1"),
            ("COUNTIF(D!H3,\"*～*b\")", "0"),
            ("MATCH(\"*～*b\",D!H3,0)", "#N/A"),
            ("MATCH(\"ss\",D!I1:I3,1)", "3"),
            ("MATCH(\"ß\",D!I1:I3,1)", "3"),
            ("MATCH(\"ß\",D!I1:I3,-1)", "1"),
            ("MATCH(\"ss\",D!I1:I3,-1)", "1"),
            ("MATCH(\"ss\",D!I1:I3,0)", "2"),
            ("MATCH(\"x*\",D!H1:H2,1)", "2"),
        ],
    );
}

#[test]
fn criteria_compare_logical_values_and_errors() {
    let data = [
        ("A1", "1"),
        ("A2", "3"),
        ("A3", "5"),
        ("E1", "=1/0"),
        ("E2", "=NA()"),
        ("E3", "2"),
        ("F1", "'TRUE"),
        ("F2", "TRUE"),
        ("F3", "1"),
        ("F4", "'true"),
        ("G1", "'１"),
        ("G2", "'x"),
        ("G3", "1"),
    ];
    assert_measured_over(
        &data,
        &[
            ("COUNTIF(D!F1:F4,TRUE)", "1"),
            ("COUNTIF(D!F1:F4,\"TRUE\")", "1"),
            ("COUNTIF(D!F1:F4,\"=TRUE\")", "1"),
            ("COUNTIF(D!F1:F4,\"true\")", "1"),
            ("COUNTIF(D!F1:F4,\"<>TRUE\")", "3"),
            ("COUNTIF(D!F1:F4,\"<>FALSE\")", "4"),
            ("COUNTIF(D!F1:F4,\"FALSE\")", "0"),
            ("COUNTIF(D!F1:F4,D!F1)", "1"),
            ("COUNTIF(D!F1:F4,\"TRU*\")", "2"),
            ("COUNTIF(D!F1:F4,\">FALSE\")", "1"),
            ("COUNTIF(D!F1:F4,\">=TRUE\")", "1"),
            ("COUNTIF(D!G1:G3,\"1\")", "1"),
            ("COUNTIF(D!G1:G3,\"=1\")", "1"),
            ("COUNTIF(D!G1:G3,\"<>1\")", "2"),
            ("COUNTIF(D!G1:G3,\"１\")", "1"),
            ("COUNTIF(D!G1:G3,1)", "1"),
            ("SUMIFS(D!A1:A3,D!E1:E3,1/0)", "1"),
            ("SUMIFS(D!A1:A3,D!E1:E3,D!E1)", "1"),
            ("SUMIFS(D!A1:A3,D!A1:A3,1/0,D!A1:A2,1)", "#VALUE!"),
            ("COUNTIFS(D!A1:A3,1/0)", "0"),
            ("COUNTIFS(D!A1:A3,1/0,D!A1:A2,1)", "#VALUE!"),
            ("AVERAGEIFS(D!A1:A3,D!A1:A2,1/0)", "#VALUE!"),
        ],
    );
}

#[test]
fn match_searches_unsorted_lists_as_excel_does() {
    // Each list, and for every value that is looked up in it the position that
    // MATCH gives with the match types 1 and -1. A dot is a blank cell, a
    // hyphen #N/A. A question mark stands for a list of mixed types whose
    // result follows no known rule.
    let lists = [
        (
            "4 1 5 4 0 6 7 3 8 1 3 10 10 5 3 6 7 2",
            "2:2:1 5:5:- 8:9:- 11:18:- 0:-:5",
        ),
        (
            "5 b 6 9 6 d 11 7 8 2 #N/A 8 e 3 c 1 TRUE",
            "3:-:9 7:3:- d:6:- bb:2:- TRUE:17:17 FALSE:-:17",
        ),
        (
            "3 11 0 7 2 9 10 11 0 8 1 10 3 6 0 9 8 9",
            "2:11:2 5:11:- 8:15:- 11:18:- 0:9:3",
        ),
        (
            "11 FALSE 11 7 e",
            "3:-:4 7:-:4 d:-:5 bb:-:5 TRUE:2:- FALSE:2:2",
        ),
        (
            "5 8 1 11 6 3 0 10 8 1 9 7 7 8 10 7 5 5",
            "2:-:2 5:1:1 8:9:- 11:18:- 0:-:7",
        ),
        (
            "2 4 FALSE 2 9 h c 3 . c 0 3 10 TRUE 0",
            "3:8:- 7:15:- d:10:6 bb:-:10 TRUE:14:- FALSE:3:3",
        ),
        ("7 10 2 10 8 10", "2:3:3 5:3:2 8:5:- 11:6:- 0:-:6"),
        (
            "#N/A 2 1 9 TRUE f h 8 2 a h g",
            "3:3:- 7:3:- d:-:7 bb:-:7 TRUE:5:5 FALSE:-:5",
        ),
        ("10 0 2 6 1 3 6 8", "2:3:1 5:3:1 8:8:1 11:8:- 0:2:2"),
        (
            "#N/A e 3 3 10 h FALSE FALSE b 2 f #N/A 11",
            "3:10:3 7:10:- d:9:6 bb:9:6 TRUE:8:- FALSE:8:7",
        ),
        ("11 5 4 7 6 11 1", "2:-:6 5:2:2 8:5:1 11:6:1 0:-:7"),
        (
            "5 7 e b FALSE f d c 7 1 1 5 9 7",
            "3:-:9 7:9:- d:7:3 bb:-:3 TRUE:5:- FALSE:5:5",
        ),
        (
            "9 7 11 5 2 8 4 8 11 3 4 5 6 7 10 10 8 11",
            "2:-:5 5:4:4 8:6:1 11:9:- 0:-:18",
        ),
        (
            "FALSE e d g . 1 10 a 6 10",
            "3:6:- 7:9:- d:8:3 bb:8:4 TRUE:1:- FALSE:1:1",
        ),
        ("11 8 2 8", "2:-:3 5:-:2 8:2:2 11:4:1 0:-:4"),
        (
            "a 11 #N/A 2 h 5 4 2 #N/A g",
            "3:?:2 7:8:2 d:1:- bb:1:- TRUE:-:- FALSE:-:-",
        ),
        ("0 5 10 7", "2:1:- 5:2:- 8:2:- 11:4:- 0:1:1"),
        (
            "c TRUE TRUE 7 2 6",
            "3:-:4 7:4:4 d:1:- bb:-:1 TRUE:3:2 FALSE:-:3",
        ),
        (
            "7 9 10 9 5 5 0 3 11 8 8 4 2 9 3 10 8",
            "2:-:6 5:-:5 8:1:- 11:9:- 0:-:7",
        ),
        (
            "4 d 3 11 b . TRUE 5 #N/A TRUE",
            "3:3:3 7:8:- d:5:2 bb:5:2 TRUE:7:7 FALSE:-:10",
        ),
        ("3 1 1 11 8 4 1", "2:3:1 5:3:- 8:3:- 11:4:- 0:-:7"),
        (
            "7 e 5 0 10 . 7 1 7 2 d #N/A g #N/A 8",
            "3:?:3 7:?:1 d:11:11 bb:-:13 TRUE:-:- FALSE:-:-",
        ),
        ("7 9 7 2 1 4 8 5 8 9 11", "2:-:4 5:6:3 8:9:- 11:11:- 0:-:11"),
        (
            "FALSE TRUE 0 5 2 3 3 TRUE 2 FALSE",
            "3:9:- 7:9:- d:-:- bb:-:- TRUE:8:- FALSE:1:1",
        ),
        (
            "8 1 9 7 5 3 8 9 4 8 2 2 2 0 11 9 10 4 3 4",
            "2:2:1 5:5:1 8:10:1 11:15:- 0:-:14",
        ),
        (
            ". 11 b 2 2 TRUE 11 4 4 5",
            "3:5:2 7:10:2 d:3:- bb:3:- TRUE:6:6 FALSE:-:6",
        ),
        (
            "7 0 10 8 5 0 2 0 1 10 9 11 8 3 0 9 4 7 7 10",
            "2:2:1 5:5:1 8:9:- 11:20:- 0:2:2",
        ),
        (
            "9 #N/A f 1 10 h TRUE 0 10 8 5",
            "3:8:1 7:8:1 d:-:6 bb:-:6 TRUE:7:7 FALSE:-:7",
        ),
        (
            "0 10 9 3 1 3 2 5 3 0 0 8 10",
            "2:7:- 5:11:- 8:12:- 11:13:- 0:1:1",
        ),
        (
            "#N/A 10 10 a a",
            "3:-:3 7:-:3 d:5:- bb:5:- TRUE:-:- FALSE:-:-",
        ),
        ("5 5 11 6 1 1", "2:-:4 5:2:1 8:2:- 11:3:- 0:-:6"),
        (
            "9 2 b 3 3 h 1 h f",
            "3:5:1 7:7:1 d:3:- bb:3:- TRUE:-:- FALSE:-:-",
        ),
        ("1 1 7 2 4 1 6", "2:4:- 5:6:- 8:7:- 11:7:- 0:-:7"),
        (
            "c b TRUE 3 10 6 #N/A . #N/A 3 0 1 6 2 d 9 TRUE . 0",
            "3:10:4 7:14:- d:15:- bb:?:1 TRUE:17:3 FALSE:-:17",
        ),
        (
            "7 11 11 0 11 6 2 9 11 11 11 7 8 7",
            "2:7:3 5:7:3 8:7:- 11:11:- 0:-:4",
        ),
        (
            "7 5 7 . 8 10 2 9 TRUE #N/A FALSE 8 d 2",
            "3:7:6 7:7:1 d:13:13 bb:-:13 TRUE:9:9 FALSE:-:11",
        ),
        ("4 10 4 3 1 4 0 8 7 5", "2:5:4 5:7:- 8:8:- 11:10:- 0:-:7"),
        (
            "1 FALSE FALSE f 2 TRUE h 2 FALSE 11 . b 11 10 5 7 3 8 FALSE 10",
            "3:8:- 7:8:- d:12:7 bb:12:7 TRUE:19:- FALSE:19:2",
        ),
        (
            "0 9 4 8 5 0 11 3 6 9 7 7 6",
            "2:1:- 5:5:- 8:6:- 11:7:- 0:1:1",
        ),
        (
            "10 FALSE 11 3 FALSE 5 3 8 TRUE 11 0 #N/A a TRUE 7",
            "3:4:4 7:7:3 d:13:- bb:13:- TRUE:9:- FALSE:5:2",
        ),
    ];
    let mut workbook = Workbook::new();
    let mut expected = Vec::new();
    for (index, (list, lookups)) in lists.iter().enumerate() {
        let line = u32::try_from(index).unwrap() + 1;
        let values: Vec<CellValue> = list
            .split(' ')
            .map(|token| match token {
                "." => CellValue::Empty,
                "#N/A" => CellValue::Error(token.to_string()),
                letter if letter.len() == 1 && letter.as_bytes()[0].is_ascii_lowercase() => {
                    CellValue::String(token.to_string())
                }
                _ => cell_value(token),
            })
            .collect();
        let count = u32::try_from(values.len()).unwrap();
        let last = |col| coordinates_to_cell_name(col, line).unwrap();
        let range = format!("A{line}:{}", last(count));
        workbook.set_row_values(SHEET, line, 1, values).unwrap();
        for lookup in lookups.split(' ') {
            let [key, ascending, descending] =
                <[&str; 3]>::try_from(lookup.split(':').collect::<Vec<_>>()).unwrap();
            let key = if key.as_bytes()[0].is_ascii_lowercase() {
                format!("\"{key}\"")
            } else {
                key.to_string()
            };
            for (match_type, position) in [("1", ascending), ("-1", descending)] {
                if position != "?" {
                    expected.push((format!("MATCH({key},{range},{match_type})"), position));
                }
            }
        }
    }
    assert_eq!(expected.len(), 436);
    for (formula, position) in expected {
        let result = match workbook.evaluate_formula(SHEET, &formula).unwrap() {
            CellValue::Number(number) => number.to_string(),
            CellValue::Error(code) if code == "#N/A" => "-".to_string(),
            other => panic!("{formula} gives {other:?}"),
        };
        assert_eq!(result, position, "{formula}");
    }
}

#[test]
fn criteria_read_numbers_dates_and_logical_values_in_text() {
    // Cells as the other tables write them. No criterion matches 0 or a blank
    // cell by accident, since each cell has its own bit in the sums.
    let cells = [
        "1000",
        "'1,000",
        "5",
        "'5",
        "'(5)",
        "-5",
        "0.12",
        "'12%",
        "TRUE",
        "'TRUE",
        "1",
        "'1",
        "(blank)",
        "'",
        "' '",
        "45293",
        "'2024-01-02",
        "'2 Jan 2024",
        "0.5",
        "'12:00",
        "'x",
        "' 5 ",
        "'1e3",
        "'１",
        "'1 1/2",
        "1.5",
        "=1/0",
        "=\"5\"",
        "'0",
        "'+5",
    ];
    // The cells that a criterion matches, and those that `<>` leaves out.
    let cases: &[(&str, &[&str])] = &[
        ("\"1000\"", &["1000", "'1,000", "'1e3"]),
        ("\"=1000\"", &["1000", "'1,000", "'1e3"]),
        ("\"1,000\"", &["1000", "'1,000", "'1e3"]),
        ("\"=1,000\"", &["1000", "'1,000", "'1e3"]),
        ("1000", &["1000", "'1,000", "'1e3"]),
        ("\"<>1000\"", &["1000"]),
        ("\"<>1,000\"", &["1000"]),
        ("\"5\"", &["5", "'5", "' 5 ", "=\"5\"", "'+5"]),
        ("\"=5\"", &["5", "'5", "' 5 ", "=\"5\"", "'+5"]),
        ("5", &["5", "'5", "' 5 ", "=\"5\"", "'+5"]),
        ("\"<>5\"", &["5"]),
        ("\"(5)\"", &["'(5)", "-5"]),
        ("\"-5\"", &["'(5)", "-5"]),
        ("-5", &["'(5)", "-5"]),
        ("\" 5\"", &["5", "'5", "' 5 ", "=\"5\"", "'+5"]),
        ("\"5 \"", &["5", "'5", "' 5 ", "=\"5\"", "'+5"]),
        ("\"= 5\"", &["5", "'5", "' 5 ", "=\"5\"", "'+5"]),
        ("\"+5\"", &["5", "'5", "' 5 ", "=\"5\"", "'+5"]),
        ("\"5.0\"", &["5", "'5", "' 5 ", "=\"5\"", "'+5"]),
        ("\"<6\"", &["5", "-5", "0.12", "1", "0.5", "1.5"]),
        ("\"<5\"", &["-5", "0.12", "1", "0.5", "1.5"]),
        ("\">=5\"", &["1000", "5", "45293"]),
        ("\">5\"", &["1000", "45293"]),
        (
            "\"<=1,000\"",
            &["1000", "5", "-5", "0.12", "1", "0.5", "1.5"],
        ),
        ("\">=1,000\"", &["1000", "45293"]),
        ("\"12%\"", &["0.12", "'12%"]),
        ("\"=12%\"", &["0.12", "'12%"]),
        ("0.12", &["0.12", "'12%"]),
        ("\"<>12%\"", &["0.12"]),
        ("\"<1%\"", &["-5"]),
        ("\"TRUE\"", &["TRUE"]),
        ("\"=TRUE\"", &["TRUE"]),
        ("TRUE", &["TRUE"]),
        ("\"<>TRUE\"", &["TRUE"]),
        ("\"<>true\"", &["TRUE"]),
        ("\">FALSE\"", &["TRUE"]),
        ("\">=TRUE\"", &["TRUE"]),
        ("\"FALSE\"", &[]),
        ("\"1\"", &["1", "'1"]),
        ("1", &["1", "'1"]),
        ("\"=1\"", &["1", "'1"]),
        (
            "\"1*\"",
            &["'1,000", "'12%", "'1", "'12:00", "'1e3", "'１", "'1 1/2"],
        ),
        (
            "\"=1*\"",
            &["'1,000", "'12%", "'1", "'12:00", "'1e3", "'１", "'1 1/2"],
        ),
        (
            "\"<>1*\"",
            &["'1,000", "'12%", "'1", "'12:00", "'1e3", "'１", "'1 1/2"],
        ),
        (
            "\"*\"",
            &[
                "'1,000",
                "'5",
                "'(5)",
                "'12%",
                "'TRUE",
                "'1",
                "'",
                "' '",
                "'2024-01-02",
                "'2 Jan 2024",
                "'12:00",
                "'x",
                "' 5 ",
                "'1e3",
                "'１",
                "'1 1/2",
                "=\"5\"",
                "'0",
                "'+5",
            ],
        ),
        (
            "\"<>*\"",
            &[
                "'1,000",
                "'5",
                "'(5)",
                "'12%",
                "'TRUE",
                "'1",
                "'",
                "' '",
                "'2024-01-02",
                "'2 Jan 2024",
                "'12:00",
                "'x",
                "' 5 ",
                "'1e3",
                "'１",
                "'1 1/2",
                "=\"5\"",
                "'0",
                "'+5",
            ],
        ),
        ("\"?\"", &["'5", "'1", "'x", "'１", "=\"5\"", "'0"]),
        ("\"5*\"", &["'5", "=\"5\""]),
        ("\"\"", &["(blank)", "'"]),
        ("\"=\"", &["(blank)"]),
        ("\"<>\"", &["(blank)"]),
        ("Z1", &["'0"]),
        ("\"0\"", &["'0"]),
        ("\"=0\"", &["'0"]),
        ("\"<>0\"", &[]),
        ("0", &["'0"]),
        ("\"2024-01-02\"", &["45293", "'2024-01-02", "'2 Jan 2024"]),
        ("\"=2 Jan 2024\"", &["45293", "'2024-01-02", "'2 Jan 2024"]),
        ("\">2024-01-01\"", &["45293"]),
        ("\"<>2024-01-02\"", &["45293"]),
        ("\"12:00\"", &["0.5", "'12:00"]),
        ("0.5", &["0.5", "'12:00"]),
        ("\"0.5\"", &["0.5", "'12:00"]),
        ("\"<>12:00\"", &["0.5"]),
        ("\"1 1/2\"", &["'1 1/2", "1.5"]),
        ("\"１\"", &["'1", "'１"]),
        ("\"1e3\"", &["1000", "'1,000", "'1e3"]),
        ("\"TRU*\"", &["'TRUE"]),
        ("\"=x\"", &["'x"]),
        (
            "\"<x\"",
            &[
                "'1,000",
                "'5",
                "'(5)",
                "'12%",
                "'TRUE",
                "'1",
                "'",
                "' '",
                "'2024-01-02",
                "'2 Jan 2024",
                "'12:00",
                "' 5 ",
                "'1e3",
                "'１",
                "'1 1/2",
                "=\"5\"",
                "'0",
                "'+5",
            ],
        ),
        ("\">=\"", &[]),
        ("\"#DIV/0!\"", &["=1/0"]),
        ("\"<>#DIV/0!\"", &["=1/0"]),
    ];
    let mut workbook = Workbook::new();
    for (index, text) in cells.iter().enumerate() {
        let row = index + 1;
        if *text != "(blank)" {
            workbook
                .set_cell_value(SHEET, &format!("A{row}"), cell_value(text))
                .unwrap();
        }
        let bit = f64::from(1u32 << index);
        workbook
            .set_cell_value(SHEET, &format!("B{row}"), bit)
            .unwrap();
    }
    workbook.calculate_all().unwrap();
    let last = cells.len();
    let (range, bits) = (format!("A1:A{last}"), format!("B1:B{last}"));
    for (criterion, listed) in cases {
        let matched = |index: usize| listed.contains(&cells[index]) != criterion.contains("<>");
        let indices: Vec<usize> = (0..last).filter(|&index| matched(index)).collect();
        let sum: f64 = indices.iter().map(|&index| f64::from(1u32 << index)).sum();
        let count = indices.len() as f64;
        let average = if indices.is_empty() {
            CellValue::Error("#DIV/0!".to_string())
        } else {
            CellValue::Number(sum / count)
        };
        for (formula, expected) in [
            (
                format!("SUMIF({range},{criterion},{bits})"),
                CellValue::Number(sum),
            ),
            (
                format!("SUMIFS({bits},{range},{criterion})"),
                CellValue::Number(sum),
            ),
            (
                format!("COUNTIF({range},{criterion})"),
                CellValue::Number(count),
            ),
            (
                format!("COUNTIFS({range},{criterion})"),
                CellValue::Number(count),
            ),
            (
                format!("AVERAGEIF({range},{criterion},{bits})"),
                average.clone(),
            ),
            (format!("AVERAGEIFS({bits},{range},{criterion})"), average),
        ] {
            assert_eq!(
                workbook.evaluate_formula(SHEET, &formula).unwrap(),
                expected,
                "{formula}"
            );
        }
    }
}

#[test]
fn exact_lookups_compare_text_character_by_character() {
    // How the first text orders against the second, and whether an exact lookup
    // finds one with the other.
    let pairs = [
        ("ß", "ss", "=", false),
        ("ẞ", "ß", "=", true),
        ("ﬁ", "fi", "=", false),
        ("ﬀ", "ff", "=", false),
        ("ａ", "a", "=", true),
        ("Ａ", "a", "=", true),
        ("ア", "ｱ", "=", true),
        ("あ", "ア", "=", true),
        ("ｱ", "あ", "=", true),
        ("ガ", "ｶﾞ", "=", false),
        ("が", "ガ", "=", true),
        ("ゕ", "か", "=", true),
        ("é", "e", ">", false),
        ("É", "é", "=", true),
        ("Σ", "ς", "=", true),
        ("ſ", "s", "=", true),
        ("µ", "μ", "=", true),
        ("K", "k", "=", true),
        ("æ", "ae", ">", false),
        ("－", "-", "=", true),
        ("　", " ", "=", true),
        ("a-b", "ab", "<", false),
        ("é", "f", "<", false),
        ("ea", "éa", "<", false),
        ("ハ", "ﾊ", "=", true),
        ("ﾊﾟ", "パ", "=", false),
        ("１", "1", "=", true),
        ("ァ", "ア", "=", true),
        ("ッ", "ツ", "=", true),
        ("ャ", "ヤ", "=", true),
        ("ヶ", "ケ", "=", true),
        ("ヵ", "カ", "=", true),
        ("ゎ", "わ", "=", true),
        ("ぁ", "ア", "=", true),
        ("ｧ", "ｱ", "=", true),
        ("ｯ", "ツ", "=", true),
        ("ア", "ィ", "<", false),
        ("ッ", "チ", ">", false),
        ("キャ", "キヤ", "=", true),
        ("ァ", "イ", "<", false),
        ("ヽ", "ゝ", ">", false),
        ("ｰ", "ー", "=", true),
        ("・", "･", "=", true),
        ("ゞ", "ヾ", "<", false),
        ("カ", "ガ", "<", false),
        ("カイ", "ガア", ">", false),
        ("￥", "¥", "=", true),
        ("￦", "₩", "=", true),
        ("ａ１", "A1", "=", true),
        ("ﾜ", "ヮ", "=", true),
        ("ㇰ", "ク", "=", true),
    ];
    let mut workbook = Workbook::new();
    let position = |found: bool| {
        if found {
            CellValue::Number(1.0)
        } else {
            CellValue::Error("#N/A".to_string())
        }
    };
    for (a, b, order, is_same) in pairs {
        workbook.set_cell_value(SHEET, "A1", a).unwrap();
        workbook.set_cell_value(SHEET, "B1", b).unwrap();
        for (formula, expected) in [
            ("MATCH(B1,A1:A1,0)", position(is_same)),
            ("MATCH(A1,B1:B1,0)", position(is_same)),
            ("MATCH(B1&\"*\",A1:A1,0)", position(is_same)),
            ("IFNA(HLOOKUP(B1,A1:A1,1,FALSE)=A1,FALSE)", is_same.into()),
            ("MATCH(B1,A1:A1,1)", position(order != ">")),
            ("MATCH(B1,A1:A1,-1)", position(order != "<")),
            ("MATCH(A1,B1:B1,1)", position(order != "<")),
            ("MATCH(A1,B1:B1,-1)", position(order != ">")),
            ("A1=B1", (order == "=").into()),
            ("A1<B1", (order == "<").into()),
        ] {
            assert_eq!(
                workbook.evaluate_formula(SHEET, formula).unwrap(),
                expected,
                "{formula} for {a:?} and {b:?}"
            );
        }
    }
}
