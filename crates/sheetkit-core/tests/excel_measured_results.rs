//! Formula results and number formats measured in Excel 16.118 for Mac.
//!
//! Every expected value is what Excel calculated or showed for the same
//! formula, cell, and format code. The results of the 1904 date system are in
//! `date_1904_semantics.rs`.

use sheetkit_core::cell::CellValue;
use sheetkit_core::numfmt::format_number;
use sheetkit_core::style::{NumFmtStyle, Style};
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
