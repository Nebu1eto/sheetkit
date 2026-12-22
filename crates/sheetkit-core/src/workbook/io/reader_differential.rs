//! Pins, boundary tests and differential tests for the worksheet and
//! shared-string readers.
//!
//! Pins record the outcome of the readers shipped before the direct readers
//! (the legacy oracle) and require every reader to keep it.

use super::*;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const XSI: &str = "http://www.w3.org/2001/XMLSchema-instance";

/// Restores the forced reader when dropped.
struct ForceGuard(ForcedReader);

impl Drop for ForceGuard {
    fn drop(&mut self) {
        FORCE_READER.with(|cell| cell.set(self.0));
    }
}

fn force(reader: ForcedReader) -> ForceGuard {
    ForceGuard(FORCE_READER.with(|cell| cell.replace(reader)))
}

/// Restores the test event-buffer limit when dropped.
struct LimitGuard(Option<std::num::NonZeroUsize>);

impl Drop for LimitGuard {
    fn drop(&mut self) {
        TEST_EVENT_BUFFER_LIMIT.with(|cell| cell.set(self.0));
    }
}

fn limit(events: usize) -> LimitGuard {
    let value = std::num::NonZeroUsize::new(events);
    LimitGuard(TEST_EVENT_BUFFER_LIMIT.with(|cell| cell.replace(value)))
}

const READERS: [ForcedReader; 3] = [
    ForcedReader::Legacy,
    ForcedReader::Auto,
    ForcedReader::Serde,
];

fn wrap(sheet_data: &str) -> String {
    format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{sheet_data}</sheetData></worksheet>"#)
}

fn open_sheet_data(content: &str) -> String {
    format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{content}"#)
}

fn read_sheet(xml: &str, row_limit: Option<u32>, reader: ForcedReader) -> Result<WorksheetXml> {
    let _force = force(reader);
    deserialize_worksheet_xml_with_row_limit(
        xml.as_bytes(),
        row_limit,
        &OpenLimits::default(),
        Some(XML_EVENT_BUFFER_LIMIT),
    )
}

fn error_text(error: &Error) -> String {
    format!("Err {error:?}")
}

/// Rows only; used by pins whose input has nothing outside sheetData.
fn rows_outcome(result: &Result<WorksheetXml>) -> String {
    match result {
        Ok(ws) => format!("Ok {:?}", ws.sheet_data.rows),
        Err(error) => error_text(error),
    }
}

/// Rows plus the worksheet elements the head and tail pins use.
fn sheet_outcome(result: &Result<WorksheetXml>) -> String {
    match result {
        Ok(ws) => format!(
            "Ok rows={:?} views={:?} margins={:?} cf={:?}",
            ws.sheet_data.rows, ws.sheet_views, ws.page_margins, ws.conditional_formatting
        ),
        Err(error) => error_text(error),
    }
}

/// One pinned input and its recorded outcome.
struct Pin {
    xml: String,
    row_limit: Option<u32>,
    expected: &'static str,
}

fn pin(xml: impl Into<String>, row_limit: Option<u32>, expected: &'static str) -> Pin {
    Pin {
        xml: xml.into(),
        row_limit,
        expected,
    }
}

/// Check every pin against every reader with the given outcome summary.
fn check_pins(pins: &[Pin], summary: fn(&Result<WorksheetXml>) -> String) {
    let mut failures = Vec::new();
    for (index, pin) in pins.iter().enumerate() {
        for reader in READERS {
            let actual = summary(&read_sheet(&pin.xml, pin.row_limit, reader));
            if actual != pin.expected {
                failures.push(format!(
                    "case {index} {reader:?} row_limit={:?}\n  xml: {:?}\n  actual: {actual:?}\n  expected: {:?}",
                    pin.row_limit, pin.xml, pin.expected
                ));
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

fn cell(attributes: &str, children: &str) -> String {
    wrap(&format!(
        r#"<row r="1"><c {attributes}>{children}</c></row>"#
    ))
}

fn value_cell(children: &str) -> String {
    cell(r#"r="A1""#, children)
}

fn string_cell(children: &str) -> String {
    cell(r#"r="A1" t="str""#, children)
}

fn inline_cell(children: &str) -> String {
    cell(r#"r="A1" t="inlineStr""#, children)
}

fn bindings(prefix: &str, count: usize) -> String {
    (0..count)
        .map(|index| format!(r#" xmlns:{prefix}{index}="urn:{prefix}{index}""#))
        .collect()
}

#[test]
fn pin_p1_padded_value_is_trimmed() {
    check_pins(&[pin(value_cell("<v> 1 </v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]")], rows_outcome);
}

#[test]
fn pin_p2_empty_values() {
    check_pins(
        &[
            pin(value_cell("<v></v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"\"), is: None }], ext_lst: None }]"),
            pin(value_cell("<v/>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"\"), is: None }], ext_lst: None }]"),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p3_comment_inside_value() {
    check_pins(&[pin(string_cell("<v>a<!--x-->b</v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: FormulaString, rare: None, f: None, v: Some(\"ab\"), is: None }], ext_lst: None }]")], rows_outcome);
}

#[test]
fn pin_p4_processing_instruction_inside_value() {
    check_pins(&[pin(string_cell("<v>a<?pi?>b</v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: FormulaString, rare: None, f: None, v: Some(\"ab\"), is: None }], ext_lst: None }]")], rows_outcome);
}

#[test]
fn pin_p5_references_inside_value() {
    check_pins(
        &[pin(string_cell("<v>&amp;&#65;&#x42;_x0041_</v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: FormulaString, rare: None, f: None, v: Some(\"&AB_x0041_\"), is: None }], ext_lst: None }]")],
        rows_outcome,
    );
}

#[test]
fn pin_p6_unknown_entity_inside_value() {
    check_pins(
        &[pin(
            string_cell("<v>&bogus;</v>"),
            None,
            "Err XmlDeserialize(\"at 0..5: unrecognized entity `bogus`\")",
        )],
        rows_outcome,
    );
}

#[test]
fn pin_p7_cdata_inside_value() {
    check_pins(&[pin(value_cell("<v><![CDATA[ 1 ]]></v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]")], rows_outcome);
}

#[test]
fn pin_p8_markup_inside_value() {
    check_pins(
        &[
            pin(value_cell("<v>1<x/>2</v>"), None, "Err XmlDeserialize(\"cannot deserialize primitive type from mixed content, found unexpected tag <x>\")"),
            pin(value_cell("<v><x/></v>"), None, "Err XmlDeserialize(\"cannot deserialize primitive type from mixed content, found unexpected tag <x>\")"),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p9_formulas() {
    check_pins(
        &[
            pin(value_cell("<f>SUM(A1)</f>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: Some(CellFormula { t: None, reference: None, si: None, aca: None, dt2d: None, dtr: None, del1: None, del2: None, r1: None, r2: None, ca: None, bx: None, value: Some(\"SUM(A1)\") }), v: None, is: None }], ext_lst: None }]"),
            pin(value_cell("<f> A1 </f>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: Some(CellFormula { t: None, reference: None, si: None, aca: None, dt2d: None, dtr: None, del1: None, del2: None, r1: None, r2: None, ca: None, bx: None, value: Some(\" A1 \") }), v: None, is: None }], ext_lst: None }]"),
            pin(value_cell("<f> </f>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: Some(CellFormula { t: None, reference: None, si: None, aca: None, dt2d: None, dtr: None, del1: None, del2: None, r1: None, r2: None, ca: None, bx: None, value: None }), v: None, is: None }], ext_lst: None }]"),
            pin(value_cell("<f/>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: Some(CellFormula { t: None, reference: None, si: None, aca: None, dt2d: None, dtr: None, del1: None, del2: None, r1: None, r2: None, ca: None, bx: None, value: None }), v: None, is: None }], ext_lst: None }]"),
            pin(value_cell(r#"<f t="shared" si="0"/>"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: Some(CellFormula { t: Some(\"shared\"), reference: None, si: Some(0), aca: None, dt2d: None, dtr: None, del1: None, del2: None, r1: None, r2: None, ca: None, bx: None, value: None }), v: None, is: None }], ext_lst: None }]"),
            pin(value_cell(r#"<f t="shared" ref="A1:A2" si="0">A1</f>"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: Some(CellFormula { t: Some(\"shared\"), reference: Some(\"A1:A2\"), si: Some(0), aca: None, dt2d: None, dtr: None, del1: None, del2: None, r1: None, r2: None, ca: None, bx: None, value: Some(\"A1\") }), v: None, is: None }], ext_lst: None }]"),
            pin(value_cell(r#"<f si="x">A1</f>"#), None, "Err XmlDeserialize(\"invalid type: string \\\"x\\\", expected u32\")"),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p10_inline_strings() {
    check_pins(
        &[
            pin(inline_cell("<is><t> a </t></is>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: InlineString, rare: None, f: None, v: None, is: Some(InlineString { t: Some(\" a \"), r: [], r_ph: [], phonetic_pr: None }) }], ext_lst: None }]"),
            pin(inline_cell("<is><t> </t></is>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: InlineString, rare: None, f: None, v: None, is: Some(InlineString { t: Some(\" \"), r: [], r_ph: [], phonetic_pr: None }) }], ext_lst: None }]"),
            pin(inline_cell("<is/>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: InlineString, rare: None, f: None, v: None, is: Some(InlineString { t: None, r: [], r_ph: [], phonetic_pr: None }) }], ext_lst: None }]"),
            pin(inline_cell("<is><t/></is>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: InlineString, rare: None, f: None, v: None, is: Some(InlineString { t: Some(\"\"), r: [], r_ph: [], phonetic_pr: None }) }], ext_lst: None }]"),
            pin(inline_cell("<is><t>_x0041_</t></is>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: InlineString, rare: None, f: None, v: None, is: Some(InlineString { t: Some(\"A\"), r: [], r_ph: [], phonetic_pr: None }) }], ext_lst: None }]"),
            pin(inline_cell("<is><r><t>a</t></r></is>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: InlineString, rare: None, f: None, v: None, is: Some(InlineString { t: None, r: [R { r_pr: None, t: T { xml_space: None, value: \"a\" } }], r_ph: [], phonetic_pr: None }) }], ext_lst: None }]"),
            pin(
                inline_cell(r#"<is><t>a</t><rPh sb="0" eb="1"><t>b</t></rPh></is>"#),
                None,
                "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: InlineString, rare: None, f: None, v: None, is: Some(InlineString { t: Some(\"a\"), r: [], r_ph: [PhoneticRun { sb: Some(0), eb: Some(1), value: \"b\" }], phonetic_pr: None }) }], ext_lst: None }]",
            ),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p11_cell_attributes() {
    check_pins(
        &[
            pin(cell(r#"r=" A1""#, "<v>1</v>"), None, "Err XmlDeserialize(\"cell reference has invalid A1 syntax\")"),
            pin(cell(r#"r="A1" s=" 1""#, "<v>1</v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: Some(1), t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
            pin(
                cell(r#"r="A1" s="1" xmlns:x="urn:x" x:s="2""#, "<v>1</v>"),
                None,
                "Err XmlDeserialize(\"duplicate field `@s`\")",
            ),
            pin(cell(r#"r="A1" t="bogus""#, "<v>1</v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
            pin(cell(r#"r="A1" t="s ""#, "<v>0</v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"0\"), is: None }], ext_lst: None }]"),
            pin(cell(r#"r="A&#49;""#, "<v>1</v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
            pin(cell(r#"r="A1&#10;""#, "<v>1</v>"), None, "Err XmlDeserialize(\"cell reference has invalid A1 syntax\")"),
            pin(cell(r#"r="A1" s="&#x31;""#, "<v>1</v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: Some(1), t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
            pin(cell(r#"s="1""#, "<v>1</v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: Some(1), t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
            pin(cell(r#"r="a1""#, "<v>1</v>"), None, "Err XmlDeserialize(\"worksheet cell reference is not canonical\")"),
            pin(cell(r#"r="A1" t="s" t="n""#, "<v>1</v>"), None, "Err XmlDeserialize(\"error while parsing attribute: position 15: duplicated attribute, previous declaration at position 9\")"),
            pin(cell(r#"r="A1" r="B1""#, "<v>1</v>"), None, "Err XmlDeserialize(\"error while parsing attribute: position 9: duplicated attribute, previous declaration at position 2\")"),
            pin(cell(r#"r="A1" s"#, "<v>1</v>"), None, "Err XmlDeserialize(\"error while parsing attribute: position 10: attribute key must be directly followed by `=` or space\")"),
            pin(cell(r#"r="A1" s=1"#, "<v>1</v>"), None, "Err XmlDeserialize(\"error while parsing attribute: position 11: attribute value must be enclosed in `\\\"` or `'`\")"),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p12_row_attributes() {
    check_pins(
        &[
            pin(
                wrap(r#"<row r="1" spans="1:2" xmlns:x14ac="urn:x14ac" x14ac:dyDescent="0.25"><c r="A1"><v>1</v></c></row>"#),
                None,
                "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]",
            ),
            pin(wrap(r#"<row><c r="A1"><v>1</v></c></row>"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
            pin(wrap(r#"<row r="0"/>"#), None, "Err InvalidRowNumber(0)"),
            pin(wrap(r#"<row r="1" hidden="TRUE"/>"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: Some(true), custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [], ext_lst: None }]"),
            pin(wrap(r#"<row r="1" ht="NaN"/>"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: Some(NaN), hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [], ext_lst: None }]"),
            pin(wrap(r#"<row r="1" outlineLevel="300"/>"#), None, "Err XmlDeserialize(\"invalid type: string \\\"300\\\", expected u8\")"),
            pin(wrap(r#"<row r="1" customHeight="2"/>"#), None, "Err XmlDeserialize(\"invalid boolean: \\\"2\\\"\")"),
            pin(wrap(r#"<row r="1" r="2"/>"#), None, "Err XmlDeserialize(\"error while parsing attribute: position 10: duplicated attribute, previous declaration at position 4\")"),
            pin(wrap(r#"<row r="1" xmlns:x="urn:x" x:r="2"/>"#), None, "Err XmlDeserialize(\"duplicate field `@r`\")"),
        ],
        rows_outcome,
    );
}

/// The position, type and value of every cell, read by every reader.
fn cells_of(xml: &str) -> Vec<(u32, String, u32, Option<String>)> {
    let read = |reader| -> Vec<(u32, String, u32, Option<String>)> {
        read_sheet(xml, None, reader)
            .unwrap()
            .sheet_data
            .rows
            .iter()
            .flat_map(|row| {
                row.cells
                    .iter()
                    .map(|cell| (row.r, cell.r.to_string(), cell.col, cell.v.clone()))
            })
            .collect()
    };
    let cells = read(ForcedReader::Auto);
    for reader in READERS {
        assert_eq!(read(reader), cells, "{reader:?}");
    }
    cells
}

#[test]
fn rows_and_cells_without_a_reference_take_the_next_position() {
    let at = |row: u32, reference: &str, col: u32, value: &str| {
        (row, reference.to_string(), col, Some(value.to_string()))
    };
    assert_eq!(
        cells_of(&wrap("<row><c><v>1</v></c><c><v>2</v></c></row>")),
        [at(1, "A1", 1, "1"), at(1, "B1", 2, "2")]
    );
    assert_eq!(
        cells_of(&wrap(
            r#"<row r="5"><c r="C5"><v>1</v></c><c><v>2</v></c></row><row><c><v>3</v></c><c r="F6"><v>4</v></c></row><row r="2"/><row><c><v>5</v></c></row>"#
        )),
        [
            at(3, "A3", 1, "5"),
            at(5, "C5", 3, "1"),
            at(5, "D5", 4, "2"),
            at(6, "A6", 1, "3"),
            at(6, "F6", 6, "4"),
        ]
    );
    for (xml, expected) in [
        (
            wrap(r#"<row r="1048576"/><row/>"#),
            "Err InvalidRowNumber(1048577)",
        ),
        (
            wrap(r#"<row r="1"><c r="XFD1"/><c/></row>"#),
            "Err InvalidColumnNumber(16385)",
        ),
        (
            wrap(r#"<row r="4294967295"/>"#),
            "Err InvalidRowNumber(4294967294)",
        ),
    ] {
        for reader in READERS {
            assert_eq!(rows_outcome(&read_sheet(&xml, None, reader)), expected);
        }
    }
}

#[test]
fn padded_formula_text_is_kept() {
    let value = |xml: &str| cells_of(xml)[0].3.clone().unwrap();
    assert_eq!(value(&string_cell("<v>  b </v>")), "  b ");
    assert_eq!(value(&string_cell("<v> </v>")), " ");
    // The value may come before the reader leaves the fast path.
    assert_eq!(
        value(&string_cell("<v> b</v><is><r><t>x</t></r></is>")),
        " b"
    );
    assert_eq!(value(&value_cell("<v> 1 </v>")), "1");
    assert_eq!(value(&cell(r#"r="A1" t="e""#, "<v> #N/A </v>")), "#N/A");
}

#[test]
fn pin_p13_nil() {
    let root = format!(r#"<worksheet xmlns="{MAIN}" xmlns:xsi="{XSI}"><sheetData>"#);
    let doc = |row: &str| format!("{root}{row}</sheetData></worksheet>");
    check_pins(
        &[
            pin(
                doc(r#"<row r="1"><c r="A1" xsi:nil="true"><v>1</v></c></row>"#),
                None,
                "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: None, is: None }], ext_lst: None }]",
            ),
            pin(
                wrap(&format!(
                    r#"<row r="1"><c r="A1" xmlns:xsi="{XSI}" xsi:nil="true"><v>1</v></c></row>"#
                )),
                None,
                "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: None, is: None }], ext_lst: None }]",
            ),
            pin(
                doc(r#"<row r="1"><c r="A1"><v xsi:nil="true">1</v></c></row>"#),
                None,
                "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: None, is: None }], ext_lst: None }]",
            ),
            pin(
                doc(r#"<row r="1"><c r="A1" t="inlineStr"><is xsi:nil="true"><t>a</t></is></c></row>"#),
                None,
                "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: InlineString, rare: None, f: None, v: None, is: None }], ext_lst: None }]",
            ),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p14_truncation() {
    let prefixes = [
        r#"<row r="1"/>"#,
        r#"<row r="1"><c r="A1"><v>1</v></c>"#,
        r#"<row r="1"><c r="A1">"#,
        r#"<row r="1"><c r="A1"><v>1"#,
        r#"<row r="1"><c r="A1"><f>SUM("#,
        r#"<row r="1"><c r="A1" t="inlineStr"><is>"#,
        r#"<row r="1"><c r="A1" t="inlineStr"><is><t>ab"#,
    ];
    let expected: [[&'static str; 2]; 7] = [
        ["Err XmlDeserialize(\"ill-formed document: start tag not closed: `</sheetData>` not found before end of input\")", "Err XmlDeserialize(\"ill-formed document: start tag not closed: `</sheetData>` not found before end of input\")"],
        ["Err XmlDeserialize(\"ill-formed document: start tag not closed: `</row>` not found before end of input\")", "Err XmlDeserialize(\"ill-formed document: start tag not closed: `</row>` not found before end of input\")"],
        ["Err XmlDeserialize(\"ill-formed document: start tag not closed: `</c>` not found before end of input\")", "Err XmlDeserialize(\"ill-formed document: start tag not closed: `</c>` not found before end of input\")"],
        ["Err XmlDeserialize(\"ill-formed document: start tag not closed: `</v>` not found before end of input\")", "Err XmlDeserialize(\"ill-formed document: start tag not closed: `</v>` not found before end of input\")"],
        ["Err XmlDeserialize(\"ill-formed document: start tag not closed: `</f>` not found before end of input\")", "Err XmlDeserialize(\"ill-formed document: start tag not closed: `</f>` not found before end of input\")"],
        ["Err XmlDeserialize(\"ill-formed document: start tag not closed: `</is>` not found before end of input\")", "Err XmlDeserialize(\"ill-formed document: start tag not closed: `</is>` not found before end of input\")"],
        ["Err XmlDeserialize(\"ill-formed document: start tag not closed: `</t>` not found before end of input\")", "Err XmlDeserialize(\"ill-formed document: start tag not closed: `</t>` not found before end of input\")"],
    ];
    let mut pins = Vec::new();
    for (prefix, expected) in prefixes.iter().zip(expected) {
        pins.push(pin(open_sheet_data(prefix), None, expected[0]));
        pins.push(pin(open_sheet_data(prefix), Some(5), expected[1]));
    }
    check_pins(&pins, rows_outcome);
}

#[test]
fn pin_p15_text_beside_children() {
    check_pins(
        &[
            pin(wrap(r#"x<row r="1"/>"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [], ext_lst: None }]"),
            pin(wrap(r#"<row r="1"/>x"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [], ext_lst: None }]"),
            pin(wrap(r#"<row r="1">x<c r="A1"/></row>"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: None, is: None }], ext_lst: None }]"),
            pin(wrap(r#"<row r="1"><c r="A1"/>x</row>"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: None, is: None }], ext_lst: None }]"),
            pin(value_cell("x<v>1</v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
            pin(value_cell("<v>1</v>x"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p16_unknown_elements_with_unknown_entities() {
    check_pins(
        &[
            pin(wrap(r#"<u>&bogus;</u><row r="1"/>"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [], ext_lst: None }]"),
            pin(wrap(r#"<row r="1"/><u>&bogus;</u>"#), None, "Err XmlDeserialize(\"at 0..5: unrecognized entity `bogus`\")"),
            pin(wrap(r#"<row r="1"><u>&bogus;</u><c r="A1"/></row>"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: None, is: None }], ext_lst: None }]"),
            pin(wrap(r#"<row r="1"><c r="A1"/><u>&bogus;</u></row>"#), None, "Err XmlDeserialize(\"at 0..5: unrecognized entity `bogus`\")"),
            pin(value_cell("<u>&bogus;</u><v>1</v>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p18_namespace_bindings() {
    let root_127 = format!(
        r#"<worksheet xmlns="{MAIN}"{}><sheetData>"#,
        bindings("n", 127)
    );
    let doc = |content: &str| format!("{root_127}{content}</sheetData></worksheet>");
    check_pins(
        &[
            pin(
                wrap(&format!(r#"<row r="1"{}/>"#, bindings("n", 129))),
                None,
                "Err XmlDeserialize(\"more than 128 namespace bindings in scope; raise the limit with NamespaceResolver::set_max_namespace_bindings\")",
            ),
            pin(
                doc(r#"<row r="1"/><u xmlns:z="urn:z"/>"#),
                None,
                "Err XmlDeserialize(\"more than 128 namespace bindings in scope; raise the limit with NamespaceResolver::set_max_namespace_bindings\")",
            ),
            pin(
                doc(r#"<u xmlns:z="urn:z"/><row r="1"/>"#),
                None,
                "Err XmlDeserialize(\"more than 128 namespace bindings in scope; raise the limit with NamespaceResolver::set_max_namespace_bindings\")",
            ),
            pin(
                doc(r#"<u><w xmlns:z="urn:z"/></u><row r="1"/>"#),
                None,
                "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [], ext_lst: None }]",
            ),
            pin(
                wrap(&format!(r#"<u{}/><row r="1"/>"#, bindings("n", 129))),
                None,
                "Err XmlDeserialize(\"more than 128 namespace bindings in scope; raise the limit with NamespaceResolver::set_max_namespace_bindings\")",
            ),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p19_duplicate_cell_children() {
    check_pins(
        &[
            pin(
                value_cell("<v>1</v><v>2</v>"),
                None,
                "Err XmlDeserialize(\"duplicate field `v`\")",
            ),
            pin(
                value_cell("<f>A1</f><f>A2</f>"),
                None,
                "Err XmlDeserialize(\"duplicate field `f`\")",
            ),
            pin(
                inline_cell("<is><t>a</t></is><is><t>b</t></is>"),
                None,
                "Err XmlDeserialize(\"duplicate field `is`\")",
            ),
            pin(
                cell(
                    &format!(r#"r="A1" xmlns:x="{MAIN}""#),
                    "<v>1</v><x:v>2</x:v>",
                ),
                None,
                "Err XmlDeserialize(\"duplicate field `v`\")",
            ),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p20_prefixed_elements() {
    check_pins(
        &[
            pin(
                format!(
                    r#"<x:worksheet xmlns:x="{MAIN}"><x:sheetData><x:row r="1"><x:c r="A1" t="str"><x:v>a</x:v></x:c></x:row></x:sheetData></x:worksheet>"#
                ),
                None,
                "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: FormulaString, rare: None, f: None, v: Some(\"a\"), is: None }], ext_lst: None }]",
            ),
            pin(
                format!(
                    r#"<worksheet xmlns="{MAIN}" xmlns:x="{MAIN}"><sheetData><row r="1"/><x:row r="2"/></sheetData></worksheet>"#
                ),
                None,
                "Err XmlDeserialize(\"duplicate field `row`\")",
            ),
            pin(
                format!(
                    r#"<worksheet xmlns="{MAIN}" xmlns:x="{MAIN}"><sheetData><row r="1"><c r="A1"/><x:c r="B1"/></row></sheetData></worksheet>"#
                ),
                None,
                "Err XmlDeserialize(\"duplicate field `c`\")",
            ),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p21_xml_1_1_document() {
    check_pins(
        &[pin(
            format!(
                "<?xml version=\"1.1\"?><worksheet xmlns=\"{MAIN}\"><sheetData><row r=\"1\"><c r=\"A1\" t=\"str\"><v>a\u{85}b\r\u{85}c\u{2028}d</v></c></row></sheetData></worksheet>"
            ),
            None,
            "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: FormulaString, rare: None, f: None, v: Some(\"a\\nb\\nc\\nd\"), is: None }], ext_lst: None }]",
        )],
        rows_outcome,
    );
}

const CF: &str = r#"<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>1</formula></cfRule></conditionalFormatting>"#;

#[test]
fn pin_p22_conditional_formatting_before_sheet_data() {
    let data = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#;
    check_pins(
        &[
            pin(
                format!(r#"<worksheet xmlns="{MAIN}">{CF}{data}</worksheet>"#),
                None,
                "Ok rows=[Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }] views=None margins=None cf=[ConditionalFormatting { sqref: \"A1\", pivot: None, cf_rules: [CfRule { rule_type: \"expression\", dxf_id: None, priority: 1, operator: None, text: None, stop_if_true: None, above_average: None, equal_average: None, percent: None, rank: None, bottom: None, time_period: None, std_dev: None, formulas: [\"1\"], color_scale: None, data_bar: None, icon_set: None, ext_lst: None, negative_priority: None, extra: [] }], extra: [] }]",
            ),
            pin(
                format!(r#"<worksheet xmlns="{MAIN}">{CF}{data}{CF}</worksheet>"#),
                None,
                "Ok rows=[Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }] views=None margins=None cf=[ConditionalFormatting { sqref: \"A1\", pivot: None, cf_rules: [CfRule { rule_type: \"expression\", dxf_id: None, priority: 1, operator: None, text: None, stop_if_true: None, above_average: None, equal_average: None, percent: None, rank: None, bottom: None, time_period: None, std_dev: None, formulas: [\"1\"], color_scale: None, data_bar: None, icon_set: None, ext_lst: None, negative_priority: None, extra: [] }], extra: [] }, ConditionalFormatting { sqref: \"A1\", pivot: None, cf_rules: [CfRule { rule_type: \"expression\", dxf_id: None, priority: 1, operator: None, text: None, stop_if_true: None, above_average: None, equal_average: None, percent: None, rank: None, bottom: None, time_period: None, std_dev: None, formulas: [\"1\"], color_scale: None, data_bar: None, icon_set: None, ext_lst: None, negative_priority: None, extra: [] }], extra: [] }]",
            ),
        ],
        sheet_outcome,
    );
}

#[test]
fn pin_p23_row_limit_counts_nested_rows() {
    check_pins(
        &[
            pin(wrap(r#"<u><row r="1"/></u><row r="2"/>"#), Some(1), "Ok []"),
            pin(open_sheet_data(r#"<row r="1"/><row r="2"><c r="A1">"#), Some(1), "Err XmlParse(\"unexpected EOF while skipping worksheet row\")"),
            pin(wrap(r#"<row r="1"/><row r="2"/><row r="3"/>"#), Some(2), "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [], ext_lst: None }, Row { r: 2, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [], ext_lst: None }]"),
            pin(wrap(r#"<row r="1"/><row r="2"/>"#), Some(0), "Ok []"),
        ],
        rows_outcome,
    );
}

const VIEWS: &str = r#"<sheetViews><sheetView workbookViewId="0"/></sheetViews>"#;
const BAD_VIEWS: &str = r#"<sheetViews><sheetView workbookViewId="x"/></sheetViews>"#;
const MARGINS: &str =
    r#"<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>"#;
const BAD_MARGINS: &str =
    r#"<pageMargins left="x" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>"#;
const ROW: &str = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#;
const BAD_ROW: &str = r#"<sheetData><row r="1"><c r="A1" s="x"><v>1</v></c></row></sheetData>"#;

fn sheet(content: &str) -> String {
    format!(r#"<worksheet xmlns="{MAIN}">{content}</worksheet>"#)
}

#[test]
fn pin_p24_single_faults_on_each_side() {
    check_pins(
        &[
            pin(sheet(&format!("{BAD_VIEWS}{ROW}{MARGINS}")), None, "Err XmlDeserialize(\"invalid type: string \\\"x\\\", expected u32\")"),
            pin(sheet(&format!("{VIEWS}{BAD_ROW}{MARGINS}")), None, "Err XmlDeserialize(\"invalid type: string \\\"x\\\", expected u32\")"),
            pin(sheet(&format!("{VIEWS}{ROW}{BAD_MARGINS}")), None, "Err XmlDeserialize(\"invalid type: string \\\"x\\\", expected f64\")"),
            pin(sheet(&format!("{VIEWS}{ROW}{MARGINS}")), None, "Ok rows=[Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }] views=Some(SheetViews { sheet_views: [SheetView { tab_selected: None, show_grid_lines: None, show_formulas: None, show_row_col_headers: None, zoom_scale: None, view: None, top_left_cell: None, workbook_view_id: 0, window_protection: None, show_zeros: None, right_to_left: None, show_ruler: None, show_outline_symbols: None, default_grid_color: None, show_white_space: None, color_id: None, zoom_scale_normal: None, zoom_scale_sheet_layout_view: None, zoom_scale_page_layout_view: None, pane: None, selection: [], extra: [] }] }) margins=Some(PageMargins { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }) cf=[]"),
        ],
        sheet_outcome,
    );
}

#[test]
fn pin_p25_duplicates_across_sheet_data() {
    check_pins(
        &[
            pin(
                sheet(&format!("{VIEWS}{ROW}{VIEWS}")),
                None,
                "Err XmlDeserialize(\"duplicate field `sheetViews`\")",
            ),
            pin(
                sheet(&format!("{ROW}{ROW}")),
                None,
                "Err XmlDeserialize(\"duplicate field `sheetData`\")",
            ),
            pin(
                sheet(&format!("{ROW}{VIEWS}{BAD_MARGINS}")),
                None,
                "Err XmlDeserialize(\"invalid type: string \\\"x\\\", expected f64\")",
            ),
            pin(
                sheet(&format!("{VIEWS}{ROW}{VIEWS}{BAD_MARGINS}")),
                None,
                "Err XmlDeserialize(\"duplicate field `sheetViews`\")",
            ),
            pin(
                sheet(&format!("{VIEWS}{ROW}{BAD_MARGINS}{VIEWS}")),
                None,
                "Err XmlDeserialize(\"invalid type: string \\\"x\\\", expected f64\")",
            ),
            pin(
                sheet(&format!("{VIEWS}{ROW}{CF}{VIEWS}")),
                None,
                "Err XmlDeserialize(\"duplicate field `sheetViews`\")",
            ),
        ],
        sheet_outcome,
    );
}

#[test]
fn pin_p26_conditional_formatting_first_with_row_limit() {
    let data = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData>"#;
    check_pins(
        &[pin(sheet(&format!("{CF}{data}{CF}")), Some(1), "Ok rows=[Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }] views=None margins=None cf=[ConditionalFormatting { sqref: \"A1\", pivot: None, cf_rules: [CfRule { rule_type: \"expression\", dxf_id: None, priority: 1, operator: None, text: None, stop_if_true: None, above_average: None, equal_average: None, percent: None, rank: None, bottom: None, time_period: None, std_dev: None, formulas: [\"1\"], color_scale: None, data_bar: None, icon_set: None, ext_lst: None, negative_priority: None, extra: [] }], extra: [] }, ConditionalFormatting { sqref: \"A1\", pivot: None, cf_rules: [CfRule { rule_type: \"expression\", dxf_id: None, priority: 1, operator: None, text: None, stop_if_true: None, above_average: None, equal_average: None, percent: None, rank: None, bottom: None, time_period: None, std_dev: None, formulas: [\"1\"], color_scale: None, data_bar: None, icon_set: None, ext_lst: None, negative_priority: None, extra: [] }], extra: [] }]")],
        sheet_outcome,
    );
}

#[test]
fn pin_p27_content_after_the_root_element() {
    let base = wrap(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#);
    check_pins(
        &[
            pin(format!("{base}<x"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
            pin(format!("{base}<x"), Some(5), "Err XmlParse(\"syntax error: tag not closed: `>` not found before end of input\")"),
            pin(format!("{base}</y>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
            pin(format!("{base}</y>"), Some(5), "Err XmlParse(\"ill-formed document: close tag `</y>` does not match any open tag\")"),
            pin(format!("{base}<sheetData><row r=\"9\">"), Some(0), "Err XmlParse(\"unexpected EOF while skipping worksheet row\")"),
            pin(format!("{base}<?xml version=\"2.0\"?>"), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
            pin(format!("{base}<?xml version=\"2.0\"?>"), Some(5), "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p28_attribute_named_elements_in_rows() {
    check_pins(
        &[
            pin(wrap(r#"<row><@r>5</@r><c r="A5"><v>1</v></c></row>"#), None, "Ok [Row { r: 5, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A5\"), col: 1, s: None, t: None, rare: None, f: None, v: Some(\"1\"), is: None }], ext_lst: None }]"),
            pin(wrap(r#"<row r="1"><@r>5</@r></row>"#), None, "Err XmlDeserialize(\"duplicate field `@r`\")"),
            pin(wrap(r#"<row r="1"><@s>2</@s></row>"#), None, "Ok [Row { r: 1, s: Some(2), custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [], ext_lst: None }]"),
            pin(wrap(r#"<row r="1"><c r="A1"/><@s>2</@s></row>"#), None, "Ok [Row { r: 1, s: Some(2), custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: None, rare: None, f: None, v: None, is: None }], ext_lst: None }]"),
            pin(wrap(r#"<row r="1"><@hidden>1</@hidden></row>"#), None, "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: Some(true), custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [], ext_lst: None }]"),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p29_declarations_inside_sheet_data() {
    check_pins(
        &[
            pin(
                wrap("<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a\u{85}b</v></c></row><?xml version=\"1.1\"?><row r=\"2\"><c r=\"A2\" t=\"str\"><v>a\u{85}b</v></c></row>"),
                None,
                "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: FormulaString, rare: None, f: None, v: Some(\"a\\u{85}b\"), is: None }], ext_lst: None }, Row { r: 2, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A2\"), col: 1, s: None, t: FormulaString, rare: None, f: None, v: Some(\"a\\nb\"), is: None }], ext_lst: None }]",
            ),
            pin(
                wrap("<row r=\"1\"><?xml version=\"2.0\"?></row>"),
                None,
                "Err XmlDeserialize(\"ill-formed document: unknown XML version: either 1.0 or 1.1 is expected\")",
            ),
            pin(
                wrap("<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a\u{85}b</v><?xml version=\"1.1\"?></c></row>"),
                None,
                "Ok [Row { r: 1, s: None, custom_format: None, ht: None, hidden: None, custom_height: None, outline_level: None, collapsed: None, thick_top: None, thick_bot: None, ph: None, cells: [Cell { r: CompactCellRef(\"A1\"), col: 1, s: None, t: FormulaString, rare: None, f: None, v: Some(\"a\\u{85}b\"), is: None }], ext_lst: None }]",
            ),
        ],
        rows_outcome,
    );
}

#[test]
fn pin_p30_well_formedness_inside_sheet_data() {
    check_pins(
        &[
            pin(wrap(r#"<row r="1"><c r="A1"><v>1</w></c></row>"#), None, "Err XmlDeserialize(\"ill-formed document: expected `</v>`, but `</w>` was found\")"),
            pin(wrap(r#"<row r="1"><c r="A1"><v>1&amp</v></c></row>"#), None, "Err XmlDeserialize(\"ill-formed document: entity or character reference not closed: `;` not found before end of input\")"),
            pin(wrap(r#"<row r="1"></rowx>"#), None, "Err XmlDeserialize(\"ill-formed document: expected `</row>`, but `</rowx>` was found\")"),
            pin(wrap(r#"<row r="1" a/>"#), None, "Err XmlDeserialize(\"error while parsing attribute: position 11: attribute key must be directly followed by `=` or space\")"),
            pin(wrap(r#"<row r="1"><c r="A1"><v>1</v></c><u>&amp</u></row>"#), None, "Err XmlDeserialize(\"ill-formed document: entity or character reference not closed: `;` not found before end of input\")"),
        ],
        rows_outcome,
    );
}

fn read_sst(xml: &str, reader: ForcedReader) -> Result<Sst> {
    let _force = force(reader);
    deserialize_shared_strings_from_bytes(xml.as_bytes())
}

fn sst_outcome(result: &Result<Sst>) -> String {
    match result {
        Ok(sst) => format!("Ok {sst:?}"),
        Err(error) => error_text(error),
    }
}

/// Check shared-string pins against every reader.
fn check_sst_pins(pins: &[(String, &'static str)]) {
    let mut failures = Vec::new();
    for (index, (xml, expected)) in pins.iter().enumerate() {
        for reader in READERS {
            let actual = sst_outcome(&read_sst(xml, reader));
            if actual != *expected {
                failures.push(format!(
                    "case {index} {reader:?}\n  xml: {xml:?}\n  actual: {actual:?}\n  expected: {expected:?}"
                ));
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

fn sst(items: &str) -> String {
    format!(r#"<sst xmlns="{MAIN}" count="1" uniqueCount="1">{items}</sst>"#)
}

#[test]
fn pin_sst_s1_padded_text_without_space_attribute() {
    check_sst_pins(&[(sst("<si><t> a </t></si>"), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: None, value: \" a \" }), r: [], r_ph: [], phonetic_pr: None }] }")]);
}

#[test]
fn pin_sst_s2_blank_text() {
    check_sst_pins(&[
        (sst("<si><t> </t></si>"), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: None, value: \"\" }), r: [], r_ph: [], phonetic_pr: None }] }"),
        (
            sst(r#"<si><t> </t></si><si><t xml:space="preserve">b</t></si>"#),
            "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: None, value: \" \" }), r: [], r_ph: [], phonetic_pr: None }, Si { t: Some(T { xml_space: Some(\"preserve\"), value: \"b\" }), r: [], r_ph: [], phonetic_pr: None }] }",
        ),
    ]);
}

#[test]
fn pin_sst_s3_character_reference_space() {
    check_sst_pins(&[(sst("<si><t>&#32;</t></si>"), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: None, value: \"\" }), r: [], r_ph: [], phonetic_pr: None }] }")]);
}

#[test]
fn pin_sst_s4_cdata() {
    check_sst_pins(&[(sst("<si><t><![CDATA[ a<b ]]></t></si>"), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: None, value: \" a<b \" }), r: [], r_ph: [], phonetic_pr: None }] }")]);
}

#[test]
fn pin_sst_s5_rich_run_properties() {
    check_sst_pins(&[(
        sst(r#"<si><r><rPr><b/><sz val="11"/><color rgb="FF0000FF"/><rFont val="Calibri"/></rPr><t>x</t></r><r><t>y</t></r></si>"#),
        "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: None, r: [R { r_pr: Some(RPr { r_font: Some(FontName { val: \"Calibri\" }), charset: None, family: None, b: Some(BoolVal { val: None }), i: None, strike: None, outline: None, shadow: None, condense: None, extend: None, color: Some(Color { auto: None, indexed: None, rgb: Some(\"FF0000FF\"), theme: None, tint: None }), sz: Some(FontSize { val: 11.0 }), u: None, vert_align: None, scheme: None }), t: T { xml_space: None, value: \"x\" } }, R { r_pr: None, t: T { xml_space: None, value: \"y\" } }], r_ph: [], phonetic_pr: None }] }",
    )]);
}

#[test]
fn pin_sst_s6_text_after_runs() {
    check_sst_pins(&[(sst("<si><r><t>x</t></r><t>y</t></si>"), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: None, value: \"y\" }), r: [R { r_pr: None, t: T { xml_space: None, value: \"x\" } }], r_ph: [], phonetic_pr: None }] }")]);
}

#[test]
fn pin_sst_s7_two_texts() {
    check_sst_pins(&[(
        sst("<si><t>x</t><t>y</t></si>"),
        "Err XmlDeserialize(\"duplicate field `t`\")",
    )]);
}

#[test]
fn pin_sst_s8_phonetic_run_after_runs() {
    check_sst_pins(&[(
        sst(r#"<si><r><t>x</t></r><rPh sb="0" eb="1"><t>p</t></rPh></si>"#),
        "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: None, r: [R { r_pr: None, t: T { xml_space: None, value: \"x\" } }], r_ph: [PhoneticText { sb: Some(0), eb: Some(1), t: T { xml_space: None, value: \"p\" } }], phonetic_pr: None }] }",
    )]);
}

#[test]
fn pin_sst_s9_phonetic_properties() {
    check_sst_pins(&[(sst(r#"<si><t>x</t><phoneticPr fontId="1"/></si>"#), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: None, value: \"x\" }), r: [], r_ph: [], phonetic_pr: Some(XmlFragment { name: \"phoneticPr\", attributes: [(\"fontId\", \"1\")], children: [] }) }] }")]);
}

#[test]
fn pin_sst_s10_extension_before_items() {
    check_sst_pins(&[(sst("<extLst/><si/>"), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: None, r: [], r_ph: [], phonetic_pr: None }] }")]);
}

#[test]
fn pin_sst_s11_extension_after_items() {
    check_sst_pins(&[(sst("<si/><extLst/>"), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: None, r: [], r_ph: [], phonetic_pr: None }] }")]);
}

#[test]
fn pin_sst_s12_empty_item() {
    check_sst_pins(&[(sst("<si/>"), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: None, r: [], r_ph: [], phonetic_pr: None }] }")]);
}

#[test]
fn pin_sst_s13_nested_item_in_raw_mode() {
    check_sst_pins(&[(
        sst(r#"<si><t xml:space="preserve">a</t></si><extLst><si><t>b</t></si></extLst>"#),
        "Err XmlDeserialize(\"shared string item count mismatch: parsed 1, scanned 2\")",
    )]);
}

#[test]
fn pin_sst_s14_space_attributes() {
    check_sst_pins(&[
        (sst(r#"<si><t xml:space="preserve"> a </t></si>"#), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: Some(\"preserve\"), value: \" a \" }), r: [], r_ph: [], phonetic_pr: None }] }"),
        (sst(r#"<si><t xmlns:x="urn:x" x:space="preserve"> a </t></si>"#), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: Some(\"preserve\"), value: \" a \" }), r: [], r_ph: [], phonetic_pr: None }] }"),
        (
            sst(r#"<si><t xml:space="preserve" xmlns:x="urn:x" x:space="preserve">a</t></si>"#),
            "Err XmlDeserialize(\"duplicate field `@xml:space`\")",
        ),
        (sst(r#"<si><t space="preserve"> a </t></si>"#), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: Some(\"preserve\"), value: \" a \" }), r: [], r_ph: [], phonetic_pr: None }] }"),
    ]);
}

#[test]
fn pin_sst_s15_invalid_count() {
    check_sst_pins(&[(
        format!(r#"<sst xmlns="{MAIN}" count="x"><si><t>a</t></si></sst>"#),
        "Err XmlDeserialize(\"invalid type: string \\\"x\\\", expected u32\")",
    )]);
}

#[test]
fn pin_sst_s16_content_after_the_root_in_raw_mode() {
    let base = sst(r#"<si><t xml:space="preserve">a</t></si>"#);
    check_sst_pins(&[
        (format!("{base}<bad"), "Err XmlParse(\"syntax error: tag not closed: `>` not found before end of input\")"),
        (format!("{base}junk"), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: Some(\"preserve\"), value: \"a\" }), r: [], r_ph: [], phonetic_pr: None }] }"),
        (format!("{base}<!-- note -->"), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: Some(\"preserve\"), value: \"a\" }), r: [], r_ph: [], phonetic_pr: None }] }"),
        (format!("{base}<si><t>b</t></si>"), "Err XmlDeserialize(\"shared string item count mismatch: parsed 1, scanned 2\")"),
        (format!("{}<bad", sst("<si><t>a</t></si>")), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: None, value: \"a\" }), r: [], r_ph: [], phonetic_pr: None }] }"),
    ]);
}

#[test]
fn pin_sst_s18_shapes_outside_the_fast_path() {
    check_sst_pins(&[
        (sst("<si>x<t>a</t></si>"), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: None, value: \"a\" }), r: [], r_ph: [], phonetic_pr: None }] }"),
        (sst("<si><r><t>a</t></r><x:r xmlns:x=\"urn:x\"><t>b</t></x:r></si>"), "Err XmlDeserialize(\"duplicate field `r`\")"),
        (sst("<si><r><rPr/></r></si>"), "Err XmlDeserialize(\"missing field `t`\")"),
        (sst("<si><t>a<b/></t></si>"), "Err XmlDeserialize(\"duplicate field `$value`\")"),
        (sst("<si><t>&bogus;</t></si>"), "Err XmlDeserialize(\"at 0..5: unrecognized entity `bogus`\")"),
        (format!("<?xml version=\"1.1\"?>{}", sst("<si><t>a\u{85}b</t></si>")), "Ok Sst { xmlns: \"http://schemas.openxmlformats.org/spreadsheetml/2006/main\", count: Some(1), unique_count: Some(1), items: [Si { t: Some(T { xml_space: None, value: \"a\\nb\" }), r: [], r_ph: [], phonetic_pr: None }] }"),
        (sst("<si><r><t>a</t><t>b</t></r></si>"), "Err XmlDeserialize(\"duplicate field `t`\")"),
        (sst(r#"<si><r><rPr><b val="x"/></rPr><t>a</t></r></si>"#), "Err XmlDeserialize(\"invalid boolean: \\\"x\\\"\")"),
        (sst("<si><t>a</t></si><si><t>b</t>"), "Err XmlDeserialize(\"ill-formed document: expected `</si>`, but `</sst>` was found\")"),
    ]);
}

/// Deterministic xorshift64 generator for the differential tests.
struct Rng(u64);

impl Rng {
    fn next(&mut self) -> u64 {
        let mut x = self.0;
        x ^= x << 13;
        x ^= x >> 7;
        x ^= x << 17;
        self.0 = x;
        x
    }

    fn below(&mut self, bound: usize) -> usize {
        (self.next() % bound as u64) as usize
    }

    fn chance(&mut self, percent: usize) -> bool {
        self.below(100) < percent
    }

    fn pick<'a>(&mut self, items: &[&'a str]) -> &'a str {
        items[self.below(items.len())]
    }
}

/// Number of generated documents: `SHEETKIT_DIFF_CASES`, else 1,000. The weekly
/// Fuzz workflow runs more.
fn generated_cases() -> usize {
    std::env::var("SHEETKIT_DIFF_CASES")
        .ok()
        .and_then(|value| value.parse().ok())
        .unwrap_or(1_000)
}

/// Apply one random mutation to `xml`.
fn mutate(rng: &mut Rng, xml: &str) -> String {
    let bytes = xml.as_bytes();
    if bytes.is_empty() {
        return String::new();
    }
    let at = rng.below(bytes.len());
    let boundary = |mut index: usize| {
        while index > 0 && !xml.is_char_boundary(index) {
            index -= 1;
        }
        index
    };
    let at = boundary(at);
    match rng.below(7) {
        0 => {
            let end = boundary((at + 1).min(xml.len()));
            let end = if end == at {
                (at + 1..=xml.len())
                    .find(|&i| xml.is_char_boundary(i))
                    .unwrap_or(xml.len())
            } else {
                end
            };
            format!("{}{}", &xml[..at], &xml[end..])
        }
        1 => xml[..at].to_string(),
        2 => format!("{}&bogus;{}", &xml[..at], &xml[at..]),
        3 => format!("{}<u a=\"1\"><w/>x</u>{}", &xml[..at], &xml[at..]),
        4 => {
            let tags: Vec<usize> = xml.match_indices('<').map(|(index, _)| index).collect();
            if tags.len() < 2 {
                return xml.to_string();
            }
            let first = tags[rng.below(tags.len())];
            let end = xml[first..]
                .find('>')
                .map_or(xml.len(), |offset| first + offset + 1);
            format!("{}{}{}", &xml[..end], &xml[first..end], &xml[end..])
        }
        5 => {
            let tags: Vec<(usize, usize)> = xml
                .match_indices('<')
                .filter_map(|(index, _)| xml[index..].find('>').map(|end| (index, index + end + 1)))
                .collect();
            if tags.len() < 2 {
                return xml.to_string();
            }
            let a = tags[rng.below(tags.len())];
            let b = tags[rng.below(tags.len())];
            let (a, b) = if a.0 <= b.0 { (a, b) } else { (b, a) };
            if a.1 > b.0 {
                return xml.to_string();
            }
            format!(
                "{}{}{}{}{}",
                &xml[..a.0],
                &xml[b.0..b.1],
                &xml[a.1..b.0],
                &xml[a.0..a.1],
                &xml[b.1..]
            )
        }
        _ => xml.to_string(),
    }
}

fn sst_text(rng: &mut Rng) -> String {
    let parts = [
        "a",
        " ",
        "  b ",
        "&amp;",
        "&#65;",
        "_x0041_",
        "<![CDATA[ c ]]>",
        "<!--n-->",
        "\r\n",
        "\u{e9}",
        "<?p?>",
    ];
    (0..rng.below(4)).map(|_| rng.pick(&parts)).collect()
}

fn sst_t(rng: &mut Rng) -> String {
    let attributes = [
        "",
        "",
        r#" xml:space="preserve""#,
        r#" space="preserve""#,
        r#" xmlns:x="urn:x" x:space="preserve""#,
        r#" a="1""#,
    ];
    let attribute = rng.pick(&attributes);
    if rng.chance(10) {
        format!("<t{attribute}/>")
    } else {
        format!("<t{attribute}>{}</t>", sst_text(rng))
    }
}

fn sst_child(rng: &mut Rng) -> String {
    match rng.below(10) {
        0..=3 => sst_t(rng),
        4..=6 => {
            let properties = [
                "",
                "<rPr><b/></rPr>",
                r#"<rPr><sz val="11"/><color rgb="FF0000FF"/><rFont val="Calibri"/></rPr>"#,
                r#"<rPr><b val="0"/><i/></rPr>"#,
            ];
            format!("<r>{}{}</r>", rng.pick(&properties), sst_t(rng))
        }
        7 => rng
            .pick(&[
                r#"<rPh sb="0" eb="1"><t>p</t></rPh>"#,
                r#"<rPh sb="0" eb="1"><t xml:space="preserve"> p&amp;_x0041_ </t></rPh>"#,
                r#"<rPh sb="-1"><u><v/></u>x</rPh>"#,
                r#"<rPh sb="x" eb="1.5"><t>p<b/>q</t><t>r</t></rPh>"#,
                r#"<rPh><t> </t><r><t>s</t></r></rPh>"#,
                "<rPh/>",
            ])
            .to_string(),
        8 => rng
            .pick(&[
                r#"<phoneticPr fontId="1"/>"#,
                r#"<phoneticPr fontId="1" type="Hiragana" alignment="center" a="b"><u/></phoneticPr>"#,
                "<phoneticPr/>",
            ])
            .to_string(),
        _ => rng
            .pick(&["<u/>", " ", "<!--c-->", "<u><v/></u>"])
            .to_string(),
    }
}

fn generate_sst(rng: &mut Rng) -> String {
    let mut xml = String::new();
    if rng.chance(30) {
        xml.push_str(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#);
    }
    let roots = [
        format!(r#"<sst xmlns="{MAIN}" count="2" uniqueCount="2">"#),
        format!(r#"<sst xmlns="{MAIN}">"#),
        "<sst>".to_string(),
        format!(r#"<x:sst xmlns:x="{MAIN}">"#),
    ];
    let root = rng.below(roots.len());
    xml.push_str(&roots[root]);
    let prefix = if root == 3 { "x:" } else { "" };
    for _ in 0..rng.below(6) {
        if rng.chance(10) {
            xml.push_str(rng.pick(&["<extLst/>", " ", "<u>z</u>"]));
        }
        if rng.chance(10) {
            xml.push_str(&format!("<{prefix}si/>"));
            continue;
        }
        xml.push_str(&format!("<{prefix}si>"));
        for _ in 0..rng.below(4) {
            xml.push_str(&sst_child(rng));
        }
        xml.push_str(&format!("</{prefix}si>"));
    }
    xml.push_str(if root == 3 { "</x:sst>" } else { "</sst>" });
    xml
}

const DIFF_LIMITS: [Option<usize>; 5] = [None, Some(1), Some(2), Some(3), Some(8)];

fn direct_sst(xml: &str) -> Option<Sst> {
    let options = sheetkit_xml::sst_reader::SstReadOptions {
        raw_text: shared_strings_need_raw_scan(xml.as_bytes()),
        event_buffer_limit: xml_event_buffer_limit(),
    };
    sheetkit_xml::sst_reader::read_shared_strings(xml.as_bytes(), &options).unwrap()
}

#[test]
fn sst_direct_reader_takes_the_fast_path_for_common_shapes() {
    let shapes = [
        sst("<si><t>a</t></si>"),
        sst("<si><t> a </t></si>"),
        sst(r#"<si><t xml:space="preserve"> a </t></si>"#),
        sst("<si><t><![CDATA[ a<b ]]></t></si>"),
        sst(
            r#"<si><r><rPr><b/><sz val="11"/></rPr><t>x</t></r><r><t xml:space="preserve"> y</t></r></si>"#,
        ),
        sst("<si><r><t>x</t></r><t>y</t></si>"),
        sst(r#"<si><r><t>x</t></r><rPh sb="0" eb="1"><t>p</t></rPh></si>"#),
        sst(r#"<si><t>x</t><phoneticPr fontId="1"/></si>"#),
        sst(
            r#"<si><t>x</t><rPh sb="0" eb="1"><t>p</t></rPh><rPh sb="1" eb="2"><t>q</t></rPh></si>"#,
        ),
        sst("<extLst/><si/>"),
        sst("<si/><extLst/>"),
        format!(r#"<x:sst xmlns:x="{MAIN}"><x:si><x:t>a</x:t></x:si></x:sst>"#),
        format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>{}"#,
            sst("<si><t>&amp;_x0041_</t></si>")
        ),
    ];
    for xml in shapes {
        let direct = direct_sst(&xml).unwrap_or_else(|| panic!("fell back: {xml}"));
        let serde = read_sst(&xml, ForcedReader::Serde).unwrap();
        assert_eq!(direct, serde, "{xml}");
    }
}

/// Exactly `count` set-aside events made of whole elements and text runs.
fn set_aside_events(count: usize) -> String {
    match count {
        0 => String::new(),
        1 => "x".to_string(),
        _ if count.is_multiple_of(2) => "<u/>".repeat(count / 2),
        _ => format!("<u> </u>{}", "<u/>".repeat((count - 3) / 2)),
    }
}

fn limit_error(limit: usize) -> String {
    // Only the untrusted production limit carries the trust hint.
    let hint = if limit == XML_EVENT_BUFFER_LIMIT.get() {
        crate::trust::TRUST_HINT_SUFFIX
    } else {
        ""
    };
    format!("Err XmlDeserialize(\"deserializer buffered {limit} events, limit exceeded{hint}\")")
}

#[test]
fn boundary_sst_levels() {
    for events in [1, 2, 3, 8] {
        let _limit = limit(events);
        for (count, reads) in [(events, true), (events + 1, false)] {
            let aside = set_aside_events(count);
            let documents = [
                sst(&format!("<si><t>a</t></si>{aside}<si><t>b</t></si>")),
                sst(&format!("<si><r><t>a</t></r>{aside}</si>")),
                format!(
                    r#"<sst xmlns="{MAIN}" xmlns:xsi="{XSI}"><si><t>a</t></si>{aside}<si xsi:nil="true"/></sst>"#
                ),
            ];
            for xml in documents {
                let auto = sst_outcome(&read_sst(&xml, ForcedReader::Auto));
                let serde = sst_outcome(&read_sst(&xml, ForcedReader::Serde));
                assert_eq!(auto, serde, "{xml}");
                if reads {
                    assert!(auto.starts_with("Ok "), "{xml}: {auto}");
                } else {
                    assert_eq!(auto, limit_error(events), "{xml}");
                }
            }
        }
    }
}

#[test]
fn sst_generated_documents_match_serde() {
    let seed = 0x5eed_0001_u64;
    let mut rng = Rng(seed);
    let cases = generated_cases();
    let mut direct_count = 0usize;
    for case in 0..cases {
        let mut xml = generate_sst(&mut rng);
        if rng.chance(50) {
            xml = mutate(&mut rng, &xml);
        }
        for events in DIFF_LIMITS {
            let _limit = limit(events.unwrap_or(0));
            let auto = sst_outcome(&read_sst(&xml, ForcedReader::Auto));
            let serde = sst_outcome(&read_sst(&xml, ForcedReader::Serde));
            assert_eq!(
                auto, serde,
                "seed {seed:#x} case {case} limit {events:?}\n{xml}"
            );
            if events.is_none() {
                if let Some(direct) = direct_sst(&xml) {
                    direct_count += 1;
                    assert_eq!(
                        Some(direct),
                        read_sst(&xml, ForcedReader::Serde).ok(),
                        "{xml}"
                    );
                }
            }
        }
    }
    println!("shared-string documents: {cases}, read directly: {direct_count}");
    assert!(
        direct_count > cases / 4,
        "direct reader used for {direct_count} of {cases}"
    );
}

fn ws_text(rng: &mut Rng) -> String {
    let parts = [
        "1",
        "2.5",
        " ",
        " 7 ",
        "a",
        "&amp;",
        "&#65;",
        "&lt;",
        "_x0041_",
        "<![CDATA[ 3 ]]>",
        "<!--n-->",
        "<?p?>",
        "\r\n",
        "\u{e9}",
        "\t",
    ];
    (0..rng.below(4)).map(|_| rng.pick(&parts)).collect()
}

fn ws_cell(rng: &mut Rng, row: usize, column: usize, prefix: &str) -> String {
    let reference = format!("{}{row}", (b'A' + (column % 26) as u8) as char);
    let mut attributes = String::new();
    match rng.below(20) {
        0 => {}
        1 => attributes.push_str(r#" r="a1""#),
        2 => attributes.push_str(&format!(r#" r=" {reference}""#)),
        _ => attributes.push_str(&format!(r#" r="{reference}""#)),
    }
    if rng.chance(30) {
        attributes.push_str(rng.pick(&[r#" s="1""#, r#" s="x""#, r#" s=" 2""#, r#" s="&#x33;""#]));
    }
    if rng.chance(40) {
        attributes.push_str(rng.pick(&[
            r#" t="s""#,
            r#" t="str""#,
            r#" t="inlineStr""#,
            r#" t="b""#,
            r#" t="e""#,
            r#" t="n""#,
            r#" t="bogus""#,
        ]));
    }
    if rng.chance(5) {
        attributes.push_str(rng.pick(&[
            r#" xsi:nil="true""#,
            r#" x:s="4""#,
            r#" t="s""#,
            r#" foo="&bogus;""#,
            r#" xmlns:q="urn:q""#,
            " a",
        ]));
    }
    if rng.chance(15) {
        attributes.push_str(rng.pick(&[
            r#" cm="1""#,
            r#" cm="0""#,
            r#" vm="7" ph="1""#,
            r#" ph="0""#,
            r#" cm="x" vm="-1" ph="maybe""#,
            r#" vm="" ph="""#,
            r#" cm="1" x:cm="2""#,
            r#" ph="&bogus;""#,
        ]));
    }
    if rng.chance(10) {
        return format!("<{prefix}c{attributes}/>");
    }
    let mut children = String::new();
    for _ in 0..rng.below(3) + 1 {
        children.push_str(&match rng.below(14) {
            0..=5 => format!("<{prefix}v>{}</{prefix}v>", ws_text(rng)),
            6 => format!("<{prefix}v/>"),
            7 => {
                let attributes = rng.pick(&["", r#" t="shared" si="0""#, r#" t="array" ref="A1:A2""#, r#" si="x""#, r#" t="array" ref="A1" aca="1" ca="true" bx="0""#, r#" t="dataTable" ref="A1:A2" dt2D="1" dtr="0" del1="0" del2="?" r1="B1" r2="C&amp;1""#, r#" ca="1" x:ca="1""#, r#" ca="" r1="""#]);
                format!("<{prefix}f{attributes}>{}</{prefix}f>", ws_text(rng))
            }
            8 => format!("<{prefix}is><{prefix}t>{}</{prefix}t></{prefix}is>", ws_text(rng)),
            9 => format!(
                "<{prefix}is><{prefix}r><{prefix}rPr><{prefix}b/></{prefix}rPr><{prefix}t>x</{prefix}t></{prefix}r>{}</{prefix}is>",
                rng.pick(&["", "<u/>", "z", " ", r#"<rPh sb="0" eb="1"><t>p</t></rPh>"#, r#"<rPh sb="0" eb="1"><t xml:space="preserve"> p </t></rPh>"#, r#"<rPh sb="0" eb="1">p</rPh>"#, r#"<phoneticPr fontId="1" x14ac:a="b"/>"#, r#"<phoneticPr/><phoneticPr type="Hiragana"/>"#])
            ),
            10 => rng.pick(&["<u/>", "<u>&bogus;</u>", "<extLst><ext/></extLst>", "<extLst><ext a='&lt;'><![CDATA[c]]> &amp;<x14ac:b/></ext></extLst><extLst/>", "x", " "]).to_string(),
            11 => rng.pick(&["<!--c-->", "<?p?>", "&amp;"]).to_string(),
            12 => rng.pick(&["<v xsi:nil=\"true\">1</v>", "<x:v>9</x:v>", "<v>1<w/></v>", "<@r>A1</@r>"]).to_string(),
            _ => format!("<{prefix}v>{}</{prefix}v>", ws_text(rng)),
        });
    }
    format!("<{prefix}c{attributes}>{children}</{prefix}c>")
}

fn ws_row(rng: &mut Rng, row: usize, prefix: &str) -> String {
    let mut attributes = String::new();
    if !rng.chance(12) {
        attributes.push_str(&format!(r#" r="{row}""#));
    }
    for (chance, attribute) in [
        (20, r#" spans="1:3""#),
        (10, r#" s="2" customFormat="1""#),
        (10, r#" ht="15.5" customHeight="true""#),
        (5, r#" hidden="1""#),
        (5, r#" outlineLevel="2""#),
        (10, r#" x14ac:dyDescent="0.25""#),
        (2, r#" ht="x""#),
        (2, r#" r="9""#),
        (2, r#" x:r="9""#),
        (2, r#" hidden="maybe""#),
        (10, r#" collapsed="1" thickTop="0""#),
        (5, r#" thickBot="true" ph="1""#),
        (3, r#" ph="maybe" collapsed="""#),
        (2, r#" x:ph="1""#),
    ] {
        if rng.chance(chance) {
            attributes.push_str(attribute);
        }
    }
    if rng.chance(8) {
        return format!("<{prefix}row{attributes}/>");
    }
    let mut children = String::new();
    for column in 0..rng.below(5) {
        if rng.chance(12) {
            children.push_str(rng.pick(&[
                "<u/>",
                "<u>t</u>",
                " ",
                "\n  ",
                "x",
                "<!--c-->",
                "<extLst><ext uri=\"u\"/></extLst>",
                "<extLst/><extLst><ext/></extLst>",
                "<x:extLst><!--c--><ext> a&#13;<u xmlns=\"\"/></ext></x:extLst>",
                "<u> </u>",
                "&bogus;",
                "<@s>3</@s>",
                "<@ph>1</@ph>",
                "<@thickBot>?</@thickBot>",
                "<x:c r=\"Z1\"/>",
                "<row r=\"99\"/>",
            ]));
        }
        children.push_str(&ws_cell(rng, row, column, prefix));
    }
    format!("<{prefix}row{attributes}>{children}</{prefix}row>")
}

/// Worksheet children without a typed field, one per schema slot, and forms
/// whose slot depends on their content or their neighbours.
const OPAQUE_CHILDREN: [&str; 23] = [
    r#"<sheetCalcPr fullCalcOnLoad="1"/>"#,
    r#"<protectedRanges><protectedRange name="p" sqref="A1"/></protectedRanges>"#,
    r#"<scenarios><scenario name="s"><inputCells r="A1" val="1"/></scenario></scenarios>"#,
    r#"<sortState ref="A1:A3"><sortCondition ref="A1"/></sortState>"#,
    "<dataConsolidate/>",
    "<customSheetViews><customSheetView guid=\"g\"><headerFooter><oddHeader> a\r\nb </oddHeader></headerFooter></customSheetView></customSheetViews>",
    r#"<phoneticPr fontId="1"/>"#,
    "<customProperties/>",
    r#"<cellWatches><cellWatch r="A1"/></cellWatches>"#,
    r#"<ignoredErrors><ignoredError sqref="A1"/></ignoredErrors>"#,
    "<smartTags/>",
    r#"<legacyDrawingHF r:id="rId7"/>"#,
    "<drawingHF/>",
    r#"<picture r:id="rId8"/>"#,
    "<oleObjects><!--c--><oleObject/> </oleObjects>",
    "<webPublishItems/>",
    r#"<mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice Requires="x14ac"><controls><control/></controls></mc:Choice><mc:Fallback/></mc:AlternateContent>"#,
    r#"<mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice Requires="x"><u/></mc:Choice></mc:AlternateContent>"#,
    "<x:sortState/>",
    r#"<x14ac:other x14ac:a="&lt;&#65;"><![CDATA[ c ]]></x14ac:other>"#,
    "<u xmlns=\"urn:u\"><v>&amp;</v></u>",
    "<picture>&bogus;</picture>",
    "<sheetData2/>",
];

/// Typed children that carry captured content or newly modelled attributes.
/// The first three come before `sheetData`.
const CAPTURING_CHILDREN: [&str; 11] = [
    r#"<sheetPr syncRef="A1" published="x"><tabColor auto="1" tint="0.5"/><mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice Requires="x"><outlinePr/></mc:Choice></mc:AlternateContent><pageSetUpPr fitToPage="1"/></sheetPr>"#,
    r#"<sheetViews><sheetView workbookViewId="0"/><sheetView workbookViewId="1" showZeros="0" rightToLeft="?"><pivotSelection/><pane xSplit="1.5"/><selection activeCellId="1"/><extLst/></sheetView><extLst><ext uri="v"/></extLst></sheetViews>"#,
    r#"<cols><col min="1" max="2" bestFit="1" phonetic="x" collapsed="0"/></cols>"#,
    r#"<extLst><ext uri="a"><x14ac:rule x14ac:id="1">t</x14ac:rule></ext> <x:ext uri="b"/></extLst>"#,
    r#"<autoFilter ref="A1:B2"><filterColumn colId="0"><filters blank="1"/></filterColumn><sortState ref="A1"/></autoFilter>"#,
    r#"<conditionalFormatting sqref="A1"><cfRule type="a" priority="1"/><cfRule type="b" priority="2" stdDev="1" timePeriod="today"><extLst><ext/></extLst></cfRule><cfRule type="c" priority="-7"><u/><iconSet><cfvo type="num"/><cfvo type="num"><extLst><ext/></extLst></cfvo></iconSet></cfRule><extLst/></conditionalFormatting>"#,
    r#"<dataValidations><dataValidation type="list" sqref="A1"><mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice Requires="x14ac"><x14ac:list>"a,b"</x14ac:list></mc:Choice><mc:Fallback><formula1>"a &amp; b"</formula1></mc:Fallback></mc:AlternateContent></dataValidation><u/><dataValidation sqref="A2"><u/><formula2>2</formula2></dataValidation></dataValidations>"#,
    r#"<sheetProtection algorithmName="SHA-512" hashValue="h" saltValue="s" spinCount="5"/>"#,
    r#"<pageSetup pageOrder="overThenDown" copies="x" errors="NA"/>"#,
    r#"<headerFooter differentFirst="1"><firstHeader> f </firstHeader><evenFooter>e</evenFooter></headerFooter>"#,
    r#"<rowBreaks><brk id="1" min="0" pt="1"/></rowBreaks>"#,
];

/// A cell without faults, half of the time without a reference.
fn valid_cell(rng: &mut Rng, reference: Option<String>) -> String {
    let mut attributes = String::new();
    if let Some(reference) = reference {
        attributes.push_str(&format!(r#" r="{reference}""#));
    }
    for (chance, attribute) in [
        (20, r#" s="1""#),
        (20, r#" cm="1""#),
        (20, r#" vm="7""#),
        (20, r#" ph="1""#),
        (5, r#" xmlns:q="urn:q""#),
    ] {
        if rng.chance(chance) {
            attributes.push_str(attribute);
        }
    }
    attributes.push_str(rng.pick(&["", "", r#" t="str""#, r#" t="n""#, r#" t="s""#]));
    let formula = rng.pick(&[
        "",
        "",
        "<f>A1</f>",
        r#"<f t="array" ref="A1" aca="1" ca="true" bx="0">A1</f>"#,
        r#"<f t="dataTable" ref="A1:A2" dt2D="1" dtr="0" del1="0" del2="?" r1="B1" r2="C&amp;1"/>"#,
    ]);
    let value = rng.pick(&["", "<v> 1 </v>", "<v>  b\n</v>", "<v/>", "<v> </v>"]);
    let inline = rng.pick(&[
        "",
        "",
        "<is><t> a </t></is>",
        r#"<is><r><t>x</t></r><rPh sb="0" eb="1"><t xml:space="preserve"> p </t></rPh></is>"#,
    ]);
    format!("<c{attributes}>{formula}{value}{inline}</c>")
}

/// A worksheet that every reader accepts, so that their values are compared.
fn generate_valid_worksheet(rng: &mut Rng) -> String {
    let mut xml = String::new();
    if rng.chance(10) {
        xml.push_str(r#"<?xml version="1.1"?>"#);
    }
    xml.push_str(&format!(
        r#"<worksheet xmlns="{MAIN}" xmlns:x="{MAIN}" xmlns:xsi="{XSI}" xmlns:x14ac="urn:x14ac" xmlns:r="urn:r">"#
    ));
    let children = |rng: &mut Rng, xml: &mut String, typed: &[&str]| {
        for child in typed {
            if rng.chance(20) {
                xml.push_str(rng.pick(&OPAQUE_CHILDREN).replace("&bogus;", "").as_str());
            }
            if rng.chance(30) {
                xml.push_str(child);
            }
        }
    };
    let (head, tail) = CAPTURING_CHILDREN.split_at(3);
    children(rng, &mut xml, head);
    if rng.chance(5) {
        xml.push_str(CF);
    }
    xml.push_str("<sheetData>");
    let mut row = 0usize;
    for _ in 0..rng.below(5) {
        row += 1;
        let mut attributes = String::new();
        if rng.chance(60) {
            row += rng.below(3);
            attributes.push_str(&format!(r#" r="{row}""#));
        }
        for (chance, attribute) in [
            (10, r#" ht="15.5""#),
            (20, r#" collapsed="1" thickTop="0""#),
            (20, r#" thickBot="true""#),
            (20, r#" ph="1""#),
        ] {
            if rng.chance(chance) {
                attributes.push_str(attribute);
            }
        }
        xml.push_str(&format!("<row{attributes}>"));
        let mut column = 0usize;
        for _ in 0..rng.below(5) {
            let gap = rng.chance(50).then(|| rng.below(3));
            column += gap.unwrap_or(0);
            let reference = gap.map(|_| format!("{}{row}", (b'A' + column as u8) as char));
            column += 1;
            xml.push_str(&valid_cell(rng, reference));
        }
        xml.push_str("</row>");
    }
    xml.push_str("</sheetData>");
    children(rng, &mut xml, tail);
    xml.push_str("</worksheet>");
    xml
}

fn generate_worksheet(rng: &mut Rng) -> String {
    let mut xml = String::new();
    let xml11 = rng.chance(5);
    if xml11 {
        xml.push_str(r#"<?xml version="1.1"?>"#);
    } else if rng.chance(30) {
        xml.push_str(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#);
    }
    let prefixed = rng.chance(5);
    let prefix = if prefixed { "x:" } else { "" };
    let namespaces =
        format!(r#" xmlns:x="{MAIN}" xmlns:xsi="{XSI}" xmlns:x14ac="urn:x14ac" xmlns:r="urn:r""#);
    if prefixed {
        xml.push_str(&format!("<x:worksheet{namespaces}>"));
    } else {
        xml.push_str(&format!(r#"<worksheet xmlns="{MAIN}"{namespaces}>"#));
    }
    let head = [
        r#"<sheetPr><tabColor rgb="FF00FF00"/></sheetPr>"#,
        r#"<dimension ref="A1:C3"/>"#,
        VIEWS,
        r#"<sheetFormatPr defaultRowHeight="15"/>"#,
        r#"<cols><col min="1" max="2" width="9"/></cols>"#,
        "<u/>",
        " ",
        BAD_VIEWS,
    ];
    for _ in 0..rng.below(3) {
        xml.push_str(rng.pick(&head));
    }
    if rng.chance(8) {
        xml.push_str(CF);
    }
    if rng.chance(20) {
        xml.push_str(rng.pick(&OPAQUE_CHILDREN));
    }
    if rng.chance(15) {
        xml.push_str(rng.pick(&CAPTURING_CHILDREN));
    }
    xml.push_str(&format!("<{prefix}sheetData>"));
    let rows = rng.below(6);
    for row in 1..=rows {
        if rng.chance(8) {
            xml.push_str(rng.pick(&[
                "<u/>",
                " ",
                "x",
                "<u>&bogus;</u>",
                "<!--c-->",
                "<x:row r=\"50\"/>",
            ]));
        }
        xml.push_str(&ws_row(rng, row, prefix));
    }
    xml.push_str(&format!("</{prefix}sheetData>"));
    let tail = [
        MARGINS,
        CF,
        r#"<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>"#,
        r#"<hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks>"#,
        "<u>z</u>",
        BAD_MARGINS,
        VIEWS,
        "<sheetData/>",
    ];
    for _ in 0..rng.below(4) {
        xml.push_str(match rng.below(4) {
            0 => rng.pick(&OPAQUE_CHILDREN),
            1 => rng.pick(&CAPTURING_CHILDREN),
            _ => rng.pick(&tail),
        });
    }
    xml.push_str(if prefixed {
        "</x:worksheet>"
    } else {
        "</worksheet>"
    });
    xml
}

/// Whether the outcome of `result` is an error of the skipped-event limit.
fn is_limit_error(outcome: &str) -> bool {
    outcome.contains("events, limit exceeded")
}

/// A depth-1 `conditionalFormatting` element comes before `sheetData`.
fn conditional_formatting_first(xml: &str) -> bool {
    // `sheetData2` is another element.
    let sheet_data = xml
        .match_indices("sheetData")
        .map(|(at, name)| (at, xml[at + name.len()..].chars().next()))
        .find(|(_, next)| !next.is_some_and(char::is_alphanumeric))
        .map(|(at, _)| at);
    match (xml.find("conditionalFormatting"), sheet_data) {
        (Some(cf), Some(data)) => cf < data,
        (Some(_), None) => true,
        _ => false,
    }
}

#[test]
fn worksheet_generated_documents_match_the_serde_and_legacy_readers() {
    let seed = 0x5eed_0002_u64;
    let mut rng = Rng(seed);
    let cases = generated_cases();
    let mut runs = 0usize;
    let mut accepted = 0usize;
    let mut message_differences = Vec::new();
    let mut differing_cases: Vec<usize> = Vec::new();
    let mut documented = 0usize;
    let mut documented_limit = 0usize;
    for case in 0..cases {
        let valid = rng.chance(40);
        let mut xml = if valid {
            generate_valid_worksheet(&mut rng)
        } else {
            generate_worksheet(&mut rng)
        };
        if !valid && rng.chance(50) {
            xml = mutate(&mut rng, &xml);
        }
        let random_limit = Some(rng.below(6) as u32);
        for row_limit in [None, Some(0), Some(1), random_limit] {
            for events in DIFF_LIMITS {
                let _limit = limit(events.unwrap_or(0));
                runs += 1;
                let auto = rows_or_error(&read_sheet(&xml, row_limit, ForcedReader::Auto));
                let serde = rows_or_error(&read_sheet(&xml, row_limit, ForcedReader::Serde));
                let legacy = rows_or_error(&read_sheet(&xml, row_limit, ForcedReader::Legacy));
                let context = format!(
                    "seed {seed:#x} case {case} row_limit {row_limit:?} limit {events:?}\n{xml}"
                );
                assert_eq!(
                    auto.is_ok(),
                    serde.is_ok(),
                    "auto {auto:?} serde {serde:?} {context}"
                );
                if valid && events.is_none() {
                    assert!(auto.is_ok(), "{auto:?} {context}");
                }
                if let (Ok(a), Ok(s)) = (&auto, &serde) {
                    assert_eq!(a, s, "{context}");
                    accepted += 1;
                }
                if let (Err(a), Err(s)) = (&auto, &serde) {
                    if a != s && differing_cases.last() != Some(&case) {
                        differing_cases.push(case);
                        if message_differences.len() < 40 {
                            message_differences.push(format!("{a}\n  vs serde {s}\n  {context}"));
                        }
                    }
                }
                match (&legacy, &serde) {
                    // The one documented difference: with conditionalFormatting
                    // before sheetData, a whole-document parse sets aside every
                    // sheetData event, so it counts them against the limit and
                    // forms them (resolving references) where serde reading
                    // sheetData alone ignores them.
                    (Err(l), Ok(_)) if conditional_formatting_first(&xml) => {
                        if is_limit_error(l) {
                            documented_limit += 1;
                        }
                        documented += 1;
                    }
                    _ => {
                        assert_eq!(
                            legacy.is_ok(),
                            auto.is_ok(),
                            "auto {auto:?} legacy {legacy:?} {context}"
                        );
                        if let (Ok(l), Ok(a)) = (&legacy, &auto) {
                            assert_eq!(l, a, "{context}");
                        }
                    }
                }
            }
        }
    }
    println!(
        "worksheet documents: {cases}, runs: {runs}, accepted: {accepted}, documented differences: {documented} ({documented_limit} of them limit errors)"
    );
    println!(
        "documents whose error text differs from the serde path (several faults): {}",
        differing_cases.len()
    );
    for difference in &message_differences {
        println!("message difference: {difference}");
    }
}

fn rows_or_error(result: &Result<WorksheetXml>) -> std::result::Result<String, String> {
    match result {
        Ok(ws) => Ok(format!("{ws:?}")),
        Err(error) => Err(format!("{error:?}")),
    }
}

/// The four ways a worksheet's sheetData can be read: the direct reader,
/// the serde path forced, an XML 1.1 document and a document with
/// conditionalFormatting before sheetData.
fn path_documents(sheet_data: &str) -> Vec<(&'static str, String, ForcedReader)> {
    vec![
        ("direct", wrap(sheet_data), ForcedReader::Auto),
        ("serde", wrap(sheet_data), ForcedReader::Serde),
        (
            "xml 1.1",
            format!("<?xml version=\"1.1\"?>{}", wrap(sheet_data)),
            ForcedReader::Auto,
        ),
        (
            "conditional formatting first",
            format!(
                r#"<worksheet xmlns="{MAIN}">{CF}<sheetData>{sheet_data}</sheetData></worksheet>"#
            ),
            ForcedReader::Auto,
        ),
    ]
}

/// Read `sheet_data` on every path with the limit `events` and require
/// the outcome to read (`reads`) or to fail with the limit error. The
/// conditionalFormatting-first document sets aside its two placeholder
/// events in the rest of the worksheet, so it is checked from a limit of 2.
fn check_boundary(sheet_data: &str, events: usize, reads: bool) {
    let _limit = limit(events);
    let mut outcomes = Vec::new();
    for (path, xml, reader) in path_documents(sheet_data) {
        if path == "conditional formatting first" && events < 2 {
            assert_eq!(
                rows_outcome(&read_sheet(&xml, None, reader)),
                limit_error(events),
                "{path}: {xml}"
            );
            continue;
        }
        let outcome = rows_outcome(&read_sheet(&xml, None, reader));
        if reads {
            assert!(
                outcome.starts_with("Ok "),
                "{path} limit {events}: {outcome}\n{xml}"
            );
        } else {
            assert_eq!(outcome, limit_error(events), "{path}: {xml}");
        }
        outcomes.push((path, outcome));
    }
    for (path, outcome) in &outcomes {
        assert_eq!(
            outcome, &outcomes[0].1,
            "{path} differs from {}",
            outcomes[0].0
        );
    }
}

const LIMITS: [usize; 4] = [1, 2, 3, 8];

#[test]
fn boundary_sheet_data_level() {
    for events in LIMITS {
        for (count, reads) in [(events, true), (events + 1, false)] {
            let aside = set_aside_events(count);
            check_boundary(
                &format!(r#"<row r="1"/>{aside}<row r="2"/>"#),
                events,
                reads,
            );
        }
    }
}

#[test]
fn boundary_row_level() {
    for events in LIMITS {
        for (count, reads) in [(events, true), (events + 1, false)] {
            let aside = set_aside_events(count);
            check_boundary(
                &format!(r#"<row r="1"><c r="A1"/>{aside}<c r="B1"/></row>"#),
                events,
                reads,
            );
        }
    }
}

#[test]
fn boundary_both_levels() {
    for events in LIMITS {
        for outer in [1, events.saturating_sub(1)] {
            for (count, reads) in [(events, true), (events + 1, false)] {
                let inner = count.saturating_sub(outer);
                check_boundary(
                    &format!(
                        r#"<row r="1"/>{}<row r="2"><c r="A2"/>{}</row>"#,
                        set_aside_events(outer),
                        set_aside_events(inner)
                    ),
                    events,
                    reads,
                );
            }
        }
    }
}

/// `outer` events at sheetData level and `inner` at row level, then an
/// inline string cell with `cell` as its content.
fn inline_string_case(outer: usize, inner: usize, cell: &str) -> String {
    format!(
        r#"<row r="1"/>{}<row r="2"><c r="A2"/>{}{cell}</row>"#,
        set_aside_events(outer),
        set_aside_events(inner)
    )
}

#[test]
fn boundary_inline_string_with_room() {
    for events in LIMITS {
        for in_cell in 1..=events {
            let used = events - in_cell;
            let outer = used / 2;
            let inner = used - outer;
            for (pushed, reads) in [(in_cell, true), (in_cell + 1, false)] {
                let cell = format!(
                    r#"<c r="B2" t="inlineStr"><is><r><t>x</t></r>{}</is></c>"#,
                    set_aside_events(pushed)
                );
                check_boundary(&inline_string_case(outer, inner, &cell), events, reads);
            }
        }
    }
}

#[test]
fn boundary_inline_string_without_room() {
    for events in LIMITS {
        let outer = events / 2;
        let inner = events - outer;
        let pushes = r#"<c r="B2" t="inlineStr"><is><r><t>x</t></r><u/></is></c>"#;
        check_boundary(&inline_string_case(outer, inner, pushes), events, false);
        let quiet = r#"<c r="B2" t="inlineStr"><is><r><t>x</t></r></is></c>"#;
        check_boundary(&inline_string_case(outer, inner, quiet), events, true);

        let _limit = limit(events);
        let before = r#"<c r="B2" s="x" t="inlineStr"><is><r><t>x</t></r><u/></is></c>"#;
        let after = r#"<c r="B2" t="inlineStr"><is><r><t>x</t></r><u/></is><v>1</v><v>2</v></c>"#;
        for (cell, expected) in [
            (
                before,
                "Err XmlDeserialize(\"invalid type: string \\\"x\\\", expected u32\")".to_string(),
            ),
            (after, limit_error(events)),
        ] {
            for (path, xml, reader) in path_documents(&inline_string_case(outer, inner, cell)) {
                if path == "conditional formatting first" && events < 2 {
                    continue;
                }
                assert_eq!(
                    rows_outcome(&read_sheet(&xml, None, reader)),
                    expected,
                    "{path}: {xml}"
                );
            }
        }
    }
}

#[test]
fn boundary_inline_string_release() {
    // The rPh subtree (3 events) and <u/> (2) are set aside while the run
    // list is open; when <is> ends they are read back, and <u/> is set aside
    // again while the rPh list is open.
    let cell =
        r#"<c r="B2" t="inlineStr"><is><r><t>a</t></r><rPh sb="0" eb="1">p</rPh><u/></is></c>"#;
    for events in [5, 6] {
        for outer in 0..=2 {
            let reads = 5 + outer <= events;
            check_boundary(&inline_string_case(outer, 0, cell), events, reads);
        }
    }
    for events in LIMITS {
        let _limit = limit(events);
        let outcomes: Vec<String> = path_documents(&inline_string_case(0, 0, cell))
            .into_iter()
            .filter(|(path, _, _)| events >= 2 || *path != "conditional formatting first")
            .map(|(_, xml, reader)| rows_outcome(&read_sheet(&xml, None, reader)))
            .collect();
        assert!(
            outcomes.windows(2).all(|pair| pair[0] == pair[1]),
            "{outcomes:?}"
        );
    }
}

#[test]
fn boundary_skeleton() {
    for events in LIMITS {
        let _limit = limit(events);
        for (count, reads) in [(events, true), (events + 1, false)] {
            let xml = format!(
                r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"/></sheetData>{CF}{}</worksheet>"#,
                set_aside_events(count)
            );
            for reader in [ForcedReader::Auto, ForcedReader::Serde] {
                let outcome = rows_outcome(&read_sheet(&xml, None, reader));
                if reads {
                    assert!(outcome.starts_with("Ok "), "{reader:?}: {outcome}");
                } else {
                    assert_eq!(outcome, limit_error(events), "{reader:?}: {xml}");
                }
            }
        }
    }
}

#[test]
fn boundary_cf_first_large_sheet_data() {
    for events in [2, 3, 8] {
        let _limit = limit(events);
        let rows: String = (1..=events)
            .map(|row| format!(r#"<row r="{row}"/>"#))
            .collect();
        let body = format!(r#"{CF}<sheetData>{rows}</sheetData>"#);
        let documents = [
            format!(r#"<worksheet xmlns="{MAIN}">{body}</worksheet>"#),
            format!(r#"<?xml version="1.1"?><worksheet xmlns="{MAIN}">{body}</worksheet>"#),
        ];
        for xml in documents {
            let auto = rows_outcome(&read_sheet(&xml, None, ForcedReader::Auto));
            let serde = rows_outcome(&read_sheet(&xml, None, ForcedReader::Serde));
            assert!(auto.starts_with("Ok "), "{auto}");
            assert_eq!(auto, serde);
            // The documented difference: a whole-document parse sets aside
            // all 2 * events sheetData events.
            assert_eq!(
                rows_outcome(&read_sheet(&xml, None, ForcedReader::Legacy)),
                limit_error(events)
            );
        }
    }
}

#[test]
fn boundary_blank_text_inside_set_aside_subtrees_counts() {
    for events in [3, 4] {
        let _limit = limit(events);
        // <u> </u> is three events: start, the blank run, end.
        let xml = wrap(r#"<row r="1"/><u> </u><row r="2"/>"#);
        let expected = if events >= 3 { "Ok " } else { "Err" };
        for reader in READERS {
            let outcome = rows_outcome(&read_sheet(&xml, None, reader));
            assert!(outcome.starts_with(expected), "{reader:?}: {outcome}");
        }
        let _two = limit(2);
        for reader in READERS {
            assert_eq!(
                rows_outcome(&read_sheet(&xml, None, reader)),
                limit_error(2)
            );
        }
    }
}

/// The production limit, exactly reached and exceeded.
#[test]
fn boundary_at_the_production_limit() {
    let events = XML_EVENT_BUFFER_LIMIT.get();
    let reaching = "<u/>".repeat(events / 2);
    let direct = |extra: &str| wrap(&format!(r#"<row r="1"/>{reaching}{extra}"#));
    let xml11 = |extra: &str| format!("<?xml version=\"1.1\"?>{}", direct(extra));
    for (xml, reads) in [
        (direct(""), true),
        (direct("x"), false),
        (xml11(""), true),
        (xml11("x"), false),
    ] {
        let outcome = rows_outcome(&read_sheet(&xml, None, ForcedReader::Auto));
        if reads {
            assert!(
                outcome.starts_with("Ok "),
                "{}",
                &outcome[..outcome.len().min(200)]
            );
        } else {
            assert_eq!(outcome, limit_error(events));
        }
    }
    let shared = |extra: &str| {
        sst(&format!(
            "<si><t>a</t></si>{reaching}{extra}<si><t>b</t></si>"
        ))
    };
    for (xml, reads) in [(shared(""), true), (shared("<u/>"), false)] {
        assert_eq!(direct_sst(&xml).is_some(), reads);
        let outcome = sst_outcome(&read_sst(&xml, ForcedReader::Auto));
        if reads {
            assert!(outcome.starts_with("Ok "));
        } else {
            assert_eq!(outcome, limit_error(events));
        }
    }
}

/// Every reader must report exactly what the legacy reader reports.
fn check_against_legacy(xmls: &[String]) {
    for xml in xmls {
        let legacy = rows_outcome(&read_sheet(xml, None, ForcedReader::Legacy));
        assert!(legacy.contains("duplicate"), "{xml}: {legacy}");
        for reader in [ForcedReader::Auto, ForcedReader::Serde] {
            assert_eq!(
                rows_outcome(&read_sheet(xml, None, reader)),
                legacy,
                "{reader:?}: {xml}"
            );
        }
    }
}

/// `count` attributes: fillers, `key` at `first`, and a second `key`
/// (written as `duplicate`) last.
fn attribute_list(count: usize, first: usize, key: &str, value: &str, duplicate: &str) -> String {
    (0..count)
        .map(|index| {
            if index == first {
                format!(r#" {key}="{value}""#)
            } else if index == count - 1 {
                format!(r#" {duplicate}="{value}""#)
            } else {
                format!(r#" a{index}="1""#)
            }
        })
        .collect()
}

#[test]
fn pin_p11b_duplicate_attribute_positions() {
    let mut xmls = Vec::new();
    for count in 2..=16 {
        for first in [0, (count - 1) / 2, count - 2] {
            for (key, value) in [("r", "A1"), ("s", "1"), ("t", "n")] {
                for duplicate in [key.to_string(), format!("x:{key}")] {
                    let attributes = attribute_list(count, first, key, value, &duplicate);
                    xmls.push(wrap(&format!(
                        r#"<row r="1" xmlns:x="urn:x"><c{attributes}><v>1</v></c></row>"#
                    )));
                }
            }
            for (key, value) in [("r", "1"), ("ht", "15")] {
                for duplicate in [key.to_string(), format!("x:{key}")] {
                    let attributes = attribute_list(count, first, key, value, &duplicate);
                    xmls.push(format!(
                        r#"<worksheet xmlns="{MAIN}" xmlns:x="urn:x"><sheetData><row{attributes}/></sheetData></worksheet>"#
                    ));
                }
            }
        }
    }
    check_against_legacy(&xmls);
    check_pins(
        &[pin(
            wrap(r#"<row r="1"><c r="A1" a1="1" s="1" a3="1" s="2"><v>1</v></c></row>"#),
            None,
            "Err XmlDeserialize(\"error while parsing attribute: position 29: duplicated attribute, previous declaration at position 16\")",
        )],
        rows_outcome,
    );
}

#[test]
fn pin_p11c_duplicate_beyond_fixed_capacity() {
    let mut xmls = Vec::new();
    for count in [17, 20] {
        for duplicate_at in [17, 20] {
            if duplicate_at > count {
                continue;
            }
            let attributes: String = (0..count)
                .map(|index| {
                    if index == duplicate_at - 1 {
                        r#" a0="2""#.to_string()
                    } else if index == 0 {
                        r#" a0="1""#.to_string()
                    } else {
                        format!(r#" a{index}="1""#)
                    }
                })
                .collect();
            xmls.push(wrap(&format!(
                r#"<row r="1"><c r="A1"{attributes}/></row>"#
            )));
            xmls.push(wrap(&format!(r#"<row r="1"{attributes}/>"#)));
        }
    }
    check_against_legacy(&xmls);
    let attributes: String = (0..16).map(|index| format!(r#" a{index}="1""#)).collect();
    check_pins(
        &[pin(
            wrap(&format!(r#"<row r="1"><c r="A1"{attributes} a3="2"/></row>"#)),
            None,
            "Err XmlDeserialize(\"error while parsing attribute: position 127: duplicated attribute, previous declaration at position 30\")",
        )],
        rows_outcome,
    );
}

#[test]
fn pin_sst_s17_duplicate_sst_attributes() {
    check_sst_pins(&[
        (format!(r#"<sst xmlns="{MAIN}" count="1" count="2"><si><t>a</t></si></sst>"#), "Err XmlDeserialize(\"error while parsing attribute: position 80: duplicated attribute, previous declaration at position 70\")"),
        (
            format!(r#"<sst xmlns="{MAIN}" xmlns:x="urn:x" uniqueCount="1" x:uniqueCount="2"><si><t>a</t></si></sst>"#),
            "Err XmlDeserialize(\"duplicate field `@uniqueCount`\")",
        ),
        (sst(r#"<si><t xml:space="preserve" xml:space="default">a</t></si>"#), "Err XmlDeserialize(\"error while parsing attribute: position 23: duplicated attribute, previous declaration at position 2\")"),
        (sst(r#"<si><t space="preserve" xml:space="default">a</t></si>"#), "Err XmlDeserialize(\"duplicate field `@xml:space`\")"),
    ]);
}

/// A workbook that uses most worksheet and shared-string features.
fn feature_workbook() -> Vec<u8> {
    use crate::cell::CellValue;
    use crate::rich_text::RichTextRun;
    let mut workbook = Workbook::new();
    let sheet = "Sheet1";
    for row in 1..=40u32 {
        workbook
            .set_cell_value(
                sheet,
                &format!("A{row}"),
                CellValue::Number(f64::from(row) * 1.5),
            )
            .unwrap();
        workbook
            .set_cell_value(
                sheet,
                &format!("B{row}"),
                CellValue::String(format!("text {row}")),
            )
            .unwrap();
        workbook
            .set_cell_value(sheet, &format!("C{row}"), CellValue::Bool(row % 2 == 0))
            .unwrap();
        workbook
            .set_cell_formula(sheet, &format!("D{row}"), &format!("A{row}*2"))
            .unwrap();
    }
    let strings = [
        " leading",
        "trailing ",
        "two  spaces",
        "line\nbreak",
        "tab\there",
        "_x0041_ literal",
        "duplicate",
        "duplicate",
        "\u{e9}t\u{e9}",
        "<&>\"'",
    ];
    for (index, text) in strings.iter().enumerate() {
        workbook
            .set_cell_value(
                sheet,
                &format!("E{}", index + 1),
                CellValue::String((*text).to_string()),
            )
            .unwrap();
    }
    workbook
        .set_cell_value(sheet, "F1", CellValue::Error("#DIV/0!".to_string()))
        .unwrap();
    workbook
        .set_cell_value(sheet, "F2", CellValue::Date(45000.25))
        .unwrap();
    let run = |text: &str, bold: bool| RichTextRun {
        text: text.to_string(),
        font: Some("Calibri".to_string()),
        size: Some(11.0),
        bold,
        italic: !bold,
        color: Some("FF0000".to_string()),
    };
    workbook
        .set_cell_rich_text(sheet, "F3", vec![run("bold ", true), run(" italic", false)])
        .unwrap();
    workbook.merge_cells(sheet, "G1", "H2").unwrap();
    workbook.set_row_height(sheet, 3, 30.5).unwrap();
    workbook.set_row_visible(sheet, 4, false).unwrap();
    workbook.set_row_outline_level(sheet, 5, 2).unwrap();
    workbook.set_panes(sheet, "B2").unwrap();
    let style = workbook
        .add_style(&crate::style::Style {
            font: Some(crate::style::FontStyle {
                bold: true,
                ..Default::default()
            }),
            ..Default::default()
        })
        .unwrap();
    workbook.set_cell_style(sheet, "A1", style).unwrap();
    workbook
        .add_comment(
            sheet,
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Note".to_string(),
            },
        )
        .unwrap();
    workbook.new_sheet("Second").unwrap();
    workbook
        .set_cell_value("Second", "A1", CellValue::String(" spaced ".to_string()))
        .unwrap();
    workbook.save_to_buffer().unwrap()
}

fn package_parts(buffer: &[u8]) -> Vec<(String, Vec<u8>)> {
    use std::io::Read as _;
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
    let mut parts = Vec::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        parts.push((entry.name().to_string(), bytes));
    }
    parts.sort();
    parts
}

/// Rows of every sheet and the saved parts, read with `reader`.
fn workbook_snapshot(buffer: &[u8], reader: ForcedReader) -> (String, Vec<(String, Vec<u8>)>) {
    let _force = force(reader);
    let options = crate::workbook::OpenOptions::new().read_mode(crate::workbook::ReadMode::Lazy);
    let workbook = Workbook::open_from_buffer_with_options(buffer, &options).unwrap();
    let mut rows = String::new();
    for name in workbook.sheet_names() {
        rows.push_str(&format!("{name}: {:?}\n", workbook.get_rows(name).unwrap()));
    }
    let saved = workbook.save_to_buffer().unwrap();
    (rows, package_parts(&saved))
}

#[test]
fn workbook_round_trip_matches_serde_readers() {
    let mut inputs = vec![("generated".to_string(), feature_workbook())];
    let fixtures =
        std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../benchmarks/node/fixtures");
    if let Ok(entries) = std::fs::read_dir(&fixtures) {
        let mut paths: Vec<_> = entries
            .filter_map(|entry| entry.ok().map(|entry| entry.path()))
            .filter(|path| {
                path.extension()
                    .is_some_and(|extension| extension == "xlsx")
            })
            .collect();
        paths.sort();
        for path in paths {
            if let Ok(bytes) = std::fs::read(&path) {
                inputs.push((path.display().to_string(), bytes));
            }
        }
    }
    for (name, buffer) in &inputs {
        let auto = workbook_snapshot(buffer, ForcedReader::Auto);
        for reader in [ForcedReader::Serde, ForcedReader::Legacy] {
            let other = workbook_snapshot(buffer, reader);
            assert_eq!(auto.0, other.0, "{name} rows with {reader:?}");
            assert_eq!(
                auto.1.len(),
                other.1.len(),
                "{name} part count with {reader:?}"
            );
            for (left, right) in auto.1.iter().zip(&other.1) {
                assert!(
                    left == right,
                    "{name} part {} differs with {reader:?}",
                    left.0
                );
            }
        }
        // Each worksheet and the shared strings read back equally on their own.
        for (part, bytes) in package_parts(buffer) {
            let Ok(xml) = std::str::from_utf8(&bytes) else {
                continue;
            };
            if part.starts_with("xl/worksheets/sheet") {
                let auto = rows_or_error(&read_sheet(xml, None, ForcedReader::Auto));
                assert_eq!(
                    auto,
                    rows_or_error(&read_sheet(xml, None, ForcedReader::Serde)),
                    "{name} {part}"
                );
                assert_eq!(
                    auto,
                    rows_or_error(&read_sheet(xml, None, ForcedReader::Legacy)),
                    "{name} {part}"
                );
            } else if part == "xl/sharedStrings.xml" {
                let auto = sst_outcome(&read_sst(xml, ForcedReader::Auto));
                assert!(
                    direct_sst(xml).is_some(),
                    "{name}: shared strings fell back"
                );
                assert_eq!(
                    auto,
                    sst_outcome(&read_sst(xml, ForcedReader::Serde)),
                    "{name}"
                );
            }
        }
    }
    println!("round-trip inputs: {}", inputs.len());
}
