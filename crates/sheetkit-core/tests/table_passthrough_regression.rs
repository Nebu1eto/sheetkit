//! An untouched table part keeps its bytes, also where the typed model has no
//! fields for its content.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use support::package::{part_text, with_part};

const TABLE: &str = "xl/tables/table1.xml";

#[test]
fn eager_open_round_trips_untouched_table_bytes() {
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", CellValue::String("Value".into()))
        .unwrap();
    workbook
        .add_table(
            "Sheet1",
            &TableConfig {
                name: "Data".to_string(),
                display_name: "Data".to_string(),
                range: "A1:A5".to_string(),
                columns: vec![TableColumn {
                    name: "Value".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                }],
                ..Default::default()
            },
        )
        .unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let original = part_text(&base, TABLE);

    // Add features the typed model does not represent.
    let close = original.rfind("</table>").unwrap();
    let extended = format!(
        "{}<sortState ref=\"A2:A5\"><sortCondition ref=\"A2:A5\"/></sortState><extLst><ext uri=\"{{00000000-0000-0000-0000-000000000001}}\"><custom/></ext></extLst>{}",
        &original[..close],
        &original[close..]
    );
    let input = with_part(&base, TABLE, extended.as_str());

    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let opened = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
    assert_eq!(opened.get_tables("Sheet1").unwrap().len(), 1);
    let saved = opened.save_to_buffer().unwrap();
    assert_eq!(part_text(&saved, TABLE), extended);
}
