//! A `controls` element without the usual markup compatibility wrapper.

mod support;

use sheetkit_core::control::FormControlConfig;
use sheetkit_core::workbook::Workbook;
use support::package::{assert_package_consistent, part_text, replaced_once};

const SHEET: &str = "xl/worksheets/sheet1.xml";

#[test]
fn unwrapped_controls_keep_their_properties() {
    let mut workbook = Workbook::new();
    workbook
        .add_form_control("Sheet1", FormControlConfig::button("B2", "Run"))
        .unwrap();
    let bytes = workbook.save_to_buffer().unwrap();
    let plain = "<control shapeId=\"1025\" r:id=\"rId1\" name=\"Button 1\"/>";
    let with_properties = plain.replace("/>", "><controlPr macro=\"[0]!Run\"/></control>");
    let alternative = format!("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" Requires=\"x14\">{with_properties}</mc:Choice></mc:AlternateContent>");
    for entry in [with_properties.clone(), alternative] {
        let input = replaced_once(&bytes, SHEET, plain, &entry);
        let mut workbook = Workbook::open_from_buffer(&input).unwrap();
        workbook.set_cell_value("Sheet1", "A1", 1.0).unwrap();
        let saved = workbook.save_to_buffer().unwrap();
        assert!(part_text(&saved, SHEET).contains(&with_properties));

        workbook
            .add_form_control("Sheet1", FormControlConfig::button("D2", "Stop"))
            .unwrap();
        let saved = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&saved);
        let sheet = part_text(&saved, SHEET);
        assert!(sheet.contains(&with_properties), "{sheet}");
        assert_eq!(sheet.matches("<control ").count(), 2, "{sheet}");
        assert_eq!(sheet.matches("<controls").count(), 1, "{sheet}");
    }
}
