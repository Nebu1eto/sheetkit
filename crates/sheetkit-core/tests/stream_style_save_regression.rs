//! Regressions for style IDs written through a stream writer: they may be
//! registered after the writer is applied, and every save refuses a style
//! ID that is still missing without touching its destination.

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::stream::StreamRowOptions;
use sheetkit_core::style::{FontStyle, Style};
use sheetkit_core::workbook::Workbook;

/// Number of cell formats in a new workbook's stylesheet.
fn registered_styles(workbook: &mut Workbook) -> u32 {
    // Adding a style that already exists returns its ID, so the next new
    // style is the first unregistered ID.
    let probe = Style {
        font: Some(FontStyle {
            size: Some(31.0),
            ..FontStyle::default()
        }),
        ..Style::default()
    };
    workbook.add_style(&probe).unwrap()
}

fn numbered_style(index: u32) -> Style {
    Style {
        font: Some(FontStyle {
            size: Some(8.0 + f64::from(index)),
            bold: true,
            ..FontStyle::default()
        }),
        ..Style::default()
    }
}

/// Register styles until `id` exists.
fn register_through(workbook: &mut Workbook, id: u32) {
    let mut index = 0;
    loop {
        let added = workbook.add_style(&numbered_style(index)).unwrap();
        if added >= id {
            assert_eq!(added, id);
            return;
        }
        index += 1;
    }
}

/// A workbook with one streamed sheet that uses `cell`, `row`, and
/// `col` as its cell, row, and column style IDs.
fn streamed_workbook(cell: u32, row: u32, col: u32) -> Workbook {
    let mut workbook = Workbook::new();
    let mut writer = workbook.new_stream_writer("Streamed").unwrap();
    writer.set_col_style(3, col).unwrap();
    writer
        .write_row_with_style(1, &[CellValue::from("cell")], cell)
        .unwrap();
    writer
        .write_row_with_options(
            2,
            &[CellValue::from("row")],
            &StreamRowOptions {
                style_id: Some(row),
                ..StreamRowOptions::default()
            },
        )
        .unwrap();
    workbook.apply_stream_writer(writer).unwrap();
    workbook
}

fn assert_style_not_found(result: sheetkit_core::error::Result<impl Sized>, expected: u32) {
    match result {
        Err(Error::StyleNotFound { id }) => assert_eq!(id, expected),
        Err(other) => panic!("expected StyleNotFound {{ id: {expected} }}, got {other}"),
        Ok(_) => panic!("expected StyleNotFound {{ id: {expected} }}, the save succeeded"),
    }
}

#[test]
fn styles_registered_after_streaming_are_saved() {
    let mut base = Workbook::new();
    let first_free = registered_styles(&mut base);
    let (cell, row, col) = (first_free + 1, first_free + 2, first_free + 3);
    let mut workbook = streamed_workbook(cell, row, col);
    register_through(&mut workbook, col);

    let saved = workbook.save_to_buffer().unwrap();
    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        reopened.get_cell_value("Streamed", "A1").unwrap(),
        CellValue::String("cell".to_string())
    );
    assert_eq!(
        reopened.get_cell_style("Streamed", "A1").unwrap(),
        Some(cell)
    );
    assert_eq!(reopened.get_row_style("Streamed", 2).unwrap(), row);
    assert_eq!(reopened.get_col_style("Streamed", "C").unwrap(), col);
}

#[test]
fn every_save_refuses_a_missing_streamed_style() {
    let mut base = Workbook::new();
    let first_free = registered_styles(&mut base);
    // Each kind of reference is the only missing one in turn.
    for (cell, row, col) in [
        (first_free + 5, 0, 0),
        (0, first_free + 5, 0),
        (0, 0, first_free + 5),
    ] {
        let expected = first_free + 5;
        let mut workbook = streamed_workbook(cell, row, col);
        assert_style_not_found(workbook.save_to_buffer(), expected);

        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("existing.xlsx");
        let original = Workbook::new().save_to_buffer().unwrap();
        std::fs::write(&path, &original).unwrap();
        assert_style_not_found(workbook.save(&path), expected);
        assert_eq!(std::fs::read(&path).unwrap(), original);

        #[cfg(feature = "encryption")]
        {
            assert_style_not_found(workbook.save_with_password(&path, "secret"), expected);
            assert_eq!(std::fs::read(&path).unwrap(), original);
        }
        // No temporary file was left next to the destination.
        let entries: Vec<_> = std::fs::read_dir(directory.path())
            .unwrap()
            .map(|entry| entry.unwrap().file_name())
            .collect();
        assert_eq!(entries, vec![std::ffi::OsString::from("existing.xlsx")]);

        // The workbook stays usable: register the style and save again.
        register_through(&mut workbook, expected);
        workbook.save(&path).unwrap();
        let reopened = Workbook::open(&path).unwrap();
        assert_eq!(
            reopened.get_cell_value("Streamed", "A2").unwrap(),
            CellValue::String("row".to_string())
        );
    }
}

#[test]
fn copied_streamed_sheets_keep_their_style_check() {
    let mut base = Workbook::new();
    let missing = registered_styles(&mut base) + 2;
    let mut workbook = streamed_workbook(missing, 0, 0);
    workbook.copy_sheet("Streamed", "Copy").unwrap();
    workbook.delete_sheet("Streamed").unwrap();
    assert_style_not_found(workbook.save_to_buffer(), missing);
    register_through(&mut workbook, missing);
    workbook.save_to_buffer().unwrap();
}
