//! Large trusted workbooks: a full-height sheet and a part above 4 GiB.
//! Ignored by default; run with SHEETKIT_HEAVY_TESTS=1 (see
//! docs/contributing.md). Inputs are generated in the system temporary
//! directory.

use std::io::Read;

use sheetkit_core::cell::CellValue;
use sheetkit_core::workbook::{OpenOptions, Workbook};
use sheetkit_core::Trust;

#[path = "support/heavy.rs"]
mod heavy;

const ROWS: u32 = 1_048_576;
const COLUMNS: usize = 8;
const SHEET: &str = "Data";
const SHEET_PATH: &str = "xl/worksheets/sheet2.xml";

fn trusted() -> OpenOptions {
    OpenOptions::new().trust(Trust::Trusted)
}

/// Rows with cells in `workbook`'s `SHEET`, counted with the streaming
/// reader, and the cells of the last row.
fn streamed_rows(workbook: &Workbook) -> (u64, usize) {
    let mut reader = workbook.open_sheet_reader_owned(SHEET).unwrap();
    let mut rows = 0u64;
    let mut last = 0;
    while reader.has_more() {
        for row in reader.next_batch(10_000).unwrap() {
            rows += 1;
            last = row.cells.len();
        }
    }
    (rows, last)
}

#[test]
#[ignore = "heavy: set SHEETKIT_HEAVY_TESTS=1 and run pnpm test:heavy:rust"]
fn heavy_trusted_full_sheet_round_trip() {
    heavy::require_heavy();
    let directory = tempfile::tempdir().unwrap();
    let first = directory.path().join("first.xlsx");
    let second = directory.path().join("second.xlsx");

    let mut workbook = Workbook::new();
    let mut writer = workbook.new_stream_writer(SHEET).unwrap();
    for row in 1..=ROWS {
        let values: Vec<CellValue> = (1..=COLUMNS)
            .map(|column| CellValue::String(format!("r{row}c{column}")))
            .collect();
        writer.write_row(row, &values).unwrap();
    }
    workbook.apply_stream_writer(writer).unwrap();
    workbook.save(&first).unwrap();

    let reopened = Workbook::open_with_options(&first, &trusted()).unwrap();
    let rows = reopened.get_rows(SHEET).unwrap();
    assert_eq!(rows.len(), ROWS as usize);
    assert!(rows.iter().all(|(_, cells)| cells.len() == COLUMNS));
    assert_eq!(
        rows[ROWS as usize - 1].1[COLUMNS - 1].1,
        CellValue::String(format!("r{ROWS}c{COLUMNS}"))
    );
    drop(rows);
    reopened.save(&second).unwrap();
    drop(reopened);

    let again = Workbook::open_with_options(&second, &trusted()).unwrap();
    assert_eq!(streamed_rows(&again), (u64::from(ROWS), COLUMNS));

    let error = match Workbook::open(&second) {
        Err(error) => error,
        Ok(untrusted) => untrusted.get_rows(SHEET).unwrap_err(),
    };
    let metadata = error.resource_metadata().unwrap();
    assert!(metadata.suggests_trust(), "{error}");
}

/// Whether the central directory record of `name` in `zip` carries a ZIP64
/// extended-information field.
fn central_record_has_zip64(zip: &[u8], name: &str) -> bool {
    let field = |offset: usize| usize::from(u16::from_le_bytes([zip[offset], zip[offset + 1]]));
    let central = zip
        .windows(4)
        .enumerate()
        .filter(|(_, window)| *window == [0x50, 0x4b, 0x01, 0x02])
        .map(|(offset, _)| offset)
        .find(|offset| &zip[offset + 46..offset + 46 + field(offset + 28)] == name.as_bytes())
        .unwrap();
    let start = central + 46 + field(central + 28);
    let extra = &zip[start..start + field(central + 30)];
    let mut offset = 0;
    while offset + 4 <= extra.len() {
        if u16::from_le_bytes([extra[offset], extra[offset + 1]]) == 0x0001 {
            return true;
        }
        offset += 4 + usize::from(u16::from_le_bytes([extra[offset + 2], extra[offset + 3]]));
    }
    false
}

#[test]
#[ignore = "heavy: set SHEETKIT_HEAVY_TESTS=1 and run pnpm test:heavy:rust"]
fn heavy_trusted_part_above_4_gib_uses_zip64() {
    heavy::require_heavy();
    const LARGE_ROWS: u32 = 200_000;
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("large.xlsx");

    let mut workbook = Workbook::new();
    let mut writer = workbook.new_stream_writer(SHEET).unwrap();
    let text = CellValue::String("x".repeat(25_000));
    for row in 1..=LARGE_ROWS {
        writer.write_row(row, std::slice::from_ref(&text)).unwrap();
    }
    workbook.apply_stream_writer(writer).unwrap();
    workbook.save(&path).unwrap();
    drop(workbook);

    let mut bytes = Vec::new();
    std::fs::File::open(&path)
        .unwrap()
        .read_to_end(&mut bytes)
        .unwrap();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(&bytes[..])).unwrap();
    let size = archive.by_name(SHEET_PATH).unwrap().size();
    assert!(size > u64::from(u32::MAX), "{size}");
    assert!(central_record_has_zip64(&bytes, SHEET_PATH));
    drop(bytes);

    let reopened = Workbook::open_with_options(&path, &trusted()).unwrap();
    assert_eq!(streamed_rows(&reopened), (u64::from(LARGE_ROWS), 1));
}
