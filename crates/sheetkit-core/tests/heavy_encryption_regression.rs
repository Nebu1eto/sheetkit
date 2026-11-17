#![cfg(feature = "encryption")]
//! An encrypted workbook above 4 GiB saves and reopens under Trusted.

#[path = "support/heavy.rs"]
mod heavy;

use std::path::Path;

use sheetkit_core::cell::CellValue;
use sheetkit_core::trust::Trust;
use sheetkit_core::workbook::{OpenOptions, Workbook};

const ROWS: u32 = 200_000;
const CHARS_PER_ROW: usize = 30_000;
const SEED: u64 = 0x0123_4567_89ab_cdef;
const PASSWORD: &str = "heavy encrypted round trip";
const GIB: u64 = 1024 * 1024 * 1024;

/// The 89 printable ASCII characters other than space and `<>&"'`, so the
/// text needs no escaping.
fn alphabet() -> Vec<char> {
    (0x21u8..=0x7e)
        .filter(|byte| !b"<>&\"'".contains(byte))
        .map(char::from)
        .collect()
}

/// Replaces `text` with the next row's characters drawn by xorshift64.
fn next_row_text(state: &mut u64, alphabet: &[char], text: &mut String) {
    text.clear();
    for _ in 0..CHARS_PER_ROW {
        *state ^= *state << 13;
        *state ^= *state >> 7;
        *state ^= *state << 17;
        text.push(alphabet[(*state % alphabet.len() as u64) as usize]);
    }
}

/// Moves `file` into `directory`, copying when a rename cannot cross
/// volumes.
fn keep(file: &Path, directory: &Path) -> std::path::PathBuf {
    std::fs::create_dir_all(directory).unwrap();
    let kept = directory.join(file.file_name().unwrap());
    if std::fs::rename(file, &kept).is_err() {
        std::fs::copy(file, &kept).unwrap();
        std::fs::remove_file(file).unwrap();
    }
    kept
}

#[test]
#[ignore = "heavy: set SHEETKIT_HEAVY_TESTS=1 and run pnpm test:heavy:rust"]
fn heavy_trusted_encrypted_round_trip_above_4_gib() {
    heavy::require_heavy();
    let alphabet = alphabet();
    assert_eq!(alphabet.len(), 89);
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("heavy-encrypted.xlsx");

    {
        let mut workbook = Workbook::new();
        let mut writer = workbook.new_stream_writer("Data").unwrap();
        let mut state = SEED;
        let mut text = String::with_capacity(CHARS_PER_ROW);
        for row in 1..=ROWS {
            next_row_text(&mut state, &alphabet, &mut text);
            writer
                .write_row(row, &[CellValue::String(text.clone())])
                .unwrap();
        }
        workbook.apply_stream_writer(writer).unwrap();
        workbook.save_with_password(&path, PASSWORD).unwrap();
    }

    let file_len = std::fs::metadata(&path).unwrap().len();
    assert!(file_len > 4 * GIB, "file length {file_len}");
    {
        let compound = cfb::open(&path).unwrap();
        assert_eq!(compound.version(), cfb::Version::V4);
        let package_len = compound.entry("/EncryptedPackage").unwrap().len();
        assert!(
            package_len > 4 * GIB,
            "EncryptedPackage length {package_len}"
        );
    }

    {
        let workbook = Workbook::open_with_password_with_options(
            &path,
            PASSWORD,
            &OpenOptions::new().trust(Trust::Trusted),
        )
        .unwrap();
        let mut reader = workbook.open_sheet_reader("Data").unwrap();
        let mut state = SEED;
        let mut expected = String::with_capacity(CHARS_PER_ROW);
        let mut next_row = 1u32;
        loop {
            let batch = reader.next_batch(256).unwrap();
            if batch.is_empty() {
                break;
            }
            for row in batch {
                assert_eq!(row.row_number, next_row);
                next_row_text(&mut state, &alphabet, &mut expected);
                assert_eq!(row.cells.len(), 1, "row {next_row}");
                assert_eq!(row.cells[0].0, 1, "row {next_row}");
                assert_eq!(
                    row.cells[0].1,
                    CellValue::String(expected.clone()),
                    "row {next_row}"
                );
                next_row += 1;
            }
        }
        assert_eq!(next_row, ROWS + 1);
    }

    let error = Workbook::open_with_password(&path, PASSWORD)
        .err()
        .expect("an untrusted open must refuse a file above its input limit");
    assert!(
        error.to_string().contains("open it as trusted"),
        "unexpected error: {error}"
    );

    if let Some(directory) = std::env::var_os("SHEETKIT_HEAVY_KEEP_DIR") {
        let kept = keep(&path, Path::new(&directory));
        println!(
            "kept encrypted workbook: {} (password: {PASSWORD})",
            kept.display()
        );
    }
}
