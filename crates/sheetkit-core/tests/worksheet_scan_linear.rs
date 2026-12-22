//! Saving an untouched, package-backed worksheet counts its rows and cells.
//! That pass must stay linear in the part size, also when one markup
//! construct spans many decompressor reads.

use std::io::{Cursor, Read as _, Write as _};
use std::time::{Duration, Instant};

use sheetkit_core::workbook::{OpenOptions, ReadMode, Workbook};

const MIB: usize = 1024 * 1024;
const SHEET_PATH: &str = "xl/worksheets/sheet1.xml";

/// Pseudo-random text that deflate cannot shrink much, so the scanner
/// receives it in small reads.
fn incompressible_text(length: usize) -> String {
    const ALPHABET: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut state = 0x9e37_79b9_7f4a_7c15u64;
    (0..length)
        .map(|_| {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            char::from(ALPHABET[(state >> 58) as usize])
        })
        .collect()
}

/// A one-sheet package whose worksheet part is `sheet_xml`.
fn package_with_sheet(sheet_xml: &str) -> Vec<u8> {
    let base = Workbook::new().save_to_buffer().unwrap();
    let mut input = zip::ZipArchive::new(Cursor::new(base)).unwrap();
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    for index in 0..input.len() {
        let mut entry = input.by_index(index).unwrap();
        output.start_file(entry.name(), options).unwrap();
        if entry.name() == SHEET_PATH {
            output.write_all(sheet_xml.as_bytes()).unwrap();
        } else {
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).unwrap();
            output.write_all(&bytes).unwrap();
        }
    }
    output.finish().unwrap().into_inner()
}

/// A worksheet whose root element carries `note` and whose only cell holds
/// `text`.
fn sheet_with(note: &str, text: &str) -> String {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" \
         note=\"{note}\"><sheetData><row r=\"1\"><c r=\"A1\" t=\"str\"><v>{text}</v></c></row>\
         </sheetData></worksheet>"
    )
}

/// The fastest of three saves of a lazily opened workbook, each from a new
/// open because the counts are cached per workbook.
fn fastest_save(package: &[u8]) -> Duration {
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    (0..3)
        .map(|_| {
            let workbook = Workbook::open_from_buffer_with_options(package, &options).unwrap();
            let started = Instant::now();
            workbook.save_to_buffer().unwrap();
            started.elapsed()
        })
        .min()
        .unwrap()
}

#[test]
fn saving_a_sheet_with_a_long_attribute_costs_about_as_much_as_long_text() {
    let long = incompressible_text(8 * MIB);
    let text = fastest_save(&package_with_sheet(&sheet_with("", &long)));
    let attribute = fastest_save(&package_with_sheet(&sheet_with(&long, "")));
    // Text never spans reads, so a part of the same size with the same bytes
    // as cell text is the linear baseline on any machine. Rescanning the
    // attribute after every read costs far more than this bound.
    assert!(
        attribute < text * 8,
        "8 MiB of text: {text:?}, 8 MiB attribute: {attribute:?}"
    );
}

#[test]
fn a_sheet_with_a_long_attribute_is_saved_unchanged() {
    let sheet = sheet_with(&incompressible_text(8 * MIB), "");
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let workbook =
        Workbook::open_from_buffer_with_options(&package_with_sheet(&sheet), &options).unwrap();
    let saved = workbook.save_to_buffer().unwrap();

    let mut archive = zip::ZipArchive::new(Cursor::new(saved)).unwrap();
    let mut written = String::new();
    archive
        .by_name(SHEET_PATH)
        .unwrap()
        .read_to_string(&mut written)
        .unwrap();
    assert!(written == sheet, "the untouched worksheet part changed");
}
