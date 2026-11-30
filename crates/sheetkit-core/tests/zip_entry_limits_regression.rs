//! Regression tests for ZIP entry bounds: ZIP64 sentinel handling, declared
//! sizes, data ranges, aliased entries and central-directory size.

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::workbook::{OpenOptions, ReadMode, Workbook};
use std::io::{Cursor, Read, Write};
use zip::write::SimpleFileOptions;

const SHEET_PATH: &str = "xl/worksheets/sheet1.xml";

/// Bitwise CRC-32 (IEEE), enough for the small payloads built here.
fn crc32(data: &[u8]) -> u32 {
    let mut crc = u32::MAX;
    for byte in data {
        crc ^= u32::from(*byte);
        for _ in 0..8 {
            crc = (crc >> 1) ^ (0xedb8_8320 & 0_u32.wrapping_sub(crc & 1));
        }
    }
    !crc
}

/// Hand-built ZIP archive with explicit local and central records.
#[derive(Default)]
struct RawZip {
    body: Vec<u8>,
    central: Vec<u8>,
    entries: u16,
}

/// Fields of one central-directory record.
struct Central<'a> {
    name: &'a str,
    method: u16,
    crc: u32,
    compressed: u32,
    uncompressed: u32,
    offset: u32,
    extra: &'a [u8],
    comment: &'a [u8],
}

impl RawZip {
    /// Write a local header and payload; return the header offset.
    fn local(
        &mut self,
        name: &str,
        method: u16,
        crc: u32,
        payload: &[u8],
        uncompressed: u32,
    ) -> u32 {
        let offset = self.body.len() as u32;
        self.body.extend_from_slice(&0x04034b50_u32.to_le_bytes());
        self.body.extend_from_slice(&20_u16.to_le_bytes());
        self.body.extend_from_slice(&0_u16.to_le_bytes());
        self.body.extend_from_slice(&method.to_le_bytes());
        self.body.extend_from_slice(&[0, 0, 0x21, 0]);
        self.body.extend_from_slice(&crc.to_le_bytes());
        self.body
            .extend_from_slice(&(payload.len() as u32).to_le_bytes());
        self.body.extend_from_slice(&uncompressed.to_le_bytes());
        self.body
            .extend_from_slice(&(name.len() as u16).to_le_bytes());
        self.body.extend_from_slice(&0_u16.to_le_bytes());
        self.body.extend_from_slice(name.as_bytes());
        self.body.extend_from_slice(payload);
        offset
    }

    fn central(&mut self, entry: Central<'_>) {
        let out = &mut self.central;
        out.extend_from_slice(&0x02014b50_u32.to_le_bytes());
        out.extend_from_slice(&20_u16.to_le_bytes());
        out.extend_from_slice(&20_u16.to_le_bytes());
        out.extend_from_slice(&0_u16.to_le_bytes());
        out.extend_from_slice(&entry.method.to_le_bytes());
        out.extend_from_slice(&[0, 0, 0x21, 0]);
        out.extend_from_slice(&entry.crc.to_le_bytes());
        out.extend_from_slice(&entry.compressed.to_le_bytes());
        out.extend_from_slice(&entry.uncompressed.to_le_bytes());
        out.extend_from_slice(&(entry.name.len() as u16).to_le_bytes());
        out.extend_from_slice(&(entry.extra.len() as u16).to_le_bytes());
        out.extend_from_slice(&(entry.comment.len() as u16).to_le_bytes());
        out.extend_from_slice(&[0; 8]);
        out.extend_from_slice(&entry.offset.to_le_bytes());
        out.extend_from_slice(entry.name.as_bytes());
        out.extend_from_slice(entry.extra);
        out.extend_from_slice(entry.comment);
        self.entries += 1;
    }

    /// Add a stored entry with matching local and central records.
    fn stored(&mut self, name: &str, data: &[u8]) {
        let crc = crc32(data);
        let offset = self.local(name, 0, crc, data, data.len() as u32);
        self.central(Central {
            name,
            method: 0,
            crc,
            compressed: data.len() as u32,
            uncompressed: data.len() as u32,
            offset,
            extra: &[],
            comment: &[],
        });
    }

    fn finish(mut self) -> Vec<u8> {
        let directory_start = self.body.len() as u32;
        self.body.extend_from_slice(&self.central);
        self.body.extend_from_slice(&0x06054b50_u32.to_le_bytes());
        self.body.extend_from_slice(&[0, 0, 0, 0]);
        self.body.extend_from_slice(&self.entries.to_le_bytes());
        self.body.extend_from_slice(&self.entries.to_le_bytes());
        self.body
            .extend_from_slice(&(self.central.len() as u32).to_le_bytes());
        self.body.extend_from_slice(&directory_start.to_le_bytes());
        self.body.extend_from_slice(&[0, 0]);
        self.body
    }
}

/// Decompressed entries of a SheetKit-written workbook whose A1 holds text.
fn base_entries() -> Vec<(String, Vec<u8>)> {
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", CellValue::String("visible".to_string()))
        .unwrap();
    let data = workbook.save_to_buffer().unwrap();
    let mut archive = zip::ZipArchive::new(Cursor::new(data)).unwrap();
    (0..archive.len())
        .map(|index| {
            let mut entry = archive.by_index(index).unwrap();
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).unwrap();
            (entry.name().to_string(), bytes)
        })
        .collect()
}

/// Rebuild the base workbook with stored entries, skipping the worksheet,
/// so a test can add its own worksheet records.
fn package_without_sheet() -> RawZip {
    let mut zip = RawZip::default();
    for (name, bytes) in base_entries() {
        if name != SHEET_PATH {
            zip.stored(&name, &bytes);
        }
    }
    zip
}

fn sheet_xml(text: &str, padding: usize) -> Vec<u8> {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\
         <sheetData>{}<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>{text}</t></is></c></row>\
         </sheetData></worksheet>",
        " ".repeat(padding)
    )
    .into_bytes()
}

/// Raw deflate stream for \`data\`, produced by the vendored writer.
fn deflate(data: &[u8]) -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    writer.start_file("data", options).unwrap();
    writer.write_all(data).unwrap();
    let archive = writer.finish().unwrap().into_inner();
    let mut archive = zip::ZipArchive::new(Cursor::new(archive)).unwrap();
    let mut raw = Vec::new();
    archive
        .by_index_raw(0)
        .unwrap()
        .read_to_end(&mut raw)
        .unwrap();
    raw
}

fn first_cell(workbook: &Workbook) -> CellValue {
    workbook.get_cell_value("Sheet1", "A1").unwrap()
}

fn open_error(result: Result<Workbook, Error>) -> Error {
    match result {
        Ok(_) => panic!("expected workbook open to fail"),
        Err(error) => error,
    }
}

#[test]
fn rebuilt_stored_package_opens_in_every_mode() {
    let mut zip = package_without_sheet();
    zip.stored(SHEET_PATH, &sheet_xml("visible", 0));
    let data = zip.finish();
    for mode in [ReadMode::Eager, ReadMode::Lazy, ReadMode::Stream] {
        let options = OpenOptions::new().read_mode(mode);
        let workbook = Workbook::open_from_buffer_with_options(&data, &options).unwrap();
        assert_eq!(
            first_cell(&workbook),
            CellValue::String("visible".to_string())
        );
    }
}

#[test]
fn zip64_extra_without_sentinels_does_not_redirect_a_worksheet() {
    let shown = sheet_xml("shown to every reader", 0);
    let hidden = sheet_xml("hidden payload", 0);
    let mut zip = package_without_sheet();
    let crc = crc32(&shown);
    let shown_offset = zip.local(SHEET_PATH, 0, crc, &shown, shown.len() as u32);
    let hidden_offset = zip.local(SHEET_PATH, 0, crc, &hidden, hidden.len() as u32);
    let mut extra = vec![1, 0, 24, 0];
    extra.extend_from_slice(&(hidden.len() as u64).to_le_bytes());
    extra.extend_from_slice(&(hidden.len() as u64).to_le_bytes());
    extra.extend_from_slice(&u64::from(hidden_offset).to_le_bytes());
    zip.central(Central {
        name: SHEET_PATH,
        method: 0,
        crc,
        compressed: shown.len() as u32,
        uncompressed: shown.len() as u32,
        offset: shown_offset,
        extra: &extra,
        comment: &[],
    });
    let data = zip.finish();
    for mode in [ReadMode::Eager, ReadMode::Lazy] {
        let options = OpenOptions::new().read_mode(mode);
        let workbook = Workbook::open_from_buffer_with_options(&data, &options).unwrap();
        assert_eq!(
            first_cell(&workbook),
            CellValue::String("shown to every reader".to_string())
        );
    }
}

#[test]
fn compressed_size_past_the_central_directory_is_rejected() {
    let sheet = sheet_xml("ok", 4096);
    let compressed = deflate(&sheet);
    let mut zip = package_without_sheet();
    let crc = crc32(&sheet);
    let offset = zip.local(SHEET_PATH, 8, crc, &compressed, sheet.len() as u32);
    zip.central(Central {
        name: SHEET_PATH,
        method: 8,
        crc,
        compressed: 0x7fff_ffff,
        uncompressed: sheet.len() as u32,
        offset,
        extra: &[],
        comment: &[],
    });
    let error = open_error(Workbook::open_from_buffer(&zip.finish()));
    assert!(matches!(error, Error::Zip(_)), "got {error}");
}

#[test]
fn understated_declared_size_stops_every_read_mode_at_the_declared_size() {
    let sheet = sheet_xml("ok", 2 * 1024 * 1024);
    let compressed = deflate(&sheet);
    let mut zip = package_without_sheet();
    let crc = crc32(&sheet);
    let offset = zip.local(SHEET_PATH, 8, crc, &compressed, 400);
    zip.central(Central {
        name: SHEET_PATH,
        method: 8,
        crc,
        compressed: compressed.len() as u32,
        uncompressed: 400,
        offset,
        extra: &[],
        comment: &[],
    });
    let data = zip.finish();
    for mode in [ReadMode::Eager, ReadMode::Lazy, ReadMode::Stream] {
        // Before the fix, only this XML limit stopped the read.
        let options = OpenOptions::new()
            .read_mode(mode)
            .max_xml_part_bytes(1024 * 1024);
        let error = match Workbook::open_from_buffer_with_options(&data, &options) {
            Ok(workbook) => workbook.get_rows("Sheet1").unwrap_err(),
            Err(error) => error,
        };
        assert!(
            matches!(&error, Error::Zip(message) if message.contains("declared size")),
            "{mode:?}: {error}"
        );
    }
}

/// Central entries that alias one local header carry names the local
/// header does not, so the header consistency check rejects them first.
#[test]
fn aliased_central_entries_are_rejected() {
    let mut zip = package_without_sheet();
    zip.stored(SHEET_PATH, &sheet_xml("visible", 0));
    let blob = vec![0_u8; 64 * 1024];
    let crc = crc32(&blob);
    let offset = zip.local("xl/media/blob0.bin", 0, crc, &blob, blob.len() as u32);
    for index in 0..3 {
        zip.central(Central {
            name: &format!("xl/media/blob{index}.bin"),
            method: 0,
            crc,
            compressed: blob.len() as u32,
            uncompressed: blob.len() as u32,
            offset,
            extra: &[],
            comment: &[],
        });
    }
    let data = zip.finish();
    for mode in [ReadMode::Eager, ReadMode::Lazy] {
        let options = OpenOptions::new().read_mode(mode);
        let error = open_error(Workbook::open_from_buffer_with_options(&data, &options));
        assert!(
            matches!(&error, Error::Zip(message) if message.contains("Local file header does not match")),
            "{mode:?}: {error}"
        );
    }
}

/// Two entries with consistent headers, the second stored inside the first
/// one's data, reach the overlap check.
#[test]
fn nested_entries_with_overlapping_data_are_rejected() {
    const OUTER: &str = "xl/media/blob0.bin";
    const INNER: &str = "xl/media/blob1.bin";
    let blob = vec![0_u8; 64 * 1024];
    let blob_crc = crc32(&blob);
    let mut nested = RawZip::default();
    nested.local(INNER, 0, blob_crc, &blob, blob.len() as u32);
    let outer = nested.body;
    let outer_crc = crc32(&outer);

    let mut zip = package_without_sheet();
    zip.stored(SHEET_PATH, &sheet_xml("visible", 0));
    let outer_offset = zip.local(OUTER, 0, outer_crc, &outer, outer.len() as u32);
    let inner_offset = outer_offset + 30 + OUTER.len() as u32;
    for (name, crc, size, offset) in [
        (OUTER, outer_crc, outer.len(), outer_offset),
        (INNER, blob_crc, blob.len(), inner_offset),
    ] {
        zip.central(Central {
            name,
            method: 0,
            crc,
            compressed: size as u32,
            uncompressed: size as u32,
            offset,
            extra: &[],
            comment: &[],
        });
    }
    let data = zip.finish();
    for mode in [ReadMode::Eager, ReadMode::Lazy] {
        let options = OpenOptions::new().read_mode(mode);
        let error = open_error(Workbook::open_from_buffer_with_options(&data, &options));
        assert!(
            matches!(&error, Error::Zip(message) if message.contains("overlap")),
            "{mode:?}: {error}"
        );
    }
}

/// GHSA-m665-v7pm-7grj: a worksheet whose local header names another part
/// would be read as a different part by tools that trust local headers.
#[test]
fn worksheet_whose_local_name_differs_from_the_central_name_is_rejected() {
    let mut zip = package_without_sheet();
    let sheet = sheet_xml("visible", 0);
    let crc = crc32(&sheet);
    let offset = zip.local(
        "xl/worksheets/hidden.xml",
        0,
        crc,
        &sheet,
        sheet.len() as u32,
    );
    zip.central(Central {
        name: SHEET_PATH,
        method: 0,
        crc,
        compressed: sheet.len() as u32,
        uncompressed: sheet.len() as u32,
        offset,
        extra: &[],
        comment: &[],
    });
    let data = zip.finish();
    for mode in [ReadMode::Eager, ReadMode::Lazy, ReadMode::Stream] {
        let options = OpenOptions::new().read_mode(mode);
        let error = open_error(Workbook::open_from_buffer_with_options(&data, &options));
        assert!(
            matches!(&error, Error::Zip(message) if message.contains("Local file header does not match")),
            "{mode:?}: {error}"
        );
    }
}

#[test]
fn central_directory_size_is_bounded_by_the_entry_limit() {
    let mut zip = package_without_sheet();
    zip.stored(SHEET_PATH, &sheet_xml("visible", 0));
    let comment = vec![b'c'; 30_000];
    for index in 0..3 {
        let name = format!("customXml/item{index}.bin");
        let crc = crc32(b"");
        let offset = zip.local(&name, 0, crc, b"", 0);
        zip.central(Central {
            name: &name,
            method: 0,
            crc,
            compressed: 0,
            uncompressed: 0,
            offset,
            extra: &[],
            comment: &comment,
        });
    }
    let entries = usize::from(zip.entries);
    let data = zip.finish();
    Workbook::open_from_buffer(&data).expect("default entry limit allows 4 MiB of metadata");
    // About 90 KB of comments exceeds 1 KiB for each of the allowed entries.
    let options = OpenOptions::new().max_zip_entries(entries);
    let error = open_error(Workbook::open_from_buffer_with_options(&data, &options));
    assert!(matches!(error, Error::Zip(_)), "got {error}");
}
