//! Local and central header consistency (GHSA-m665-v7pm-7grj).

use std::io::{Cursor, Read, Write};

use zip::read::Config;
use zip::result::ZipError;
use zip::write::{FileOptionExtension, FileOptions, FullFileOptions, SimpleFileOptions};
use zip::{CompressionMethod, ZipArchive, ZipWriter};

const NAME: &str = "doc_report.pdf";
const HIDDEN: &str = "cron_worker.sh";
const PAYLOAD: &[u8] = b"payload payload payload payload";
const LOCAL_FLAGS: usize = 6;
const LOCAL_METHOD: usize = 8;
const LOCAL_CRC: usize = 14;
const LOCAL_COMPRESSED_SIZE: usize = 18;
const LOCAL_UNCOMPRESSED_SIZE: usize = 22;
const LOCAL_NAME: usize = 30;
const CENTRAL_NAME: usize = 46;
const UNICODE_PATH: u16 = 0x7075;
const PLACEHOLDER: u16 = 0xcafe;

fn strict() -> Config {
    Config {
        enforce_header_consistency: true,
        ..Config::default()
    }
}

fn open_strict(bytes: Vec<u8>) -> Result<ZipArchive<Cursor<Vec<u8>>>, ZipError> {
    ZipArchive::with_config(strict(), Cursor::new(bytes))
}

fn single_entry<T: FileOptionExtension>(options: FileOptions<'_, T>) -> Vec<u8> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    writer.start_file(NAME, options).unwrap();
    writer.write_all(PAYLOAD).unwrap();
    writer.finish().unwrap().into_inner()
}

fn stored() -> Vec<u8> {
    single_entry(SimpleFileOptions::default().compression_method(CompressionMethod::Stored))
}

fn central_header(bytes: &[u8]) -> usize {
    bytes
        .windows(4)
        .position(|window| window == b"PK\x01\x02")
        .unwrap()
}

fn read_all(archive: &mut ZipArchive<Cursor<Vec<u8>>>) -> Vec<(String, Vec<u8>)> {
    (0..archive.len())
        .map(|index| {
            let mut entry = archive.by_index(index).unwrap();
            let mut data = Vec::new();
            entry.read_to_end(&mut data).unwrap();
            (entry.name().to_string(), data)
        })
        .collect()
}

fn assert_mismatch(bytes: Vec<u8>) {
    let error = open_strict(bytes).unwrap_err();
    assert!(
        matches!(error, ZipError::InvalidArchive(message) if message.contains("Local file header")),
        "unexpected error: {error:?}"
    );
}

/// Unicode Path extra field naming `name` for an entry whose header name
/// is `NAME` (APPNOTE 4.6.9).
fn unicode_path(name: &str) -> Box<[u8]> {
    let mut data = vec![1];
    data.extend_from_slice(&crc32fast::hash(NAME.as_bytes()).to_le_bytes());
    data.extend_from_slice(name.as_bytes());
    data.into_boxed_slice()
}

/// Entry `NAME` whose Unicode Path field names `HIDDEN`, in both headers or
/// only in the central one. The writer checks Unicode Path CRCs against an
/// empty name, so a same-length placeholder field is patched after writing.
fn with_unicode_path(central_only: bool) -> Vec<u8> {
    let payload = unicode_path(HIDDEN);
    let mut options = FullFileOptions::default();
    options
        .add_extra_data(
            PLACEHOLDER,
            vec![0; payload.len()].into_boxed_slice(),
            central_only,
        )
        .unwrap();
    let mut bytes = single_entry(options);
    let mut marker = PLACEHOLDER.to_le_bytes().to_vec();
    marker.extend_from_slice(&(payload.len() as u16).to_le_bytes());
    let positions: Vec<usize> = bytes
        .windows(marker.len())
        .enumerate()
        .filter(|(_, window)| *window == &marker[..])
        .map(|(position, _)| position)
        .collect();
    assert_eq!(positions.len(), if central_only { 1 } else { 2 });
    for position in positions {
        bytes[position..position + 2].copy_from_slice(&UNICODE_PATH.to_le_bytes());
        bytes[position + 4..position + 4 + payload.len()].copy_from_slice(&payload);
    }
    bytes
}

#[test]
fn written_archives_are_accepted() {
    let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    let deflated = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for options in [
        stored,
        deflated,
        stored.large_file(true),
        deflated.large_file(true),
    ] {
        let mut archive = open_strict(single_entry(options)).unwrap();
        assert_eq!(
            read_all(&mut archive),
            [(NAME.to_string(), PAYLOAD.to_vec())]
        );
    }
}

#[test]
fn copied_entries_are_accepted() {
    let mut source = ZipArchive::new(Cursor::new(stored())).unwrap();
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    writer.raw_copy_file(source.by_index(0).unwrap()).unwrap();
    writer.deep_copy_file(NAME, HIDDEN).unwrap();
    let mut archive = open_strict(writer.finish().unwrap().into_inner()).unwrap();
    assert_eq!(
        read_all(&mut archive),
        [
            (NAME.to_string(), PAYLOAD.to_vec()),
            (HIDDEN.to_string(), PAYLOAD.to_vec())
        ]
    );
}

#[test]
fn unicode_path_in_both_headers_is_accepted() {
    let mut archive = open_strict(with_unicode_path(false)).unwrap();
    assert_eq!(
        read_all(&mut archive),
        [(HIDDEN.to_string(), PAYLOAD.to_vec())]
    );
}

#[test]
fn upstream_fixtures_are_accepted() {
    for fixture in [
        &include_bytes!("data/data_descriptor.zip")[..],
        include_bytes!("data/zip64_demo.zip"),
        include_bytes!("data/files_and_dirs.zip"),
        include_bytes!("data/chinese.zip"),
        include_bytes!("data/linux-7z.zip"),
        include_bytes!("data/windows-7zip.zip"),
        include_bytes!("data/non_utf8.zip"),
        include_bytes!("data/mimetype.zip"),
        include_bytes!("data/extended_timestamp.zip"),
        include_bytes!("data/ntfs.zip"),
        include_bytes!("data/aes_archive.zip"),
        include_bytes!("data/symlink.zip"),
    ] {
        let default = ZipArchive::new(Cursor::new(fixture.to_vec())).unwrap();
        let archive = open_strict(fixture.to_vec()).unwrap();
        assert_eq!(archive.len(), default.len());
    }
}

/// The advisory's proof of concept: the central directory shows a
/// harmless name while the local header carries another.
#[test]
fn central_name_that_differs_from_the_local_name_is_rejected() {
    let mut bytes = stored();
    let start = central_header(&bytes) + CENTRAL_NAME;
    bytes[start..start + HIDDEN.len()].copy_from_slice(HIDDEN.as_bytes());
    assert!(ZipArchive::new(Cursor::new(bytes.clone())).is_ok());
    assert_mismatch(bytes);
}

#[test]
fn local_name_that_differs_from_the_central_name_is_rejected() {
    let mut bytes = stored();
    bytes[LOCAL_NAME..LOCAL_NAME + HIDDEN.len()].copy_from_slice(HIDDEN.as_bytes());
    assert_mismatch(bytes);
}

/// A central-directory reader sees `HIDDEN`; a local-header reader that
/// finds no Unicode Path sees `NAME`.
#[test]
fn central_only_unicode_path_is_rejected() {
    let bytes = with_unicode_path(true);
    let mut archive = ZipArchive::new(Cursor::new(bytes.clone())).unwrap();
    assert_eq!(
        read_all(&mut archive),
        [(HIDDEN.to_string(), PAYLOAD.to_vec())]
    );
    assert_mismatch(bytes);
}

#[test]
fn shallow_copy_alias_is_rejected() {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    writer
        .start_file(NAME, SimpleFileOptions::default())
        .unwrap();
    writer.write_all(PAYLOAD).unwrap();
    writer.shallow_copy_file(NAME, HIDDEN).unwrap();
    assert_mismatch(writer.finish().unwrap().into_inner());
}

#[test]
fn local_fields_that_differ_from_the_central_entry_are_rejected() {
    let edits: [(usize, &[u8]); 5] = [
        (LOCAL_FLAGS + 1, &[0x08]),
        (LOCAL_METHOD, &[8, 0]),
        (LOCAL_CRC, &[0, 0, 0, 0]),
        (LOCAL_COMPRESSED_SIZE, &[0, 0, 0, 0]),
        (LOCAL_UNCOMPRESSED_SIZE, &[1, 0, 0, 0]),
    ];
    for (offset, value) in edits {
        let mut bytes = stored();
        bytes[offset..offset + value.len()].copy_from_slice(value);
        assert_mismatch(bytes);
    }
}

/// GHSA-m665 framing: the data descriptor flag must agree, or one reader
/// would look for sizes after the data while the other trusts the headers.
#[test]
fn data_descriptor_flag_in_one_header_only_is_rejected() {
    let mut local_only = stored();
    local_only[LOCAL_FLAGS] |= 0x08;
    assert_mismatch(local_only);

    let mut central_only = stored();
    let flags = central_header(&central_only) + 8;
    central_only[flags] |= 0x08;
    assert_mismatch(central_only);
}

/// Entry whose local header alone carries two ZIP64 records while its
/// sizes fit in 32 bits. The records are written as placeholders in both
/// headers, then only the local copies are renamed to the ZIP64 ID.
fn duplicate_local_zip64() -> Vec<u8> {
    let mut options = FullFileOptions::default();
    for id in [PLACEHOLDER, PLACEHOLDER + 1] {
        options
            .add_extra_data(id, vec![0; 16].into_boxed_slice(), false)
            .unwrap();
    }
    let mut bytes = single_entry(options);
    let central = central_header(&bytes);
    for id in [PLACEHOLDER, PLACEHOLDER + 1] {
        let mut marker = id.to_le_bytes().to_vec();
        marker.extend_from_slice(&16_u16.to_le_bytes());
        let position = bytes
            .windows(marker.len())
            .position(|window| window == &marker[..])
            .unwrap();
        assert!(position < central);
        bytes[position..position + 2].copy_from_slice(&1_u16.to_le_bytes());
    }
    bytes
}

#[test]
fn duplicate_local_zip64_records_are_rejected() {
    let bytes = duplicate_local_zip64();
    assert!(ZipArchive::new(Cursor::new(bytes.clone())).is_ok());
    assert_mismatch(bytes);
}
