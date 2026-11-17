//! A real archive above 4 GiB. Ignored by default; run with
//! SHEETKIT_HEAVY_TESTS=1 and `--ignored` (`pnpm test:heavy:rust`). Writes about
//! 4 GiB to an anonymous temporary file.

use std::io::{BufReader, BufWriter, Read, Seek, SeekFrom, Write};

use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

/// Fields of the central record of `name` in `directory`: version made by,
/// version needed, local header offset field, and extra field.
fn central_fields(directory: &[u8], name: &str) -> ([u8; 2], [u8; 2], [u8; 4], Vec<u8>) {
    let field = |offset: usize| {
        usize::from(u16::from_le_bytes([
            directory[offset],
            directory[offset + 1],
        ]))
    };
    let record = (0..directory.len() - 46)
        .find(|&offset| {
            directory[offset..offset + 4] == [0x50, 0x4b, 0x01, 0x02]
                && directory[offset + 46..].starts_with(name.as_bytes())
                && field(offset + 28) == name.len()
        })
        .unwrap();
    let extra_start = record + 46 + name.len();
    (
        directory[record + 4..record + 6].try_into().unwrap(),
        directory[record + 6..record + 8].try_into().unwrap(),
        directory[record + 42..record + 46].try_into().unwrap(),
        directory[extra_start..extra_start + field(record + 30)].to_vec(),
    )
}

fn zip64_field(values: &[u64]) -> Vec<u8> {
    let mut field = vec![0x01, 0x00];
    field.extend_from_slice(&((values.len() * 8) as u16).to_le_bytes());
    for value in values {
        field.extend_from_slice(&value.to_le_bytes());
    }
    field
}

#[test]
#[ignore = "heavy: set SHEETKIT_HEAVY_TESTS=1 and run pnpm test:heavy:rust"]
fn heavy_entries_after_a_4_gib_entry_declare_zip64() {
    assert!(
        std::env::var("SHEETKIT_HEAVY_TESTS").as_deref() == Ok("1"),
        "heavy test: set SHEETKIT_HEAVY_TESTS=1 (see docs/contributing.md)"
    );
    const LARGE: &str = "xl/worksheets/sheet1.xml";
    const CHUNK: usize = 1 << 20;
    const CHUNKS: u64 = 4096 + 16;
    let trailing = [
        ("xl/styles.xml", b"<styleSheet/>".to_vec()),
        ("xl/sharedStrings.xml", b"<sst/>".repeat(1000)),
        ("xl/theme/theme1.xml", b"<theme/>".to_vec()),
    ];

    let mut writer = ZipWriter::new(BufWriter::new(tempfile::tempfile().unwrap()));
    let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    writer.start_file(LARGE, stored.large_file(true)).unwrap();
    let chunk = vec![b' '; CHUNK];
    for _ in 0..CHUNKS {
        writer.write_all(&chunk).unwrap();
    }
    for (name, data) in &trailing {
        writer
            .start_file(*name, SimpleFileOptions::default())
            .unwrap();
        writer.write_all(data).unwrap();
    }
    let mut file = writer.finish().unwrap().into_inner().unwrap();

    let mut archive = ZipArchive::new(BufReader::new(file.try_clone().unwrap())).unwrap();
    let directory_start = archive.central_directory_start();
    let large_size = CHUNKS * CHUNK as u64;
    assert_eq!(archive.by_name(LARGE).unwrap().size(), large_size);
    let mut offsets = Vec::new();
    for (name, data) in &trailing {
        let mut entry = archive.by_name(name).unwrap();
        assert!(entry.header_start() > u64::from(u32::MAX));
        offsets.push(entry.header_start());
        let mut content = Vec::new();
        entry.read_to_end(&mut content).unwrap();
        assert_eq!(&content, data);
    }
    drop(archive);

    let mut directory = Vec::new();
    file.seek(SeekFrom::Start(directory_start)).unwrap();
    file.read_to_end(&mut directory).unwrap();

    // The large entry: sizes in both headers, offset below 4 GiB.
    let (made_by, needed, offset, extra) = central_fields(&directory, LARGE);
    assert_eq!((made_by, needed, offset), ([45, 3], [45, 0], [0; 4]));
    assert_eq!(extra, zip64_field(&[large_size, large_size]));

    // Trailing entries: the offset goes into the central record only.
    for ((name, _), header_start) in trailing.iter().zip(offsets) {
        let (made_by, needed, offset, extra) = central_fields(&directory, name);
        assert_eq!((made_by, needed, offset), ([45, 3], [45, 0], [0xff; 4]));
        assert_eq!(extra, zip64_field(&[header_start]));

        let mut local = [0u8; 30];
        file.seek(SeekFrom::Start(header_start)).unwrap();
        file.read_exact(&mut local).unwrap();
        assert_eq!(local[..4], [0x50, 0x4b, 0x03, 0x04]);
        assert_eq!(local[4..6], [45, 0]);
        assert_eq!(local[28..30], [0, 0]);
    }
}
