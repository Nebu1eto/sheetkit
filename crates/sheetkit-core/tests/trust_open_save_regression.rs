//! Trusted opens and saves: lifted open, save and event limits, raising
//! trust after open, ZIP64 use, and the structural and safety checks that
//! stay on for trusted workbooks.

use std::io::{Cursor, Read, Write};

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::image::{ImageConfig, ImageFormat};
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::workbook::{OpenOptions, ReadMode, Workbook};
use sheetkit_core::Trust;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

const MIB: u64 = 1024 * 1024;
const HINT: &str = "; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted";
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const SHEET_PATH: &str = "xl/worksheets/sheet1.xml";

fn trusted() -> OpenOptions {
    OpenOptions::new().trust(Trust::Trusted)
}

fn open(bytes: &[u8], options: &OpenOptions) -> sheetkit_core::error::Result<Workbook> {
    Workbook::open_from_buffer_with_options(bytes, options)
}

fn parts(buffer: &[u8]) -> Vec<(String, Vec<u8>)> {
    let mut archive = ZipArchive::new(Cursor::new(buffer)).unwrap();
    (0..archive.len())
        .map(|index| {
            let mut entry = archive.by_index(index).unwrap();
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).unwrap();
            (entry.name().to_string(), bytes)
        })
        .collect()
}

fn rezip_with(parts: &[(String, Vec<u8>)], method: CompressionMethod) -> Vec<u8> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(method);
    for (name, bytes) in parts {
        writer.start_file(name.as_str(), options).unwrap();
        writer.write_all(bytes).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

fn rezip(parts: &[(String, Vec<u8>)]) -> Vec<u8> {
    rezip_with(parts, CompressionMethod::Deflated)
}

fn replace_part(package: &[u8], path: &str, data: &[u8]) -> Vec<u8> {
    let mut parts = parts(package);
    let part = parts.iter_mut().find(|(name, _)| name == path).unwrap();
    part.1 = data.to_vec();
    rezip(&parts)
}

fn part_text(package: &[u8], path: &str) -> String {
    let parts = parts(package);
    let (_, bytes) = parts.iter().find(|(name, _)| name == path).unwrap();
    String::from_utf8(bytes.clone()).unwrap()
}

fn base_package() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.set_cell_value("Sheet1", "A1", "text").unwrap();
    workbook.set_cell_value("Sheet1", "B1", 1.5).unwrap();
    workbook.save_to_buffer().unwrap()
}

fn with_extra_parts(count: usize, size: usize) -> Vec<u8> {
    let mut parts = parts(&base_package());
    for index in 0..count {
        parts.push((format!("customXml/item{index}.bin"), vec![0; size]));
    }
    rezip(&parts)
}

fn assert_hinted(error: &Error) {
    let metadata = error
        .resource_metadata()
        .unwrap_or_else(|| panic!("not a resource error: {error}"));
    assert!(metadata.suggests_trust(), "{error}");
    assert!(error.to_string().ends_with(HINT), "{error}");
}

#[test]
fn trusted_open_accepts_more_entries_than_default() {
    let package = with_extra_parts(5_000, 1);
    let error = open(&package, &OpenOptions::new()).err().unwrap();
    assert_hinted(&error);
    let mut workbook = open(&package, &trusted()).unwrap();
    assert_eq!(
        workbook.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("text".to_string())
    );
    // The preserved parts survive a trusted save and reopen.
    let saved = workbook.save_to_buffer().unwrap();
    assert!(parts(&saved).len() > 5_000);
    open(&saved, &trusted()).unwrap();
    workbook.set_cell_value("Sheet1", "A2", 2.0).unwrap();
    workbook.save_to_buffer().unwrap();
}

#[test]
fn open_time_checks_stay_final_after_raising() {
    // A file that failed its untrusted open is opened again as trusted.
    let package = with_extra_parts(5_000, 1);
    assert!(open(&package, &OpenOptions::new()).is_err());
    assert!(open(&package, &trusted()).is_ok());

    // Raising trust keeps what open accepted and does not reread it.
    let mut workbook = open(&base_package(), &OpenOptions::new()).unwrap();
    workbook.set_trust(Trust::Trusted).unwrap();
    assert_eq!(workbook.trust(), Trust::Trusted);
    assert_eq!(
        workbook.get_cell_value("Sheet1", "B1").unwrap(),
        CellValue::Number(1.5)
    );
}

#[test]
fn trusted_open_accepts_high_compression_ratio() {
    let package = with_extra_parts(1, 9 * MIB as usize);
    let error = open(&package, &OpenOptions::new()).err().unwrap();
    assert_hinted(&error);
    let workbook = open(&package, &trusted()).unwrap();
    let saved = workbook.save_to_buffer().unwrap();
    let parts = parts(&saved);
    let (_, zeros) = parts
        .iter()
        .find(|(name, _)| name == "customXml/item0.bin")
        .unwrap();
    assert_eq!(zeros.len(), 9 * MIB as usize);
}

#[test]
fn explicit_open_limits_persist_after_raising_trust() {
    let options = OpenOptions::new().max_xml_part_bytes(64 * MIB);
    let mut workbook = open(&base_package(), &options).unwrap();
    assert_eq!(workbook.default_open_limits().xml_bytes, 64 * MIB);
    workbook.set_trust(Trust::Trusted).unwrap();
    let limits = workbook.default_open_limits();
    assert_eq!(limits.xml_bytes, 64 * MIB);
    assert_eq!(limits.entry_actual_bytes, u64::MAX);
    assert_eq!(limits.parsed_element_bytes, u64::MAX);
    assert_eq!(workbook.default_save_limits().row_count, u64::MAX);
    assert!(matches!(
        workbook.set_trust(Trust::Untrusted),
        Err(Error::InvalidArgument(_))
    ));
}

/// Locate the local and central header of `name` in `zip`.
fn header_offsets(zip: &[u8], name: &str) -> (usize, usize) {
    let central = zip
        .windows(4)
        .enumerate()
        .filter(|(_, window)| *window == [0x50, 0x4b, 0x01, 0x02])
        .map(|(offset, _)| offset)
        .find(|offset| {
            let length = usize::from(u16::from_le_bytes([zip[offset + 28], zip[offset + 29]]));
            &zip[offset + 46..offset + 46 + length] == name.as_bytes()
        })
        .unwrap();
    let local = u32::from_le_bytes(zip[central + 42..central + 46].try_into().unwrap());
    (usize::try_from(local).unwrap(), central)
}

#[test]
fn zero_compressed_entry_rejected_when_trusted() {
    let mut parts = parts(&base_package());
    parts.push(("customXml/empty.bin".to_string(), Vec::new()));
    let mut zip = rezip_with(&parts, CompressionMethod::Stored);
    let (local, central) = header_offsets(&zip, "customXml/empty.bin");
    zip[local + 22..local + 26].copy_from_slice(&7u32.to_le_bytes());
    zip[central + 24..central + 28].copy_from_slice(&7u32.to_le_bytes());
    let error = open(&zip, &trusted()).err().unwrap();
    assert_eq!(
        error.to_string(),
        "ZIP error: archive entry declares 7 bytes but holds no compressed data"
    );
    assert!(open(&zip, &OpenOptions::new()).is_err());
}

/// A worksheet whose skipped siblings reach the untrusted event budget.
fn event_heavy_package() -> Vec<u8> {
    let siblings = "<u/>".repeat((1 << 22) / 2);
    let sheet = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"/>{siblings}x</sheetData></worksheet>"#
    );
    replace_part(&base_package(), SHEET_PATH, sheet.as_bytes())
}

#[test]
fn event_buffer_error_carries_the_trust_hint() {
    let package = event_heavy_package();
    // The ratio floor is raised so the highly compressible part is read.
    let options = OpenOptions::new().compression_ratio_floor_bytes(64 * MIB);
    let workbook = open(&package, &options).unwrap();
    let error = workbook.get_rows("Sheet1").unwrap_err();
    assert!(matches!(error, Error::XmlDeserialize(_)), "{error}");
    let text = error.to_string();
    assert!(
        text.contains("deserializer buffered 4194304 events, limit exceeded"),
        "{text}"
    );
    assert!(text.ends_with(HINT), "{text}");
}

#[test]
fn trusted_event_buffer_is_unbounded() {
    let package = event_heavy_package();
    let workbook = open(&package, &trusted()).unwrap();
    assert!(workbook.get_rows("Sheet1").unwrap().is_empty());

    // Raising trust applies to the next lazy load.
    let options = OpenOptions::new().compression_ratio_floor_bytes(64 * MIB);
    let mut workbook = open(&package, &options).unwrap();
    assert!(workbook.get_rows("Sheet1").is_err());
    workbook.set_trust(Trust::Trusted).unwrap();
    assert!(workbook.get_rows("Sheet1").unwrap().is_empty());
}

/// Extra-field header IDs of every local and central header in `zip`.
fn extra_field_ids(zip: &[u8]) -> Vec<(String, u16)> {
    let field = |offset: usize| usize::from(u16::from_le_bytes([zip[offset], zip[offset + 1]]));
    let ids = |name: &str, extra: &[u8], out: &mut Vec<(String, u16)>| {
        let mut offset = 0;
        while offset + 4 <= extra.len() {
            let id = u16::from_le_bytes([extra[offset], extra[offset + 1]]);
            let size = usize::from(u16::from_le_bytes([extra[offset + 2], extra[offset + 3]]));
            out.push((name.to_string(), id));
            offset += 4 + size;
        }
    };
    let end = zip.len() - 22;
    assert_eq!(&zip[end..end + 4], &[0x50, 0x4b, 0x05, 0x06]);
    let entries = field(end + 10);
    let mut central = usize::try_from(u32::from_le_bytes(
        zip[end + 16..end + 20].try_into().unwrap(),
    ))
    .unwrap();
    let mut out = Vec::new();
    for _ in 0..entries {
        assert_eq!(&zip[central..central + 4], &[0x50, 0x4b, 0x01, 0x02]);
        let (name_len, extra_len, comment_len) = (
            field(central + 28),
            field(central + 30),
            field(central + 32),
        );
        let name = String::from_utf8_lossy(&zip[central + 46..central + 46 + name_len]).to_string();
        let extra = &zip[central + 46 + name_len..central + 46 + name_len + extra_len];
        ids(&name, extra, &mut out);
        let local = usize::try_from(u32::from_le_bytes(
            zip[central + 42..central + 46].try_into().unwrap(),
        ))
        .unwrap();
        assert_eq!(&zip[local..local + 4], &[0x50, 0x4b, 0x03, 0x04]);
        let (local_name, local_extra) = (field(local + 26), field(local + 28));
        let start = local + 30 + local_name;
        ids(&name, &zip[start..start + local_extra], &mut out);
        central += 46 + name_len + extra_len + comment_len;
    }
    out
}

#[test]
fn trusted_small_save_has_no_zip64_fields() {
    let mut workbook = Workbook::new();
    assert_eq!(workbook.trust(), Trust::Trusted);
    workbook.set_cell_value("Sheet1", "A1", "text").unwrap();
    workbook
        .add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4E, 0x47],
                format: ImageFormat::Png,
                from_cell: "C3".to_string(),
                width_px: 10,
                height_px: 10,
            },
        )
        .unwrap();
    let mut writer = workbook.new_stream_writer("Streamed").unwrap();
    writer
        .write_row(1, &[CellValue::String("streamed".to_string())])
        .unwrap();
    workbook.apply_stream_writer(writer).unwrap();
    let saved = workbook.save_to_buffer().unwrap();
    let ids = extra_field_ids(&saved);
    assert!(ids.iter().all(|(_, id)| *id != 0x0001), "{ids:?}");

    // A trusted reopen and clean save copies parts and stays ZIP32 too.
    let reopened = open(&saved, &trusted()).unwrap();
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("copy.xlsx");
    reopened.save(&path).unwrap();
    let ids = extra_field_ids(&std::fs::read(&path).unwrap());
    assert!(ids.iter().all(|(_, id)| *id != 0x0001), "{ids:?}");
}

#[test]
fn trusted_open_rejects_hostile_part_names() {
    let base = parts(&base_package());
    for name in [
        "../../../../tmp/evil.txt",
        "/etc/cron.d/evil",
        "C:\\Windows\\evil.dll",
        "xl\\media\\evil.bin",
        "xl/a\0b.bin",
        "xl/./evil.bin",
        "xl//evil.bin",
        "xl/media/../evil.bin",
    ] {
        let mut parts = base.clone();
        parts.push((name.to_string(), b"payload".to_vec()));
        let package = rezip(&parts);
        for mode in [ReadMode::Lazy, ReadMode::Eager] {
            let result = open(&package, &trusted().read_mode(mode));
            assert!(
                matches!(result, Err(Error::InvalidArgument(_))),
                "{name:?} {mode:?}"
            );
        }
    }

    // Two names that differ only by ASCII case are one part.
    let mut parts = base.clone();
    let workbook = parts
        .iter()
        .find(|(name, _)| name == "xl/workbook.xml")
        .unwrap()
        .1
        .clone();
    parts.push(("XL/Workbook.xml".to_string(), workbook));
    assert!(open(&rezip(&parts), &trusted()).is_err());
}

#[test]
fn trusted_reads_keep_the_namespace_binding_bound() {
    let bindings: String = (0..129)
        .map(|index| format!(r#" xmlns:n{index}="urn:n{index}""#))
        .collect();
    let sheet = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"{bindings}/></sheetData></worksheet>"#
    );
    let package = replace_part(&base_package(), SHEET_PATH, sheet.as_bytes());
    let workbook = open(&package, &trusted()).unwrap();
    let error = workbook.get_rows("Sheet1").unwrap_err();
    assert!(
        error
            .to_string()
            .contains("more than 128 namespace bindings in scope"),
        "{error}"
    );
}

/// A workbook with one table over A1:B3 on Sheet1, with `content` added
/// at the end of the table part.
fn table_package_with(content: &str) -> Vec<u8> {
    let mut workbook = Workbook::new();
    for (cell, value) in [("A1", "Name"), ("B1", "Value"), ("A2", "a"), ("B2", "b")] {
        workbook.set_cell_value("Sheet1", cell, value).unwrap();
    }
    let column = |name: &str| TableColumn {
        name: name.to_string(),
        totals_row_function: None,
        totals_row_label: None,
    };
    workbook
        .add_table(
            "Sheet1",
            &TableConfig {
                name: "T".to_string(),
                display_name: "T".to_string(),
                range: "A1:B3".to_string(),
                columns: vec![column("Name"), column("Value")],
                ..TableConfig::default()
            },
        )
        .unwrap();
    let package = workbook.save_to_buffer().unwrap();
    let path = "xl/tables/table1.xml";
    let table = part_text(&package, path).replace("</table>", &format!("{content}</table>"));
    replace_part(&package, path, table.as_bytes())
}

#[test]
fn trusted_reads_keep_the_xml_depth_bounds() {
    let nesting = |depth: usize| {
        let chain = depth - 3;
        format!(
            r#"<extLst><ext uri="{{00000000-0000-0000-0000-000000000000}}">{}{}</ext></extLst>"#,
            "<a>".repeat(chain),
            "</a>".repeat(chain)
        )
    };
    let mut workbook = open(&table_package_with(&nesting(128)), &trusted()).unwrap();
    workbook.insert_rows("Sheet1", 1, 1).unwrap();
    workbook.save_to_buffer().unwrap();

    let mut workbook = open(&table_package_with(&nesting(129)), &trusted()).unwrap();
    assert!(matches!(
        workbook.insert_rows("Sheet1", 1, 1),
        Err(Error::XmlDeserialize(_))
    ));

    let depth = 200_000;
    let deep = format!("{}{}", "<u>".repeat(depth), "</u>".repeat(depth));
    let mut workbook = open(&table_package_with(&deep), &trusted()).unwrap();
    assert!(matches!(
        workbook.insert_rows("Sheet1", 2, 1),
        Err(Error::XmlDeserialize(_))
    ));
}

#[test]
fn trusted_open_keeps_zip_structure_checks() {
    let stored = rezip_with(&parts(&base_package()), CompressionMethod::Stored);
    let eager = trusted().read_mode(ReadMode::Eager);

    // A payload byte that no longer matches the CRC; the XML stays valid.
    let mut corrupt = stored.clone();
    let value = corrupt
        .windows(10)
        .position(|window| window == b"<v>1.5</v>")
        .unwrap();
    corrupt[value + 5] = b'7';
    assert!(open(&corrupt, &OpenOptions::new().read_mode(ReadMode::Eager)).is_err());
    assert!(open(&corrupt, &eager).is_err());

    // A declared size smaller than the payload.
    let mut short = stored.clone();
    let (local, central) = header_offsets(&short, SHEET_PATH);
    short[local + 22..local + 26].copy_from_slice(&10u32.to_le_bytes());
    short[central + 24..central + 28].copy_from_slice(&10u32.to_le_bytes());
    assert!(open(&short, &eager).is_err());

    // A compressed size reaching into the central directory.
    let mut overlong = stored.clone();
    let (_, central) = header_offsets(&overlong, SHEET_PATH);
    overlong[central + 20..central + 24].copy_from_slice(&0x00ff_ffffu32.to_le_bytes());
    assert!(open(&overlong, &eager).is_err());

    // A ZIP64 footer claiming u32::MAX entries over a 46-byte directory.
    let entries: u64 = 4_294_967_295;
    let mut bytes = vec![0u8; 46];
    bytes[..4].copy_from_slice(&0x02014b50_u32.to_le_bytes());
    bytes.extend_from_slice(&0x06064b50_u32.to_le_bytes());
    bytes.extend_from_slice(&44_u64.to_le_bytes());
    bytes.extend_from_slice(&[45, 0, 45, 0]);
    bytes.extend_from_slice(&[0; 8]);
    bytes.extend_from_slice(&entries.to_le_bytes());
    bytes.extend_from_slice(&entries.to_le_bytes());
    bytes.extend_from_slice(&46_u64.to_le_bytes());
    bytes.extend_from_slice(&0_u64.to_le_bytes());
    bytes.extend_from_slice(&0x07064b50_u32.to_le_bytes());
    bytes.extend_from_slice(&0_u32.to_le_bytes());
    bytes.extend_from_slice(&46_u64.to_le_bytes());
    bytes.extend_from_slice(&1_u32.to_le_bytes());
    bytes.extend_from_slice(&0x06054b50_u32.to_le_bytes());
    bytes.extend_from_slice(&[0, 0, 0, 0, 0xff, 0xff, 0xff, 0xff]);
    bytes.extend_from_slice(&[0xff; 8]);
    bytes.extend_from_slice(&[0, 0]);
    assert!(matches!(open(&bytes, &trusted()), Err(Error::Zip(_))));
}
