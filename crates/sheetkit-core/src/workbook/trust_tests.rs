//! Trust raised after open applies to parts loaded, hydrated, saved, and
//! streamed afterwards. The untrusted defaults are lowered through the test
//! hooks so small inputs reach them.

use crate::error::Error;
use crate::image::{ImageConfig, ImageFormat};
use crate::resource::ResourceDimension;
use crate::save::SaveLimits;
use crate::traversal::TraversalLimits;
use crate::trust::test_support::with_untrusted_defaults;
use crate::trust::{Trust, TRUST_HINT_SUFFIX};
use crate::workbook::Workbook;

const MIB: u64 = 1024 * 1024;

/// A saved workbook whose Sheet1 holds `rows` numeric cells in column A.
fn numbers(rows: u32) -> Vec<u8> {
    let mut workbook = Workbook::new();
    for row in 1..=rows {
        workbook
            .set_cell_value("Sheet1", &format!("A{row}"), f64::from(row))
            .unwrap();
    }
    workbook.save_to_buffer().unwrap()
}

/// Asserts a resource-limit error on `dimension` at `limit` that suggests
/// a trusted open.
fn assert_hinted(error: &Error, dimension: ResourceDimension, limit: u64) {
    let metadata = error
        .resource_metadata()
        .unwrap_or_else(|| panic!("not a resource error: {error}"));
    assert_eq!(metadata.dimension(), dimension, "{error}");
    assert_eq!(metadata.limit(), limit, "{error}");
    assert!(metadata.suggests_trust(), "{error}");
    assert!(error.to_string().ends_with(TRUST_HINT_SUFFIX), "{error}");
}

#[test]
fn raised_trust_applies_to_lazy_hydration() {
    let package = numbers(2_000);
    with_untrusted_defaults(
        |profile| profile.open.xml_bytes = 8_192,
        || {
            let mut workbook = Workbook::open_from_buffer(&package).unwrap();
            let error = workbook.get_rows("Sheet1").unwrap_err();
            assert_hinted(&error, ResourceDimension::XmlBytes, 8_192);
            workbook.set_trust(Trust::Trusted).unwrap();
            assert_eq!(workbook.get_rows("Sheet1").unwrap().len(), 2_000);
        },
    );
}

#[test]
fn raised_trust_applies_to_sheet_reader_spools() {
    let package = numbers(2_000);
    let small = numbers(1);
    with_untrusted_defaults(
        |profile| profile.open.xml_bytes = 8_192,
        || {
            // A clean package-backed sheet is spooled under the open limits.
            let mut workbook = Workbook::open_from_buffer(&package).unwrap();
            let Err(error) = workbook.open_sheet_reader_owned("Sheet1") else {
                panic!("the spool must exceed the lowered limit");
            };
            assert_hinted(&error, ResourceDimension::XmlBytes, 8_192);
            workbook.set_trust(Trust::Trusted).unwrap();
            workbook.open_sheet_reader_owned("Sheet1").unwrap();

            // A dirty sheet is serialized into the spool under the same limit.
            let mut workbook = Workbook::open_from_buffer(&small).unwrap();
            for row in 2..=2_000 {
                workbook
                    .set_cell_value("Sheet1", &format!("A{row}"), f64::from(row))
                    .unwrap();
            }
            let Err(error) = workbook.open_sheet_reader_owned("Sheet1") else {
                panic!("the spool must exceed the lowered limit");
            };
            assert_hinted(&error, ResourceDimension::XmlBytes, 8_192);
            workbook.set_trust(Trust::Trusted).unwrap();
            workbook.open_sheet_reader_owned("Sheet1").unwrap();
        },
    );
}

/// A saved workbook whose Sheet1 drawing relates to `images` images, and a
/// plain Sheet2.
fn many_images(images: usize) -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Sheet2").unwrap();
    for index in 0..images {
        let config = ImageConfig {
            data: vec![0x89, 0x50, 0x4E, 0x47],
            format: ImageFormat::Png,
            from_cell: format!("A{}", index + 1),
            width_px: 10,
            height_px: 10,
        };
        workbook.add_image("Sheet1", &config).unwrap();
    }
    workbook.save_to_buffer().unwrap()
}

#[test]
fn raised_trust_applies_to_aux_parts() {
    const BUDGET: u64 = 64 * 1024;
    let package = many_images(1_500);
    with_untrusted_defaults(
        |profile| profile.open.parsed_element_bytes = BUDGET,
        || {
            // Parts parsed while deleting a sheet share one budget.
            let mut workbook = Workbook::open_from_buffer(&package).unwrap();
            let error = workbook.delete_sheet("Sheet1").unwrap_err();
            assert_hinted(&error, ResourceDimension::RetainedBytes, BUDGET);
            workbook.set_trust(Trust::Trusted).unwrap();
            workbook.delete_sheet("Sheet1").unwrap();
            assert_eq!(workbook.sheet_names(), vec!["Sheet2"]);

            // Deleting Sheet2 parses Sheet1's drawing relationships at a site
            // that tolerates parse errors; the exhausted budget still fails.
            let mut workbook = Workbook::open_from_buffer(&package).unwrap();
            let error = workbook.delete_sheet("Sheet2").unwrap_err();
            assert_hinted(&error, ResourceDimension::RetainedBytes, BUDGET);

            let mut workbook = Workbook::open_from_buffer(&package).unwrap();
            workbook.set_trust(Trust::Trusted).unwrap();
            workbook.delete_sheet("Sheet2").unwrap();
            let saved = workbook.save_to_buffer().unwrap();
            let reopened = Workbook::open_from_buffer_with_options(
                &saved,
                &crate::workbook::OpenOptions::new().trust(Trust::Trusted),
            )
            .unwrap();
            assert_eq!(reopened.sheet_names(), vec!["Sheet1"]);
        },
    );
}

#[test]
fn trusted_save_lifts_save_limits() {
    let package = numbers(20);
    with_untrusted_defaults(
        |profile| profile.save.row_count = 10,
        || {
            let mut workbook = Workbook::open_from_buffer(&package).unwrap();
            let error = workbook.save_to_buffer().unwrap_err();
            assert_hinted(&error, ResourceDimension::RowCount, 10);
            workbook.set_trust(Trust::Trusted).unwrap();
            workbook.save_to_buffer().unwrap();
            // An explicit limit still applies to a trusted workbook.
            let explicit = SaveLimits {
                row_count: 5,
                ..workbook.default_save_limits()
            };
            let error = workbook.save_to_buffer_with_limits(explicit).unwrap_err();
            let metadata = error.resource_metadata().unwrap();
            assert_eq!(metadata.limit(), 5);
            assert!(!metadata.suggests_trust());
        },
    );
}

#[test]
fn stream_writer_inherits_trust() {
    let package = numbers(1);
    with_untrusted_defaults(
        |profile| profile.stream.config_count = 2,
        || {
            let mut workbook = Workbook::open_from_buffer(&package).unwrap();
            let mut before = workbook.new_stream_writer("Before").unwrap();
            before.set_col_width(1, 10.0).unwrap();
            before.set_col_width(2, 10.0).unwrap();
            let error = before.set_col_width(3, 10.0).unwrap_err();
            assert_hinted(&error, ResourceDimension::CollectionCount, 2);

            workbook.set_trust(Trust::Trusted).unwrap();
            let mut after = workbook.new_stream_writer("After").unwrap();
            for column in 1..=3 {
                after.set_col_width(column, 10.0).unwrap();
            }
            // A writer created before the raise keeps its limits.
            assert!(before.set_col_width(4, 10.0).is_err());
        },
    );
}

#[test]
fn stream_writer_limits_are_validated_for_the_workbook_trust() {
    let mut limits = Workbook::new().default_stream_limits();
    limits.cell_count = 200_000_000;
    let untrusted = Workbook::open_from_buffer(&numbers(1)).unwrap();
    assert!(untrusted
        .new_stream_writer_with_limits("S", limits)
        .unwrap_err()
        .resource_metadata()
        .is_some());
    assert!(Workbook::new()
        .new_stream_writer_with_limits("S", limits)
        .is_ok());
}

#[test]
fn trusted_get_rows_is_not_bound_by_the_untrusted_cell_limit() {
    let package = numbers(20);
    let cells = TraversalLimits::new(1_048_576, 16_384, 10, 512 * MIB).unwrap();
    with_untrusted_defaults(
        |profile| profile.traversal = cells,
        || {
            let mut workbook = Workbook::open_from_buffer(&package).unwrap();
            let error = workbook.get_rows("Sheet1").unwrap_err();
            assert_hinted(&error, ResourceDimension::CellCount, 10);
            assert!(workbook.get_cols("Sheet1").is_err());

            workbook.set_trust(Trust::Trusted).unwrap();
            assert_eq!(workbook.get_rows("Sheet1").unwrap().len(), 20);
            assert_eq!(workbook.get_cols("Sheet1").unwrap().len(), 1);
            // An explicit limit still applies under Trusted.
            let explicit = TraversalLimits::new(1_048_576, 16_384, 5, 512 * MIB).unwrap();
            assert!(workbook.get_rows_with_limits("Sheet1", explicit).is_err());
            assert!(workbook.get_cols_with_limits("Sheet1", explicit).is_err());
        },
    );
}

#[test]
fn explicit_traversal_limits_are_validated_for_the_workbook_trust() {
    let above_untrusted =
        TraversalLimits::new_for(Trust::Trusted, 1_048_576, 16_384, 200_000_000, 512 * MIB)
            .unwrap();
    let untrusted = Workbook::open_from_buffer(&numbers(1)).unwrap();
    let error = untrusted
        .get_rows_with_limits("Sheet1", above_untrusted)
        .unwrap_err();
    assert!(error.resource_metadata().is_some(), "{error}");
    assert!(untrusted
        .get_cols_with_limits("Sheet1", above_untrusted)
        .is_err());
    let trusted = Workbook::open_from_buffer_with_options(
        &numbers(1),
        &crate::workbook::OpenOptions::new().trust(Trust::Trusted),
    )
    .unwrap();
    assert_eq!(
        trusted
            .get_rows_with_limits("Sheet1", above_untrusted)
            .unwrap()
            .len(),
        1
    );
}

/// A list of `count` identical `<r>` elements, serialized without
/// allocating them.
struct Lines(usize);

impl serde::Serialize for Lines {
    fn serialize<S: serde::Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        use serde::ser::SerializeSeq as _;
        const LINE: &str = "a line of repeated serialized part text";
        let mut seq = serializer.serialize_seq(Some(self.0))?;
        for _ in 0..self.0 {
            seq.serialize_element(LINE)?;
        }
        seq.end()
    }
}

#[derive(serde::Serialize)]
#[serde(rename = "root")]
struct LargePart {
    r: Lines,
}

/// Write-and-seek sink that keeps only its position and length.
#[derive(Default)]
struct DiscardingSink {
    position: u64,
    length: u64,
}

impl std::io::Write for DiscardingSink {
    fn write(&mut self, buffer: &[u8]) -> std::io::Result<usize> {
        self.position += buffer.len() as u64;
        self.length = self.length.max(self.position);
        Ok(buffer.len())
    }

    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}

impl std::io::Seek for DiscardingSink {
    fn seek(&mut self, target: std::io::SeekFrom) -> std::io::Result<u64> {
        self.position = match target {
            std::io::SeekFrom::Start(offset) => offset,
            std::io::SeekFrom::Current(delta) => self.position.saturating_add_signed(delta),
            std::io::SeekFrom::End(delta) => self.length.saturating_add_signed(delta),
        };
        Ok(self.position)
    }
}

#[test]
#[ignore = "heavy: set SHEETKIT_HEAVY_TESTS=1 and run pnpm test:heavy:rust"]
fn heavy_serialized_part_above_4_gib_is_written_again_with_zip64() {
    crate::trust::test_support::require_heavy();
    // 100,000,000 elements of 46 bytes: about 4.3 GiB, above the ZIP32 range.
    let part = LargePart {
        r: Lines(100_000_000),
    };
    let stored =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    let mut zip = zip::ZipWriter::new(DiscardingSink::default());
    super::io::write_xml_part(&mut zip, "xl/large.xml", &part, stored, u64::MAX).unwrap();
    let sink = zip.finish().unwrap();
    assert!(sink.length > u64::from(u32::MAX), "{}", sink.length);

    // A part limit inside the ZIP32 range never writes the part again.
    let mut zip = zip::ZipWriter::new(DiscardingSink::default());
    let error =
        super::io::write_xml_part(&mut zip, "xl/large.xml", &part, stored, 512 * MIB).unwrap_err();
    assert_eq!(error.resource_metadata().unwrap().limit(), 512 * MIB);
}
