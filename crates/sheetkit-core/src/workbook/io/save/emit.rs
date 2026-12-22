//! Writes a save plan to the ZIP archive.

use super::plan::{PartBody, PlannedPart};
use super::*;

impl Workbook {
    /// Write the planned parts in order. Part limits are checked while each
    /// part is written.
    pub(super) fn emit_parts<W: std::io::Write + std::io::Seek>(
        &self,
        parts: &[PlannedPart<'_>],
        zip: &mut zip::ZipWriter<W>,
        options: SimpleFileOptions,
        limits: crate::save::SaveLimits,
    ) -> Result<()> {
        let limit = limits.xml_part_bytes;
        for part in parts {
            let path = part.path.as_str();
            match &part.body {
                PartBody::Xml(model) => write_xml_part(zip, path, model, options, limit)?,
                PartBody::GeneratedXml(xml) => {
                    write_generated_xml_part(zip, path, xml, options, limit)?;
                }
                PartBody::XmlBytes(bytes) => write_bytes_part(zip, path, bytes, options, limit)?,
                PartBody::PackageBytes(bytes) => {
                    write_package_bytes_part(zip, path, bytes, options, limit)?;
                }
                PartBody::SharedStrings(table) => {
                    if !self.copy_unchanged_shared_strings(zip, path, limit)? {
                        write_shared_strings_part(zip, path, table, options, limit)?;
                    }
                }
                PartBody::PivotCacheRecords {
                    records,
                    definition,
                } => {
                    let xml = match definition {
                        Some(definition) => serialize_pivot_cache_records(records, definition)?,
                        None => serialize_xml(records)?,
                    };
                    write_generated_xml_part(zip, path, &xml, options, limit)?;
                }
                PartBody::StreamedWorksheet(streamed) => {
                    let len = streamed_worksheet_xml_bytes(streamed);
                    let options = part_options(options, len, limit);
                    crate::stream::write_streamed_sheet(zip, path, streamed, options, limit)?;
                }
                PartBody::SourceEntry => {
                    let source = self.package_source.as_ref().ok_or_else(|| {
                        Error::Internal("package-backed sheet has no source".to_string())
                    })?;
                    source.raw_copy_part(path, zip)?;
                }
                PartBody::Worksheet(model) => {
                    self.write_worksheet_model(zip, path, model, options, limit)?;
                }
            }
        }
        Ok(())
    }
}
