//! The parts that describe the package: entry names, content types, package
//! and workbook relationships, and `xl/workbook.xml`.

use super::core_parts::parse_source_part;
use super::*;
use crate::cfb_util::{cfb_bytes_fat_is_bounded, CfbBytes};

/// First bytes of a CFB (OLE compound file) container.
const CFB_SIGNATURE: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

/// Fail when the input is a CFB container instead of a ZIP package.
///
/// A container with an `EncryptionInfo` stream is an encrypted workbook; any
/// other one, such as a legacy `.xls` file, is not an OOXML package at all.
/// The caller has checked the input size, which bounds the FAT and directory
/// that are read here. `reader` is only called for a CFB container.
pub(in crate::workbook::io) fn reject_compound_file<B, R>(
    bytes: &B,
    reader: impl FnOnce() -> R,
) -> Result<()>
where
    B: CfbBytes + ?Sized,
    R: std::io::Read + std::io::Seek,
{
    let mut signature = [0u8; CFB_SIGNATURE.len()];
    if bytes.byte_len() < CFB_SIGNATURE.len() as u64
        || bytes.read_exact_at(0, &mut signature).is_err()
        || signature != CFB_SIGNATURE
    {
        return Ok(());
    }
    let compound = cfb_bytes_fat_is_bounded(bytes)
        .then(|| cfb::CompoundFile::open(reader()).ok())
        .flatten()
        .ok_or_else(|| {
            Error::Zip("not an OOXML package: damaged compound file container".to_string())
        })?;
    if !compound.is_stream("/EncryptionInfo") {
        return Err(Error::Zip(
            "not an OOXML package: legacy compound file without EncryptionInfo (for example .xls)"
                .to_string(),
        ));
    }
    #[cfg(feature = "encryption")]
    let error = Error::FileEncrypted;
    #[cfg(not(feature = "encryption"))]
    let error = Error::UnsupportedEncryption("this build has no encryption support".to_string());
    Err(error)
}

/// Package metadata and the workbook part, with references to fixed parts
/// already rewritten to their canonical names.
pub(super) struct PackageParts {
    /// Every ZIP entry name.
    pub(super) package_paths: HashSet<String>,
    pub(super) fixed_parts: FixedPartNames,
    pub(super) format: WorkbookFormat,
    pub(super) content_types: ContentTypes,
    pub(super) package_rels: Relationships,
    pub(super) workbook_xml: WorkbookXml,
    /// Source bytes of the workbook part, for passthrough while its typed
    /// owner remains unchanged.
    pub(super) raw_workbook_xml: Vec<u8>,
    pub(super) workbook_rels: Relationships,
}

/// Validate the entry names, then read the content types, both relationship
/// parts and the workbook part.
pub(super) fn read_package_parts<A: ArchiveAccess>(
    archive: &mut A,
    context: &mut OpenContext<'_>,
) -> Result<PackageParts> {
    // Validate entry names before any part is read. Names that differ
    // only by case are rejected here, so each fixed part has at most one
    // entry under ASCII case folding.
    let package_paths: HashSet<String> = archive.entry_names().into_iter().collect();
    validate_package_part_names(&package_paths)?;
    let fixed_parts = FixedPartNames::new(&package_paths);

    let content_types_path = fixed_parts.entry("[Content_Types].xml");
    let mut content_types: ContentTypes = read_xml_part(archive, &content_types_path)?;
    context.known_paths.insert(content_types_path);

    // Infer the workbook format from the content type of xl/workbook.xml.
    let format = content_types
        .overrides
        .iter()
        .find(|o| o.part_name.eq_ignore_ascii_case("/xl/workbook.xml"))
        .and_then(|o| WorkbookFormat::from_content_type(&o.content_type))
        .unwrap_or_default();

    let package_rels_path = fixed_parts.entry("_rels/.rels");
    let mut package_rels: Relationships = read_xml_part(archive, &package_rels_path)?;
    context.known_paths.insert(package_rels_path);

    let workbook_path = fixed_parts.entry("xl/workbook.xml");
    let Some(raw_workbook_xml) = read_optional_bytes_part(archive, &workbook_path)? else {
        // Prefer the reason: a workbook part under another name.
        validate_fixed_part_relationships(&package_rels, &default_relationships(), &package_paths)?;
        let target = find_relationship(&package_rels, rel_types::OFFICE_DOCUMENT)
            .map_or(workbook_path, |relationship| {
                resolve_relationship_target("", &relationship.target)
            });
        return Err(missing_part(&target, "_rels/.rels"));
    };
    let workbook_xml = parse_source_part(
        &raw_workbook_xml,
        sheetkit_xml::workbook::parse_workbook_xml,
    )?;
    context.known_paths.insert(workbook_path);

    let workbook_rels_path = fixed_parts.entry("xl/_rels/workbook.xml.rels");
    let mut workbook_rels: Relationships = read_xml_entry(archive, &workbook_rels_path)?
        .ok_or_else(|| missing_part(&workbook_rels_path, "xl/workbook.xml"))??;
    context.known_paths.insert(workbook_rels_path);

    validate_fixed_part_relationships(&package_rels, &workbook_rels, &package_paths)?;
    // Saves write fixed parts under their canonical names, so references
    // that named a case variant are rewritten to match.
    fixed_parts.canonicalize_references(&mut content_types, &mut package_rels, &mut workbook_rels);

    Ok(PackageParts {
        package_paths,
        fixed_parts,
        format,
        content_types,
        package_rels,
        workbook_xml,
        raw_workbook_xml,
        workbook_rels,
    })
}

/// Whether a relationship resolves inside the package: its TargetMode
/// attribute is absent or explicitly "Internal".
pub(super) fn relationship_target_is_internal(relationship: &Relationship) -> bool {
    matches!(relationship.target_mode.as_deref(), None | Some("Internal"))
}

/// Reject ZIP entry names that are not OPC part names (traversal segments,
/// absolute or drive paths, backslashes, control characters) and part names
/// that differ only by ASCII case. OPC part names are case-insensitive, so
/// such entries alias one logical part.
fn validate_package_part_names(package_paths: &HashSet<String>) -> Result<()> {
    let mut folded = HashSet::with_capacity(package_paths.len());
    for path in package_paths {
        if !crate::workbook_paths::is_valid_package_entry_name(path) {
            return Err(Error::InvalidArgument(format!(
                "package entry name is not a valid part name: {path:?}"
            )));
        }
        if !folded.insert(path.to_ascii_lowercase()) {
            return Err(Error::InvalidArgument(format!(
                "package part names differ only by case: {path}"
            )));
        }
    }
    Ok(())
}

/// Part names that SheetKit reads at fixed locations rather than through a
/// relationship. OPC part names compare case-insensitively, so these parts
/// are found under any letter case; every other part is resolved exactly.
const FIXED_PART_NAMES: [&str; 10] = [
    "[Content_Types].xml",
    "_rels/.rels",
    "xl/workbook.xml",
    "xl/_rels/workbook.xml.rels",
    "xl/styles.xml",
    "xl/sharedStrings.xml",
    "xl/theme/theme1.xml",
    "docProps/core.xml",
    "docProps/app.xml",
    "docProps/custom.xml",
];

/// Entry names of the fixed parts that a package stores under a different
/// letter case than the canonical name. Built after
/// `validate_package_part_names` has rejected names that differ only by
/// case, so each canonical name has at most one entry.
pub(super) struct FixedPartNames {
    variants: HashMap<&'static str, String>,
}

impl FixedPartNames {
    fn new(package_paths: &HashSet<String>) -> Self {
        let mut variants = HashMap::new();
        for path in package_paths {
            if let Some(canonical) = FIXED_PART_NAMES
                .iter()
                .find(|canonical| path.eq_ignore_ascii_case(canonical))
            {
                if path != canonical {
                    variants.insert(*canonical, path.clone());
                }
            }
        }
        Self { variants }
    }

    /// Entry name to read the fixed part `canonical` from. The canonical
    /// name itself when the package stores no case variant.
    pub(super) fn entry(&self, canonical: &'static str) -> String {
        self.variants
            .get(canonical)
            .cloned()
            .unwrap_or_else(|| canonical.to_string())
    }

    /// Canonical name of the fixed part stored under the case variant
    /// `entry`, or `None` when `entry` is not such a variant.
    pub(super) fn canonical(&self, entry: &str) -> Option<&'static str> {
        self.variants
            .iter()
            .find(|(_, variant)| variant.as_str() == entry)
            .map(|(canonical, _)| *canonical)
    }

    /// Rewrite content-type overrides and package or workbook relationship
    /// targets that name a fixed part stored under a case variant, so they
    /// match the canonical name that saves write. References to other
    /// parts, and to fixed parts stored under their canonical name, are
    /// left unchanged.
    fn canonicalize_references(
        &self,
        content_types: &mut ContentTypes,
        package_rels: &mut Relationships,
        workbook_rels: &mut Relationships,
    ) {
        if self.variants.is_empty() {
            return;
        }
        let canonical_for = |path: &str| {
            self.variants
                .keys()
                .copied()
                .find(|canonical| path.eq_ignore_ascii_case(canonical) && path != *canonical)
        };
        for entry in &mut content_types.overrides {
            if let Some(canonical) = canonical_for(entry.part_name.trim_start_matches('/')) {
                entry.part_name = format!("/{canonical}");
            }
        }
        for (source, relationships) in [("", package_rels), ("xl/workbook.xml", workbook_rels)] {
            for relationship in &mut relationships.relationships {
                if !relationship_target_is_internal(relationship) {
                    continue;
                }
                let resolved = resolve_relationship_target(source, &relationship.target);
                let Some(canonical) = canonical_for(&resolved) else {
                    continue;
                };
                let source_dir = source.rsplit_once('/').map_or("", |(dir, _)| dir);
                relationship.target = if relationship.target.starts_with('/') {
                    format!("/{canonical}")
                } else if source_dir.is_empty() {
                    canonical.to_string()
                } else if let Some(relative) = canonical
                    .strip_prefix(source_dir)
                    .and_then(|rest| rest.strip_prefix('/'))
                {
                    relative.to_string()
                } else {
                    format!("/{canonical}")
                };
            }
        }
    }
}

/// Reject a package whose relationships point the workbook, styles, shared
/// strings or theme at a different existing part than the fixed name that
/// SheetKit reads, which would make SheetKit read other content than a
/// relationship-following consumer. A target naming the fixed part under
/// another letter case names the same part. Dangling and external targets
/// name no alternative content and are left alone.
fn validate_fixed_part_relationships(
    package_rels: &Relationships,
    workbook_rels: &Relationships,
    package_paths: &HashSet<String>,
) -> Result<()> {
    let folded: HashSet<String> = package_paths
        .iter()
        .map(|path| path.to_ascii_lowercase())
        .collect();
    let checks = [
        (
            "",
            package_rels,
            rel_types::OFFICE_DOCUMENT,
            "xl/workbook.xml",
        ),
        (
            "xl/workbook.xml",
            workbook_rels,
            rel_types::STYLES,
            "xl/styles.xml",
        ),
        (
            "xl/workbook.xml",
            workbook_rels,
            rel_types::SHARED_STRINGS,
            "xl/sharedStrings.xml",
        ),
        (
            "xl/workbook.xml",
            workbook_rels,
            rel_types::THEME,
            "xl/theme/theme1.xml",
        ),
    ];
    for (source, relationships, rel_type, fixed) in checks {
        for relationship in relationships
            .relationships
            .iter()
            .filter(|relationship| relationship.rel_type == rel_type)
        {
            if !relationship_target_is_internal(relationship) {
                continue;
            }
            let target =
                resolve_relationship_target(source, &relationship.target).to_ascii_lowercase();
            if !target.eq_ignore_ascii_case(fixed) && folded.contains(&target) {
                return Err(Error::InvalidArgument(format!(
                    "relationship {} targets {target}, but this part must be {fixed}",
                    relationship.id
                )));
            }
        }
    }
    Ok(())
}
