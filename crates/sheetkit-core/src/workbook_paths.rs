use std::collections::HashMap;

use sheetkit_xml::relationships::{rel_types, Relationship, Relationships};
use sheetkit_xml::workbook::WorkbookXml;

const TRANSITIONAL_RELATIONSHIPS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const STRICT_RELATIONSHIPS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
const MICROSOFT_RELATIONSHIPS: &str = "http://schemas.microsoft.com/office/2006/relationships/";

/// What the part behind a `<sheet>` entry of the workbook is.
///
/// Every kind except [`SheetKind::Worksheet`] is opaque: the sheet keeps its
/// place in the workbook and its part is written back unchanged, but its
/// content cannot be read or edited.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SheetKind {
    Worksheet,
    ChartSheet,
    DialogSheet,
    /// Excel 4 macro sheet, in either of its two relationship types.
    MacroSheet,
}

impl SheetKind {
    /// Kind of the part that a workbook relationship of `rel_type` names, or
    /// `None` when it does not name a sheet.
    fn from_relationship_type(rel_type: &str) -> Option<Self> {
        if rel_type == rel_types::WORKSHEET {
            return Some(Self::Worksheet);
        }
        if let Some(name) = rel_type.strip_prefix(MICROSOFT_RELATIONSHIPS) {
            return matches!(name, "xlMacrosheet" | "xlIntlMacrosheet").then_some(Self::MacroSheet);
        }
        let name = rel_type
            .strip_prefix(TRANSITIONAL_RELATIONSHIPS)
            .or_else(|| rel_type.strip_prefix(STRICT_RELATIONSHIPS))?;
        match name {
            "chartsheet" => Some(Self::ChartSheet),
            "dialogsheet" => Some(Self::DialogSheet),
            "macrosheet" => Some(Self::MacroSheet),
            _ => None,
        }
    }

    /// Name of the kind for error messages.
    pub(crate) fn label(self) -> &'static str {
        match self {
            Self::Worksheet => "worksheet",
            Self::ChartSheet => "chart sheet",
            Self::DialogSheet => "dialog sheet",
            Self::MacroSheet => "macro sheet",
        }
    }
}

/// The relationship and kind of every sheet in workbook order; `None` for a
/// sheet without a relationship to a sheet part.
///
/// Reads the relationships once. When an id occurs several times, the first
/// worksheet relationship with it wins, then the first one to another sheet
/// kind.
pub(crate) fn sheet_relationships<'r>(
    workbook_xml: &WorkbookXml,
    workbook_rels: &'r Relationships,
) -> Vec<Option<(&'r Relationship, SheetKind)>> {
    let mut by_id: HashMap<&str, (&Relationship, SheetKind)> = HashMap::new();
    for relationship in &workbook_rels.relationships {
        let Some(kind) = SheetKind::from_relationship_type(&relationship.rel_type) else {
            continue;
        };
        let entry = by_id
            .entry(&relationship.id)
            .or_insert((relationship, kind));
        if kind == SheetKind::Worksheet && entry.1 != SheetKind::Worksheet {
            *entry = (relationship, kind);
        }
    }
    workbook_xml
        .sheets
        .sheets
        .iter()
        .map(|sheet| by_id.get(sheet.r_id.as_str()).copied())
        .collect()
}

/// Longest part name, in bytes, that a save reuses from a relationship
/// target. Longer targets get a freshly allocated part name instead.
pub(crate) const MAX_REUSED_PART_NAME_BYTES: usize = 1024;

/// Create an empty relationships container.
pub(crate) fn default_relationships() -> Relationships {
    Relationships {
        xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
        relationships: vec![],
    }
}

/// The number in `path` when it reads `{prefix}{number}{suffix}`.
pub(crate) fn part_number(path: &str, prefix: &str, suffix: &str) -> Option<usize> {
    let digits = path.strip_prefix(prefix)?.strip_suffix(suffix)?;
    let is_plain = digits == "0" || !digits.starts_with(['0', '+']);
    digits.parse().ok().filter(|_| is_plain)
}

/// Resolve a relationship target against the source part path.
///
/// Both arguments are OOXML package-internal paths (e.g. `xl/workbook.xml`).
pub(crate) fn resolve_relationship_target(source_part: &str, target: &str) -> String {
    if target.starts_with('/') {
        return target.trim_start_matches('/').to_string();
    }

    let base_dir = source_part
        .rsplit_once('/')
        .map(|(dir, _)| dir)
        .unwrap_or_default();
    let mut parts: Vec<&str> = if base_dir.is_empty() {
        vec![]
    } else {
        base_dir.split('/').collect()
    };

    for seg in target.split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            _ => parts.push(seg),
        }
    }

    parts.join("/")
}

/// Whether a ZIP entry name is a package-relative OPC part name.
///
/// Rejects empty names, a leading `/`, empty, `.` or `..` segments,
/// backslashes, colons and control characters. One trailing `/` (a ZIP
/// directory entry) is accepted.
pub(crate) fn is_valid_package_entry_name(name: &str) -> bool {
    let body = name.strip_suffix('/').unwrap_or(name);
    !body.is_empty()
        && !body.starts_with('/')
        && !body
            .chars()
            .any(|ch| ch == '\\' || ch == ':' || ch.is_control())
        && body
            .split('/')
            .all(|segment| !matches!(segment, "" | "." | ".."))
}

/// Get the `.rels` part path for a package part.
pub(crate) fn relationship_part_path(part_path: &str) -> String {
    let normalized = part_path.trim_start_matches('/');
    let (dir, file) = normalized.rsplit_once('/').unwrap_or(("", normalized));
    if dir.is_empty() {
        format!("_rels/{file}.rels")
    } else {
        format!("{dir}/_rels/{file}.rels")
    }
}

/// Build a relative relationship target from `source_part` to `target_part`.
pub(crate) fn relative_relationship_target(source_part: &str, target_part: &str) -> String {
    let source_dir = source_part
        .trim_start_matches('/')
        .rsplit_once('/')
        .map(|(dir, _)| dir)
        .unwrap_or_default();
    let source_parts: Vec<&str> = if source_dir.is_empty() {
        vec![]
    } else {
        source_dir.split('/').collect()
    };
    let target_parts: Vec<&str> = target_part.trim_start_matches('/').split('/').collect();

    let mut common = 0usize;
    while common < source_parts.len()
        && common < target_parts.len()
        && source_parts[common] == target_parts[common]
    {
        common += 1;
    }

    let mut rel_parts: Vec<String> = Vec::new();
    for _ in 0..(source_parts.len() - common) {
        rel_parts.push("..".to_string());
    }
    rel_parts.extend(target_parts[common..].iter().map(|s| s.to_string()));

    if rel_parts.is_empty() {
        ".".to_string()
    } else {
        rel_parts.join("/")
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_resolve_relationship_target() {
        assert_eq!(
            resolve_relationship_target("xl/workbook.xml", "worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
        assert_eq!(
            resolve_relationship_target("xl/worksheets/sheet1.xml", "../drawings/drawing1.xml"),
            "xl/drawings/drawing1.xml"
        );
    }

    #[test]
    fn test_relationship_part_path() {
        assert_eq!(
            relationship_part_path("xl/worksheets/sheet1.xml"),
            "xl/worksheets/_rels/sheet1.xml.rels"
        );
        assert_eq!(
            relationship_part_path("xl/drawings/drawing3.xml"),
            "xl/drawings/_rels/drawing3.xml.rels"
        );
    }

    #[test]
    fn test_is_valid_package_entry_name() {
        for name in [
            "[Content_Types].xml",
            "xl/worksheets/sheet1.xml",
            "xl/",
            "xl/media/caf\u{e9}.bin",
            "customXml/item 1.xml",
        ] {
            assert!(is_valid_package_entry_name(name), "{name:?}");
        }
        for name in [
            "",
            "/",
            "/xl/workbook.xml",
            "../evil.txt",
            "xl/../evil.txt",
            "xl/./evil.txt",
            "xl//evil.txt",
            "xl/evil.txt//",
            "xl\\evil.txt",
            "C:/evil.txt",
            "xl/a\0b.bin",
            "xl/a\u{7f}b.bin",
        ] {
            assert!(!is_valid_package_entry_name(name), "{name:?}");
        }
    }

    #[test]
    fn test_relative_relationship_target() {
        assert_eq!(
            relative_relationship_target("xl/worksheets/sheet1.xml", "xl/drawings/drawing1.xml"),
            "../drawings/drawing1.xml"
        );
        assert_eq!(
            relative_relationship_target("xl/drawings/drawing1.xml", "xl/charts/chart1.xml"),
            "../charts/chart1.xml"
        );
    }
}
