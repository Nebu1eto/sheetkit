//! Hyperlink management for worksheet cells.
//!
//! Provides types and functions for setting, getting, and deleting hyperlinks
//! on individual cells. Supports external URLs, internal sheet references,
//! and email (mailto) links.
//!
//! # Target policy
//!
//! [`set_cell_hyperlink`] writes any well-formed target, including
//! `file:` URLs, UNC paths, and custom protocol handlers, because SheetKit
//! cannot know the caller's intent. Such targets can leak Windows
//! credentials or start local programs when a user clicks the link. When
//! targets come from untrusted input, check them with a
//! [`HyperlinkPolicy`] (for example [`HyperlinkPolicy::web`]) first.

use sheetkit_xml::relationships::{rel_types, Relationship, Relationships};
use sheetkit_xml::worksheet::{Hyperlink, Hyperlinks, WorksheetXml};

use std::collections::HashSet;

use sheetkit_xml::cell_ref::parse_a1_reference;

use crate::error::{Error, Result};
use crate::utils::cell_ref::coordinates_to_cell_name;

mod index;

pub(crate) use index::HyperlinkIndex;
#[cfg(test)]
pub(crate) use index::VISITED;

/// Maximum length, in UTF-16 code units, of a hyperlink target or internal
/// location. Office limits the `location` attribute to 2084 characters
/// (MS-OI29500 Part 1, 18.3.1.47); external targets use the same bound.
pub const MAX_HYPERLINK_TARGET_LEN: usize = 2084;

/// Maximum length, in UTF-16 code units, of hyperlink display text
/// (Office limit for the `display` attribute, MS-OI29500 Part 1, 18.3.1.47).
pub const MAX_HYPERLINK_DISPLAY_LEN: usize = 2084;

/// Maximum length, in UTF-16 code units, of a hyperlink tooltip
/// (Office limit for the `tooltip` attribute, MS-OI29500 Part 1, 18.3.1.47).
pub const MAX_HYPERLINK_TOOLTIP_LEN: usize = 255;

/// Type of hyperlink target.
#[derive(Debug, Clone, PartialEq)]
pub enum HyperlinkType {
    /// External URL (e.g., `https://example.com` or `file:///path`).
    ///
    /// Any scheme is accepted; see [`HyperlinkPolicy`] for untrusted input.
    External(String),
    /// Internal sheet reference (e.g., "Sheet2!A1").
    Internal(String),
    /// Email link (e.g., "mailto:user@example.com"). The target must start
    /// with `mailto:` (ASCII case-insensitive).
    Email(String),
}

/// Opt-in allowlist for hyperlink targets that come from untrusted input.
///
/// [`HyperlinkPolicy::check`] accepts an external or email target only when
/// it starts with an RFC 3986 scheme listed in `allowed_schemes`, so UNC
/// paths, relative paths, and unlisted schemes such as `file:`,
/// `javascript:`, or `ms-excel:` are rejected. Internal locations are
/// accepted only when they cannot name another workbook (no `[`, `]`, `\`,
/// or `/`). Call it before [`crate::workbook::Workbook::set_cell_hyperlink`];
/// the Node.js binding applies the same check through the optional
/// `policy` argument of `setCellHyperlink`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct HyperlinkPolicy {
    /// Allowed URI schemes without the trailing `:`, compared ASCII
    /// case-insensitively.
    pub allowed_schemes: Vec<String>,
}

impl HyperlinkPolicy {
    /// Policy that allows only `http`, `https`, and `mailto` targets.
    pub fn web() -> Self {
        Self {
            allowed_schemes: vec!["http".into(), "https".into(), "mailto".into()],
        }
    }

    /// Check `link` against this policy.
    ///
    /// Returns [`Error::InvalidArgument`] when the target has no scheme, its
    /// scheme is not allowed, or an internal location names another workbook.
    pub fn check(&self, link: &HyperlinkType) -> Result<()> {
        match link {
            HyperlinkType::External(target) | HyperlinkType::Email(target) => {
                let scheme = uri_scheme(target).ok_or_else(|| {
                    Error::InvalidArgument(
                        "hyperlink target has no URI scheme, which the hyperlink policy requires"
                            .to_string(),
                    )
                })?;
                if self
                    .allowed_schemes
                    .iter()
                    .any(|allowed| allowed.eq_ignore_ascii_case(scheme))
                {
                    Ok(())
                } else {
                    Err(Error::InvalidArgument(
                        "hyperlink target scheme is not allowed by the hyperlink policy"
                            .to_string(),
                    ))
                }
            }
            HyperlinkType::Internal(location) => {
                if location.contains(['[', ']', '\\', '/']) {
                    Err(Error::InvalidArgument(
                        "internal hyperlink location references another workbook, which the hyperlink policy rejects"
                            .to_string(),
                    ))
                } else {
                    Ok(())
                }
            }
        }
    }
}

/// Return the RFC 3986 scheme of `target`, or `None` when it has none.
fn uri_scheme(target: &str) -> Option<&str> {
    let (scheme, _) = target.split_once(':')?;
    let mut bytes = scheme.bytes();
    let first = bytes.next()?;
    let valid = first.is_ascii_alphabetic()
        && bytes.all(|byte| byte.is_ascii_alphanumeric() || matches!(byte, b'+' | b'-' | b'.'));
    valid.then_some(scheme)
}

/// Hyperlink information returned by get operations.
#[derive(Debug, Clone, PartialEq)]
pub struct HyperlinkInfo {
    /// The hyperlink target.
    pub link_type: HyperlinkType,
    /// Optional display text.
    pub display: Option<String>,
    /// Optional tooltip text.
    pub tooltip: Option<String>,
}

/// Set a hyperlink on a cell.
///
/// For external URLs and email links, a relationship entry is created in the
/// worksheet `.rels` file with `TargetMode="External"`. For internal sheet
/// references, only the `location` attribute is set on the hyperlink element
/// (no relationship is needed).
///
/// If a hyperlink already exists on the cell, it is replaced, whatever
/// spelling of the reference it was stored under.
///
/// `cell` is an A1 reference (`"B2"`) or a range from its top-left to its
/// bottom-right cell (`"B2:C3"`). Letter case, absolute markers, and leading
/// zeros in the row are accepted and normalized, so `"b2"`, `"$B$2"`, and
/// `"$b2:c$3"` are stored as `"B2"` and `"B2:C3"`. Returns
/// [`Error::InvalidCellReference`] for any other reference, including a range
/// in any other corner order, and [`Error::InvalidArgument`] when the target is empty,
/// longer than [`MAX_HYPERLINK_TARGET_LEN`], or an external or email target
/// contains control characters, when an email target does not start with
/// `mailto:`, or when the display text or tooltip exceeds
/// [`MAX_HYPERLINK_DISPLAY_LEN`] or [`MAX_HYPERLINK_TOOLTIP_LEN`]. No
/// scheme policy is applied; see [`HyperlinkPolicy`].
pub fn set_cell_hyperlink(
    ws: &mut WorksheetXml,
    rels: &mut Relationships,
    cell: &str,
    link: &HyperlinkType,
    display: Option<&str>,
    tooltip: Option<&str>,
) -> Result<()> {
    let link = validate_hyperlink(cell, link, display, tooltip)?;
    write_hyperlinks(ws, rels, vec![link]);
    Ok(())
}

/// One link for [`set_cell_hyperlinks`]: the cell or range, the target, the
/// optional display text, and the optional tooltip.
pub type CellHyperlink<'a> = (&'a str, HyperlinkType, Option<&'a str>, Option<&'a str>);

/// Set several hyperlinks.
///
/// The result is the same as calling [`set_cell_hyperlink`] for each entry in
/// order, so the last entry for a cell wins. The existing links are read only
/// once, which makes this much faster for many links. All entries are
/// validated first; on an error the worksheet is unchanged.
pub fn set_cell_hyperlinks(
    ws: &mut WorksheetXml,
    rels: &mut Relationships,
    links: &[CellHyperlink<'_>],
) -> Result<()> {
    let links = validate_hyperlinks(links)?;
    write_hyperlinks(ws, rels, links);
    Ok(())
}

/// A hyperlink that passed [`validate_hyperlink`].
pub(crate) struct ValidHyperlink<'a> {
    pub(crate) key: HyperlinkRefKey,
    /// Canonical form of the reference.
    reference: String,
    link: &'a HyperlinkType,
    display: Option<&'a str>,
    tooltip: Option<&'a str>,
}

/// Validate every entry of a [`set_cell_hyperlinks`] call.
pub(crate) fn validate_hyperlinks<'a>(
    links: &'a [CellHyperlink<'a>],
) -> Result<Vec<ValidHyperlink<'a>>> {
    links
        .iter()
        .map(|(cell, link, display, tooltip)| validate_hyperlink(cell, link, *display, *tooltip))
        .collect()
}

/// Replace the links on the cells and ranges of `links` with `links`. The
/// last entry for a reference wins. Reads all links; [`HyperlinkIndex::write`]
/// gives the same result without.
pub(crate) fn write_hyperlinks(
    ws: &mut WorksheetXml,
    rels: &mut Relationships,
    links: Vec<ValidHyperlink<'_>>,
) {
    // Sorted by reference, then position, so that the last entry for a
    // reference ends its run.
    let mut keys: Vec<(HyperlinkRefKey, usize)> = links
        .iter()
        .enumerate()
        .map(|(index, link)| (link.key, index))
        .collect();
    keys.sort_unstable();
    let is_last = |link: &ValidHyperlink<'_>, index: usize| {
        let end = keys.partition_point(|(key, _)| *key <= link.key);
        keys[..end].last() == Some(&(link.key, index))
    };
    let links: Vec<_> = links
        .iter()
        .enumerate()
        .filter(|(index, link)| is_last(link, *index))
        .map(|(_, link)| link)
        .collect();
    if links.is_empty() {
        return;
    }

    let targets = links
        .iter()
        .filter(|link| !matches!(link.link, HyperlinkType::Internal(_)))
        .count();
    let mut rel_ids = unused_rel_ids(ws, rels, targets).into_iter();
    remove_hyperlinks(ws, rels, |stored| {
        hyperlink_ref_key(stored)
            .is_ok_and(|key| keys.binary_search_by(|(known, _)| known.cmp(&key)).is_ok())
    });

    let hyperlinks = ws
        .hyperlinks
        .get_or_insert_with(|| Hyperlinks { hyperlinks: vec![] });
    for link in links {
        let (r_id, location) = match link.link {
            HyperlinkType::External(url) | HyperlinkType::Email(url) => {
                let id = rel_ids.next();
                rels.relationships.extend(id.clone().map(|id| Relationship {
                    id,
                    rel_type: rel_types::HYPERLINK.to_string(),
                    target: url.clone(),
                    target_mode: Some("External".to_string()),
                }));
                (id, None)
            }
            HyperlinkType::Internal(location) => (None, Some(location.clone())),
        };
        hyperlinks.hyperlinks.push(Hyperlink {
            reference: link.reference.clone(),
            r_id,
            location,
            display: link.display.map(str::to_string),
            tooltip: link.tooltip.map(str::to_string),
        });
    }
}

/// Validate the reference, target, and text of a hyperlink before writing.
pub(crate) fn validate_hyperlink<'a>(
    cell: &str,
    link: &'a HyperlinkType,
    display: Option<&'a str>,
    tooltip: Option<&'a str>,
) -> Result<ValidHyperlink<'a>> {
    let (key, reference) = validate_hyperlink_ref(cell)?;
    let target = match link {
        HyperlinkType::External(target)
        | HyperlinkType::Email(target)
        | HyperlinkType::Internal(target) => target,
    };
    if target.is_empty() {
        return Err(Error::InvalidArgument(
            "hyperlink target must not be empty".to_string(),
        ));
    }
    check_utf16_len("hyperlink target", target, MAX_HYPERLINK_TARGET_LEN)?;
    if let Some(display) = display {
        check_utf16_len("hyperlink display text", display, MAX_HYPERLINK_DISPLAY_LEN)?;
    }
    if let Some(tooltip) = tooltip {
        check_utf16_len("hyperlink tooltip", tooltip, MAX_HYPERLINK_TOOLTIP_LEN)?;
    }
    match link {
        HyperlinkType::External(target) | HyperlinkType::Email(target)
            if target.chars().any(char::is_control) =>
        {
            Err(Error::InvalidArgument(
                "hyperlink target must not contain control characters".to_string(),
            ))
        }
        HyperlinkType::Email(target) if !is_mailto(target) => Err(Error::InvalidArgument(
            "email hyperlink target must start with mailto:".to_string(),
        )),
        _ => Ok(ValidHyperlink {
            key,
            reference,
            link,
            display,
            tooltip,
        }),
    }
}

/// Whether `target` has the `mailto` scheme, in any letter case.
fn is_mailto(target: &str) -> bool {
    uri_scheme(target).is_some_and(|scheme| scheme.eq_ignore_ascii_case("mailto"))
}

/// Coordinates of a hyperlink reference: a cell, or a range's two corners.
pub(crate) type HyperlinkRefKey = ((u32, u32), Option<(u32, u32)>);

/// Parses a hyperlink reference into its coordinates, accepting any A1
/// spelling and either corner order.
pub(crate) fn hyperlink_ref_key(reference: &str) -> std::result::Result<HyperlinkRefKey, String> {
    let cell = |part: &str| {
        parse_a1_reference(part)
            .map(|parsed| (parsed.column(), parsed.row()))
            .map_err(|error| error.to_string())
    };
    match reference.split_once(':') {
        None => Ok((cell(reference)?, None)),
        Some((first, last)) => Ok((cell(first)?, Some(cell(last)?))),
    }
}

/// Accept an A1 cell reference or a top-left to bottom-right range and
/// return its coordinates and its spelling in uppercase, without absolute
/// markers or leading row zeros.
fn validate_hyperlink_ref(cell: &str) -> Result<(HyperlinkRefKey, String)> {
    let key = hyperlink_ref_key(cell).map_err(|error| {
        Error::InvalidCellReference(format!("invalid hyperlink cell reference: {error}"))
    })?;
    let name = |(col, row): (u32, u32)| coordinates_to_cell_name(col, row);
    let (first, last) = key;
    let Some(last) = last else {
        return Ok((key, name(first)?));
    };
    if last.0 < first.0 || last.1 < first.1 {
        return Err(Error::InvalidCellReference(
            "hyperlink range must run from top-left to bottom-right".to_string(),
        ));
    }
    Ok((key, format!("{}:{}", name(first)?, name(last)?)))
}

/// Returns a matcher for stored hyperlink references that denote the same
/// cell or range as `cell`. References that do not parse, on either side,
/// match only when the strings are equal.
fn hyperlink_ref_matcher(cell: &str) -> impl Fn(&str) -> bool + '_ {
    let target = hyperlink_ref_key(cell).ok();
    move |stored: &str| {
        stored == cell
            || target.is_some_and(|target| hyperlink_ref_key(stored).is_ok_and(|key| key == target))
    }
}

/// Reject `value` when its UTF-16 length exceeds `max`.
fn check_utf16_len(what: &str, value: &str, max: usize) -> Result<()> {
    // UTF-16 length never exceeds UTF-8 length, so short values skip counting.
    if value.len() <= max || value.encode_utf16().count() <= max {
        return Ok(());
    }
    Err(Error::InvalidArgument(format!(
        "{what} exceeds {max} UTF-16 code units"
    )))
}

/// Get hyperlink information for a cell.
///
/// Returns `None` if the cell has no hyperlink. `cell` matches a stored
/// reference that denotes the same cell or range in any A1 spelling, so
/// `"b2"` and `"$B$2"` find a link stored as `"B2"`.
///
/// Excel may store the part of a URL after `#` as the link's `location`. The
/// returned target then is the whole URL, `target#location`. A target with
/// the `mailto` scheme, in any letter case, is an [`HyperlinkType::Email`].
pub fn get_cell_hyperlink(
    ws: &WorksheetXml,
    rels: &Relationships,
    cell: &str,
) -> Result<Option<HyperlinkInfo>> {
    let hyperlinks = match &ws.hyperlinks {
        Some(h) => h,
        None => return Ok(None),
    };

    let matches = hyperlink_ref_matcher(cell);
    let hl = match hyperlinks.hyperlinks.iter().find(|h| matches(&h.reference)) {
        Some(h) => h,
        None => return Ok(None),
    };

    Ok(describe_link(hl, |rid| {
        rels.relationships.iter().find(|r| r.id == *rid)
    }))
}

/// What a stored link shows, or `None` when it has neither a relationship nor
/// a location. `relationship` finds the one with an ID.
fn describe_link<'r>(
    hl: &Hyperlink,
    relationship: impl FnOnce(&str) -> Option<&'r Relationship>,
) -> Option<HyperlinkInfo> {
    let link_type = if let Some(ref rid) = hl.r_id {
        // Look up the relationship target.
        match relationship(rid) {
            Some(r) => {
                let mut target = r.target.clone();
                if let Some(location) = hl.location.as_deref().filter(|l| !l.is_empty()) {
                    let fragment = format!("#{location}");
                    if !target.ends_with(&fragment) {
                        target.push_str(&fragment);
                    }
                }
                if is_mailto(&target) {
                    HyperlinkType::Email(target)
                } else {
                    HyperlinkType::External(target)
                }
            }
            None => {
                // Relationship not found; treat as external with empty target.
                HyperlinkType::External(String::new())
            }
        }
    } else {
        HyperlinkType::Internal(hl.location.clone()?)
    };

    Some(HyperlinkInfo {
        link_type,
        display: hl.display.clone(),
        tooltip: hl.tooltip.clone(),
    })
}

/// Delete a hyperlink from a cell.
///
/// Removes every hyperlink element whose reference denotes the same cell or
/// range as `cell` in any A1 spelling. A hyperlink relationship it
/// referenced is removed only when no remaining hyperlink still references
/// it; relationships of other types are never removed.
pub fn delete_cell_hyperlink(
    ws: &mut WorksheetXml,
    rels: &mut Relationships,
    cell: &str,
) -> Result<()> {
    remove_hyperlinks(ws, rels, hyperlink_ref_matcher(cell));
    Ok(())
}

/// Remove the hyperlinks whose stored reference `matches`, and the hyperlink
/// relationships that only they used.
fn remove_hyperlinks(
    ws: &mut WorksheetXml,
    rels: &mut Relationships,
    matches: impl Fn(&str) -> bool,
) {
    let Some(hyperlinks) = &mut ws.hyperlinks else {
        return;
    };
    let removed: Vec<Hyperlink> = hyperlinks
        .hyperlinks
        .extract_if(.., |h| matches(&h.reference))
        .collect();

    let mut orphaned: HashSet<&str> = removed.iter().filter_map(|h| h.r_id.as_deref()).collect();
    if !orphaned.is_empty() {
        for hyperlink in &hyperlinks.hyperlinks {
            if let Some(rid) = &hyperlink.r_id {
                orphaned.remove(rid.as_str());
            }
        }
        rels.relationships
            .retain(|r| !(orphaned.contains(r.id.as_str()) && r.rel_type == rel_types::HYPERLINK));
    }

    // If no hyperlinks remain, remove the container.
    if hyperlinks.hyperlinks.is_empty() {
        ws.hyperlinks = None;
    }
}

/// Return the `count` lowest unused `rId{n}` (n >= 1) for a worksheet rels
/// collection.
///
/// IDs used by existing relationships and by hyperlink `r:id` references in
/// the worksheet (including dangling ones) are skipped.
fn unused_rel_ids(ws: &WorksheetXml, rels: &Relationships, count: usize) -> Vec<String> {
    if count == 0 {
        return Vec::new();
    }
    let hyperlinks = ws.hyperlinks.as_ref().map_or(&[][..], |h| &h.hyperlinks);
    // At most this many numbers are needed: the used ones and `count` more.
    let candidates = rels.relationships.len() + hyperlinks.len() + count;
    let mut used = vec![false; candidates + 1];
    let ids = rels.relationships.iter().map(|r| r.id.as_str());
    for id in ids.chain(hyperlinks.iter().filter_map(|h| h.r_id.as_deref())) {
        let number = id.strip_prefix("rId").and_then(|n| n.parse::<usize>().ok());
        if let Some(slot) = number.and_then(|n| used.get_mut(n)) {
            *slot = true;
        }
    }
    (1..=candidates)
        .filter(|n| !used[*n])
        .take(count)
        .map(|n| format!("rId{n}"))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;
    use sheetkit_xml::namespaces;

    fn empty_rels() -> Relationships {
        Relationships {
            xmlns: namespaces::PACKAGE_RELATIONSHIPS.to_string(),
            relationships: vec![],
        }
    }

    #[test]
    fn test_set_external_hyperlink() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::External("https://example.com".to_string()),
            None,
            None,
        )
        .unwrap();

        // Hyperlink element should exist.
        let hls = ws.hyperlinks.as_ref().unwrap();
        assert_eq!(hls.hyperlinks.len(), 1);
        assert_eq!(hls.hyperlinks[0].reference, "A1");
        assert!(hls.hyperlinks[0].r_id.is_some());
        assert!(hls.hyperlinks[0].location.is_none());

        // Relationship should exist.
        assert_eq!(rels.relationships.len(), 1);
        assert_eq!(rels.relationships[0].target, "https://example.com");
        assert_eq!(
            rels.relationships[0].target_mode,
            Some("External".to_string())
        );
        assert_eq!(rels.relationships[0].rel_type, rel_types::HYPERLINK);
    }

    #[test]
    fn test_set_internal_hyperlink() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "B2",
            &HyperlinkType::Internal("Sheet2!A1".to_string()),
            None,
            None,
        )
        .unwrap();

        let hls = ws.hyperlinks.as_ref().unwrap();
        assert_eq!(hls.hyperlinks.len(), 1);
        assert_eq!(hls.hyperlinks[0].reference, "B2");
        assert!(hls.hyperlinks[0].r_id.is_none());
        assert_eq!(hls.hyperlinks[0].location, Some("Sheet2!A1".to_string()));

        // No relationship should be created for internal links.
        assert!(rels.relationships.is_empty());
    }

    #[test]
    fn test_set_email_hyperlink() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "C3",
            &HyperlinkType::Email("mailto:user@example.com".to_string()),
            None,
            None,
        )
        .unwrap();

        let hls = ws.hyperlinks.as_ref().unwrap();
        assert_eq!(hls.hyperlinks.len(), 1);
        assert!(hls.hyperlinks[0].r_id.is_some());

        assert_eq!(rels.relationships.len(), 1);
        assert_eq!(rels.relationships[0].target, "mailto:user@example.com");
        assert_eq!(
            rels.relationships[0].target_mode,
            Some("External".to_string())
        );
    }

    #[test]
    fn test_get_hyperlink_external() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::External("https://rust-lang.org".to_string()),
            Some("Rust"),
            Some("Visit Rust"),
        )
        .unwrap();

        let info = get_cell_hyperlink(&ws, &rels, "A1").unwrap().unwrap();
        assert_eq!(
            info.link_type,
            HyperlinkType::External("https://rust-lang.org".to_string())
        );
        assert_eq!(info.display, Some("Rust".to_string()));
        assert_eq!(info.tooltip, Some("Visit Rust".to_string()));
    }

    #[test]
    fn test_get_hyperlink_internal() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "D4",
            &HyperlinkType::Internal("Summary!B10".to_string()),
            Some("Go to Summary"),
            None,
        )
        .unwrap();

        let info = get_cell_hyperlink(&ws, &rels, "D4").unwrap().unwrap();
        assert_eq!(
            info.link_type,
            HyperlinkType::Internal("Summary!B10".to_string())
        );
        assert_eq!(info.display, Some("Go to Summary".to_string()));
        assert!(info.tooltip.is_none());
    }

    #[test]
    fn test_get_hyperlink_email() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::Email("mailto:test@test.com".to_string()),
            None,
            None,
        )
        .unwrap();

        let info = get_cell_hyperlink(&ws, &rels, "A1").unwrap().unwrap();
        assert_eq!(
            info.link_type,
            HyperlinkType::Email("mailto:test@test.com".to_string())
        );
    }

    #[test]
    fn test_delete_hyperlink() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::External("https://example.com".to_string()),
            None,
            None,
        )
        .unwrap();

        assert!(ws.hyperlinks.is_some());
        assert_eq!(rels.relationships.len(), 1);

        delete_cell_hyperlink(&mut ws, &mut rels, "A1").unwrap();

        // Hyperlinks container should be removed when empty.
        assert!(ws.hyperlinks.is_none());
        // Relationship should be cleaned up.
        assert!(rels.relationships.is_empty());
    }

    #[test]
    fn test_delete_internal_hyperlink() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::Internal("Sheet2!A1".to_string()),
            None,
            None,
        )
        .unwrap();

        delete_cell_hyperlink(&mut ws, &mut rels, "A1").unwrap();

        assert!(ws.hyperlinks.is_none());
        assert!(rels.relationships.is_empty());
    }

    #[test]
    fn test_hyperlink_with_display_and_tooltip() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::External("https://example.com".to_string()),
            Some("Click here"),
            Some("Opens example.com"),
        )
        .unwrap();

        let hls = ws.hyperlinks.as_ref().unwrap();
        assert_eq!(hls.hyperlinks[0].display, Some("Click here".to_string()));
        assert_eq!(
            hls.hyperlinks[0].tooltip,
            Some("Opens example.com".to_string())
        );

        let info = get_cell_hyperlink(&ws, &rels, "A1").unwrap().unwrap();
        assert_eq!(info.display, Some("Click here".to_string()));
        assert_eq!(info.tooltip, Some("Opens example.com".to_string()));
    }

    #[test]
    fn test_overwrite_hyperlink() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        // Set first hyperlink.
        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::External("https://old.com".to_string()),
            None,
            None,
        )
        .unwrap();

        // Overwrite with a new hyperlink.
        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::External("https://new.com".to_string()),
            Some("New Link"),
            None,
        )
        .unwrap();

        // Should have only one hyperlink.
        let hls = ws.hyperlinks.as_ref().unwrap();
        assert_eq!(hls.hyperlinks.len(), 1);

        // Should have only one relationship (old one cleaned up).
        assert_eq!(rels.relationships.len(), 1);
        assert_eq!(rels.relationships[0].target, "https://new.com");

        let info = get_cell_hyperlink(&ws, &rels, "A1").unwrap().unwrap();
        assert_eq!(
            info.link_type,
            HyperlinkType::External("https://new.com".to_string())
        );
        assert_eq!(info.display, Some("New Link".to_string()));
    }

    #[test]
    fn test_overwrite_external_with_internal() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::External("https://example.com".to_string()),
            None,
            None,
        )
        .unwrap();

        assert_eq!(rels.relationships.len(), 1);

        // Overwrite with internal link.
        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::Internal("Sheet2!A1".to_string()),
            None,
            None,
        )
        .unwrap();

        // Old relationship should be cleaned up.
        assert!(rels.relationships.is_empty());

        let hls = ws.hyperlinks.as_ref().unwrap();
        assert_eq!(hls.hyperlinks.len(), 1);
        assert!(hls.hyperlinks[0].r_id.is_none());
        assert_eq!(hls.hyperlinks[0].location, Some("Sheet2!A1".to_string()));
    }

    #[test]
    fn test_get_nonexistent_hyperlink() {
        let ws = WorksheetXml::default();
        let rels = empty_rels();

        let result = get_cell_hyperlink(&ws, &rels, "Z99").unwrap();
        assert!(result.is_none());
    }

    #[test]
    fn test_get_nonexistent_hyperlink_with_empty_container() {
        let hyperlinks = Some(Hyperlinks { hyperlinks: vec![] });
        let ws = WorksheetXml {
            hyperlinks,
            ..Default::default()
        };
        let rels = empty_rels();

        let result = get_cell_hyperlink(&ws, &rels, "A1").unwrap();
        assert!(result.is_none());
    }

    #[test]
    fn test_delete_nonexistent_hyperlink() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        // Deleting a hyperlink that does not exist should succeed silently.
        delete_cell_hyperlink(&mut ws, &mut rels, "A1").unwrap();
        assert!(ws.hyperlinks.is_none());
    }

    #[test]
    fn test_multiple_hyperlinks() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::External("https://example.com".to_string()),
            Some("Example"),
            None,
        )
        .unwrap();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "B1",
            &HyperlinkType::Internal("Sheet2!A1".to_string()),
            Some("Sheet 2"),
            None,
        )
        .unwrap();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "C1",
            &HyperlinkType::Email("mailto:info@example.com".to_string()),
            Some("Email Us"),
            Some("Send email"),
        )
        .unwrap();

        let hls = ws.hyperlinks.as_ref().unwrap();
        assert_eq!(hls.hyperlinks.len(), 3);

        // External and email should have relationships; internal should not.
        assert_eq!(rels.relationships.len(), 2);

        // Verify each hyperlink.
        let a1 = get_cell_hyperlink(&ws, &rels, "A1").unwrap().unwrap();
        assert_eq!(
            a1.link_type,
            HyperlinkType::External("https://example.com".to_string())
        );
        assert_eq!(a1.display, Some("Example".to_string()));

        let b1 = get_cell_hyperlink(&ws, &rels, "B1").unwrap().unwrap();
        assert_eq!(
            b1.link_type,
            HyperlinkType::Internal("Sheet2!A1".to_string())
        );
        assert_eq!(b1.display, Some("Sheet 2".to_string()));

        let c1 = get_cell_hyperlink(&ws, &rels, "C1").unwrap().unwrap();
        assert_eq!(
            c1.link_type,
            HyperlinkType::Email("mailto:info@example.com".to_string())
        );
        assert_eq!(c1.display, Some("Email Us".to_string()));
        assert_eq!(c1.tooltip, Some("Send email".to_string()));
    }

    #[test]
    fn test_delete_one_of_multiple() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::External("https://a.com".to_string()),
            None,
            None,
        )
        .unwrap();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "B1",
            &HyperlinkType::External("https://b.com".to_string()),
            None,
            None,
        )
        .unwrap();

        assert_eq!(ws.hyperlinks.as_ref().unwrap().hyperlinks.len(), 2);
        assert_eq!(rels.relationships.len(), 2);

        // Delete only A1.
        delete_cell_hyperlink(&mut ws, &mut rels, "A1").unwrap();

        let hls = ws.hyperlinks.as_ref().unwrap();
        assert_eq!(hls.hyperlinks.len(), 1);
        assert_eq!(hls.hyperlinks[0].reference, "B1");

        // Only B1's relationship should remain.
        assert_eq!(rels.relationships.len(), 1);
        assert_eq!(rels.relationships[0].target, "https://b.com");
    }

    #[test]
    fn test_next_rel_id_with_existing() {
        let rels = Relationships {
            xmlns: namespaces::PACKAGE_RELATIONSHIPS.to_string(),
            relationships: vec![
                Relationship {
                    id: "rId1".to_string(),
                    rel_type: rel_types::HYPERLINK.to_string(),
                    target: "https://a.com".to_string(),
                    target_mode: Some("External".to_string()),
                },
                Relationship {
                    id: "rId3".to_string(),
                    rel_type: rel_types::HYPERLINK.to_string(),
                    target: "https://b.com".to_string(),
                    target_mode: Some("External".to_string()),
                },
            ],
        };
        assert_eq!(
            unused_rel_ids(&WorksheetXml::default(), &rels, 3),
            ["rId2", "rId4", "rId5"]
        );
    }
    fn ext_rel(id: &str, target: &str) -> Relationship {
        Relationship {
            id: id.to_string(),
            rel_type: rel_types::HYPERLINK.to_string(),
            target: target.to_string(),
            target_mode: Some("External".to_string()),
        }
    }

    fn rid_hyperlink(cell: &str, rid: &str) -> Hyperlink {
        Hyperlink {
            reference: cell.to_string(),
            r_id: Some(rid.to_string()),
            ..Default::default()
        }
    }

    #[test]
    fn test_set_hyperlink_with_max_rid_does_not_overflow() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();
        rels.relationships.push(Relationship {
            id: format!("rId{}", u32::MAX),
            rel_type: rel_types::DRAWING.to_string(),
            target: "../drawings/drawing1.xml".to_string(),
            target_mode: None,
        });

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::External("https://example.com".to_string()),
            None,
            None,
        )
        .unwrap();

        assert_eq!(rels.relationships.len(), 2);
        let new_rid = ws.hyperlinks.as_ref().unwrap().hyperlinks[0]
            .r_id
            .clone()
            .unwrap();
        assert_eq!(new_rid, "rId1");
        assert_eq!(rels.relationships[0].rel_type, rel_types::DRAWING);
        let info = get_cell_hyperlink(&ws, &rels, "A1").unwrap().unwrap();
        assert_eq!(
            info.link_type,
            HyperlinkType::External("https://example.com".to_string())
        );
    }

    #[test]
    fn test_next_rel_id_skips_dangling_hyperlink_rids() {
        let hyperlinks = Some(Hyperlinks {
            hyperlinks: vec![rid_hyperlink("A1", "rId1")],
        });
        let ws = WorksheetXml {
            hyperlinks,
            ..Default::default()
        };
        let rels = empty_rels();
        assert_eq!(unused_rel_ids(&ws, &rels, 1), ["rId2"]);
    }

    fn shared_rel_fixture() -> (WorksheetXml, Relationships) {
        let hyperlinks = Some(Hyperlinks {
            hyperlinks: vec![rid_hyperlink("A1", "rId1"), rid_hyperlink("B1", "rId1")],
        });
        let ws = WorksheetXml {
            hyperlinks,
            ..Default::default()
        };
        let mut rels = empty_rels();
        rels.relationships
            .push(ext_rel("rId1", "https://shared.com"));
        (ws, rels)
    }

    #[test]
    fn test_delete_hyperlink_keeps_shared_relationship() {
        let (mut ws, mut rels) = shared_rel_fixture();

        delete_cell_hyperlink(&mut ws, &mut rels, "A1").unwrap();

        assert!(get_cell_hyperlink(&ws, &rels, "A1").unwrap().is_none());
        let info = get_cell_hyperlink(&ws, &rels, "B1").unwrap().unwrap();
        assert_eq!(
            info.link_type,
            HyperlinkType::External("https://shared.com".to_string())
        );
        assert_eq!(rels.relationships.len(), 1);

        // Deleting the last reference removes the relationship.
        delete_cell_hyperlink(&mut ws, &mut rels, "B1").unwrap();
        assert!(rels.relationships.is_empty());
        assert!(ws.hyperlinks.is_none());
    }

    #[test]
    fn test_replace_hyperlink_keeps_shared_relationship() {
        let (mut ws, mut rels) = shared_rel_fixture();

        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &HyperlinkType::External("https://new.com".to_string()),
            None,
            None,
        )
        .unwrap();

        let a1 = get_cell_hyperlink(&ws, &rels, "A1").unwrap().unwrap();
        assert_eq!(
            a1.link_type,
            HyperlinkType::External("https://new.com".to_string())
        );
        let b1 = get_cell_hyperlink(&ws, &rels, "B1").unwrap().unwrap();
        assert_eq!(
            b1.link_type,
            HyperlinkType::External("https://shared.com".to_string())
        );
        assert_eq!(rels.relationships.len(), 2);
    }

    #[test]
    fn test_delete_hyperlink_keeps_non_hyperlink_relationship() {
        let hyperlinks = Some(Hyperlinks {
            hyperlinks: vec![rid_hyperlink("A1", "rId1")],
        });
        let mut ws = WorksheetXml {
            hyperlinks,
            ..Default::default()
        };
        let mut rels = empty_rels();
        rels.relationships.push(Relationship {
            id: "rId1".to_string(),
            rel_type: rel_types::DRAWING.to_string(),
            target: "../drawings/drawing1.xml".to_string(),
            target_mode: None,
        });

        delete_cell_hyperlink(&mut ws, &mut rels, "A1").unwrap();

        assert_eq!(rels.relationships.len(), 1);
        assert_eq!(rels.relationships[0].rel_type, rel_types::DRAWING);
    }

    fn try_set(cell: &str, link: HyperlinkType) -> Result<(WorksheetXml, Relationships)> {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();
        set_cell_hyperlink(&mut ws, &mut rels, cell, &link, None, None)?;
        Ok((ws, rels))
    }

    fn external(target: &str) -> HyperlinkType {
        HyperlinkType::External(target.to_string())
    }

    #[test]
    fn test_set_hyperlink_rejects_invalid_cell_reference() {
        for cell in [
            "not a cell <x>",
            "",
            "A0",
            "XFE1",
            "B2:A1",
            "B1:A2",
            "A2:B1",
            "A1:B2:C3",
            "A1:",
            ":A1",
            "Sheet1!A1",
            "A",
            "1",
        ] {
            let error = try_set(cell, external("https://example.com")).unwrap_err();
            assert!(
                matches!(error, Error::InvalidCellReference(_)),
                "{cell:?}: {error:?}"
            );
        }
        let (ws, _) = try_set("A1:XFD1048576", external("https://example.com")).unwrap();
        assert_eq!(
            ws.hyperlinks.unwrap().hyperlinks[0].reference,
            "A1:XFD1048576"
        );
    }

    #[test]
    fn test_set_hyperlink_normalizes_cell_references() {
        for (cell, stored) in [
            ("b2", "B2"),
            ("$B$2", "B2"),
            ("$b2", "B2"),
            ("B02", "B2"),
            ("$b2:c$3", "B2:C3"),
            ("$A$1", "A1"),
        ] {
            let (ws, _) = try_set(cell, external("https://example.com")).unwrap();
            assert_eq!(ws.hyperlinks.unwrap().hyperlinks[0].reference, stored);
        }
    }

    #[test]
    fn test_hyperlink_lookups_match_any_spelling_without_duplicates() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();
        let first = external("https://example.com/first");
        let second = external("https://example.com/second");
        set_cell_hyperlink(&mut ws, &mut rels, "B2", &first, None, None).unwrap();
        set_cell_hyperlink(&mut ws, &mut rels, "b2", &second, None, None).unwrap();
        let links = &ws.hyperlinks.as_ref().unwrap().hyperlinks;
        assert_eq!(links.len(), 1);
        assert_eq!(links[0].reference, "B2");
        assert_eq!(rels.relationships.len(), 1);
        assert_eq!(rels.relationships[0].target, "https://example.com/second");

        for cell in ["b2", "B2", "$B$2", "B$2"] {
            let info = get_cell_hyperlink(&ws, &rels, cell).unwrap().unwrap();
            assert_eq!(info.link_type, second, "{cell}");
        }
        assert!(get_cell_hyperlink(&ws, &rels, "B3").unwrap().is_none());

        delete_cell_hyperlink(&mut ws, &mut rels, "$B$2").unwrap();
        assert!(ws.hyperlinks.is_none());
        assert!(rels.relationships.is_empty());
    }

    #[test]
    fn test_hyperlinks_loaded_under_other_spellings_are_replaced() {
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();
        ws.hyperlinks = Some(Hyperlinks {
            hyperlinks: vec![
                Hyperlink {
                    reference: "b2:c3".to_string(),
                    location: Some("Sheet1!A1".to_string()),
                    ..Default::default()
                },
                Hyperlink {
                    reference: "not a cell".to_string(),
                    location: Some("Sheet1!A2".to_string()),
                    ..Default::default()
                },
            ],
        });
        let info = get_cell_hyperlink(&ws, &rels, "B2:C3").unwrap().unwrap();
        assert_eq!(
            info.link_type,
            HyperlinkType::Internal("Sheet1!A1".to_string())
        );
        assert!(get_cell_hyperlink(&ws, &rels, "not a cell")
            .unwrap()
            .is_some());

        let link = HyperlinkType::Internal("Sheet1!C1".to_string());
        set_cell_hyperlink(&mut ws, &mut rels, "$B$2:$C$3", &link, None, None).unwrap();
        let references: Vec<&str> = ws
            .hyperlinks
            .as_ref()
            .unwrap()
            .hyperlinks
            .iter()
            .map(|h| h.reference.as_str())
            .collect();
        assert_eq!(references, vec!["not a cell", "B2:C3"]);
    }

    #[test]
    fn test_set_hyperlink_enforces_office_length_limits() {
        let at_limit = format!(
            "https://a.example/{}",
            "a".repeat(MAX_HYPERLINK_TARGET_LEN - 18)
        );
        assert_eq!(at_limit.len(), MAX_HYPERLINK_TARGET_LEN);
        assert!(try_set("A1", external(&at_limit)).is_ok());
        let over = format!("{at_limit}a");
        let error = try_set("A1", external(&over)).unwrap_err();
        assert!(matches!(error, Error::InvalidArgument(_)), "{error:?}");
        let long_location = "a".repeat(MAX_HYPERLINK_TARGET_LEN + 1);
        assert!(try_set("A1", HyperlinkType::Internal(long_location)).is_err());

        // Lengths are counted in UTF-16 code units, as Excel and JavaScript do.
        let wide = "\u{1F600}".repeat(MAX_HYPERLINK_TOOLTIP_LEN / 2 + 1);
        let mut ws = WorksheetXml::default();
        let mut rels = empty_rels();
        let link = external("https://a.example");
        let tooltip_ok = "t".repeat(MAX_HYPERLINK_TOOLTIP_LEN);
        let display_ok = "d".repeat(MAX_HYPERLINK_DISPLAY_LEN);
        set_cell_hyperlink(
            &mut ws,
            &mut rels,
            "A1",
            &link,
            Some(&display_ok),
            Some(&tooltip_ok),
        )
        .unwrap();
        let tooltip_over = "t".repeat(MAX_HYPERLINK_TOOLTIP_LEN + 1);
        let display_over = "d".repeat(MAX_HYPERLINK_DISPLAY_LEN + 1);
        for (display, tooltip) in [
            (None, Some(wide.as_str())),
            (None, Some(tooltip_over.as_str())),
            (Some(display_over.as_str()), None),
        ] {
            let error =
                set_cell_hyperlink(&mut ws, &mut rels, "B1", &link, display, tooltip).unwrap_err();
            assert!(matches!(error, Error::InvalidArgument(_)), "{error:?}");
        }
        // Rejected calls leave the existing hyperlink untouched.
        assert_eq!(ws.hyperlinks.as_ref().unwrap().hyperlinks.len(), 1);
        assert_eq!(rels.relationships.len(), 1);
    }

    #[test]
    fn test_set_hyperlink_rejects_malformed_targets() {
        for link in [
            external(""),
            HyperlinkType::Internal(String::new()),
            HyperlinkType::Email(String::new()),
            HyperlinkType::Email("javascript:alert(1)".to_string()),
            HyperlinkType::Email("user@example.com".to_string()),
            external("https://a.example/\n\tb"),
            external("https://a.example/\u{7f}"),
            HyperlinkType::Email("mailto:a@example.com\r\nBcc: b@example.com".to_string()),
        ] {
            let error = try_set("A1", link.clone()).unwrap_err();
            assert!(
                matches!(error, Error::InvalidArgument(_)),
                "{link:?}: {error:?}"
            );
        }
        assert!(try_set(
            "A1",
            HyperlinkType::Email("MAILTO:a@example.com".to_string())
        )
        .is_ok());
    }

    #[test]
    fn test_set_hyperlink_default_keeps_any_scheme() {
        // Without a policy every well-formed target is still written.
        for target in [
            "file:///etc/passwd",
            "\\\\attacker.example\\share\\x.xlsx",
            "javascript:alert(1)",
            "ms-excel:ofe|u|http://attacker.example/x.xlsx",
            "../../etc/passwd",
        ] {
            let (_, rels) = try_set("A1", external(target)).unwrap();
            assert_eq!(rels.relationships[0].target, target);
        }
    }

    #[test]
    fn test_hyperlink_policy_web() {
        let policy = HyperlinkPolicy::web();
        for link in [
            external("https://example.com"),
            external("HTTP://example.com"),
            HyperlinkType::Email("mailto:user@example.com".to_string()),
            HyperlinkType::Internal("Sheet2!A1".to_string()),
            HyperlinkType::Internal("'My Sheet'!A1:B2".to_string()),
        ] {
            assert!(policy.check(&link).is_ok(), "{link:?}");
        }
        for link in [
            external("file:///etc/passwd"),
            external("file://attacker.example/share/x"),
            external("\\\\attacker.example\\share\\x.xlsx"),
            external("javascript:alert(1)"),
            external("ms-excel:ofe|u|http://attacker.example/x.xlsx"),
            external("search-ms:query=x"),
            external("../../etc/passwd"),
            external(" https://example.com"),
            external("C:\\Windows\\calc.exe"),
            HyperlinkType::Internal("'\\\\attacker.example\\share\\[b.xlsx]S'!A1".to_string()),
            HyperlinkType::Internal("[1]Sheet1!A1".to_string()),
        ] {
            let error = policy.check(&link).unwrap_err();
            assert!(
                matches!(error, Error::InvalidArgument(_)),
                "{link:?}: {error:?}"
            );
        }
        let file_policy = HyperlinkPolicy {
            allowed_schemes: vec!["FILE".to_string()],
        };
        assert!(file_policy.check(&external("file:///tmp/x")).is_ok());
        assert!(file_policy.check(&external("https://example.com")).is_err());
    }
}
