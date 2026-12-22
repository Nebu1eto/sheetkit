//! Positions and cell links of form controls and embedded objects.
//!
//! A control has up to three parts: a shape in the VML drawing of the sheet, a
//! `control` element of the worksheet with a position of its own, and a
//! properties part. They must agree, so a control with a part that cannot be
//! read stays as it is. Controls added in this session have only a
//! configuration until the workbook is saved.

use std::ops::Range;

use quick_xml::events::Event;
use sheetkit_xml::worksheet_capture::WorksheetSlot;

use super::*;
use crate::control::FormControlConfig;
use crate::vml::{BoxArea, TextEdit};

/// Attributes of a control's properties that name cells: the linked cell, the
/// list range, and the cell that a text box shows.
const LINK_ATTRIBUTES: [&str; 3] = ["fmlaLink", "fmlaRange", "fmlaTxbx"];

/// The position of a control in the worksheet part.
#[derive(Debug, Clone, Copy)]
struct ListedAnchor {
    area: BoxArea,
    /// Whether the control moves with its cells.
    moves: bool,
    /// Whether its size follows its cells too.
    sizes: bool,
}

/// What the worksheet part says about one shape of the VML drawing.
#[derive(Debug, Default)]
struct ListedControl {
    /// Relationship id of the properties part. Embedded objects have none.
    properties: Option<String>,
    anchor: Option<ListedAnchor>,
}

/// The references in a properties part.
struct PropertyLinks {
    /// Position of the part in `unknown_parts`.
    part: usize,
    links: Vec<(Range<usize>, String)>,
}

/// The `control` and `oleObject` elements of a worksheet by shape number.
fn listed_controls(ws: &WorksheetXml) -> HashMap<u32, ListedControl> {
    let mut listed = HashMap::new();
    for control in ws.controls.iter().flat_map(|controls| &controls.controls) {
        listed.insert(
            control.shape_id,
            ListedControl {
                properties: Some(control.r_id.clone()),
                anchor: None,
            },
        );
    }
    for child in &ws.opaque {
        if matches!(
            child.slot,
            WorksheetSlot::Controls | WorksheetSlot::OleObjects
        ) {
            list_controls(&child.fragment, &mut listed);
        }
    }
    listed
}

/// Add the elements at or below `element` that have a shape number.
fn list_controls(element: &XmlFragment, listed: &mut HashMap<u32, ListedControl>) {
    if let Some(number) = shape_number(element) {
        let control: &mut ListedControl = listed.entry(number).or_default();
        if element.local_name() == "control" {
            let mut attributes = element.attributes.iter();
            let id = attributes.find(|(name, _)| name.ends_with(":id"));
            control.properties = id.map(|(_, id)| id.clone());
        }
        if control.anchor.is_none() {
            control.anchor = anchor_of(element).and_then(read_anchor);
        }
        return;
    }
    for child in &element.children {
        if let XmlFragmentChild::Element(child) = child {
            list_controls(child, listed);
        }
    }
}

/// The shape number of a `control` or `oleObject` element.
fn shape_number(element: &XmlFragment) -> Option<u32> {
    let is_object = matches!(element.local_name(), "control" | "oleObject");
    element.attr("shapeId").filter(|_| is_object)?.parse().ok()
}

fn anchor_of(object: &XmlFragment) -> Option<&XmlFragment> {
    let mut properties = object
        .children_named("controlPr")
        .chain(object.children_named("objectPr"));
    properties.next()?.children_named("anchor").next()
}

fn read_anchor(anchor: &XmlFragment) -> Option<ListedAnchor> {
    let number = |corner: &XmlFragment, name: &str| -> Option<i64> {
        match corner.children_named(name).next()?.children.as_slice() {
            [XmlFragmentChild::Text(text)] => text.trim().parse().ok(),
            _ => None,
        }
    };
    let corner = |name: &str| {
        let corner = anchor.children_named(name).next()?;
        Some((number(corner, "row")?, number(corner, "col")?))
    };
    let flag = |name: &str| matches!(anchor.attr(name), Some("1" | "true"));
    Some(ListedAnchor {
        area: BoxArea {
            from: corner("from")?,
            to: corner("to")?,
        },
        moves: flag("moveWithCells"),
        sizes: flag("sizeWithCells"),
    })
}

/// Write the new positions in `moved` into the elements of `fragment`.
fn move_listed(fragment: &mut XmlFragment, moved: &HashMap<u32, BoxArea>) {
    fragment.for_each_mut(&mut |element| {
        let Some(area) = shape_number(element).and_then(|number| moved.get(&number)) else {
            return;
        };
        element.for_each_mut(&mut |corner| {
            let (row, column) = match corner.local_name() {
                "from" => area.from,
                "to" => area.to,
                _ => return,
            };
            for child in &mut corner.children {
                let XmlFragmentChild::Element(child) = child else {
                    continue;
                };
                let number = match child.local_name() {
                    "row" => row,
                    "col" => column,
                    _ => continue,
                };
                child.children = vec![XmlFragmentChild::Text(number.to_string())];
            }
        });
    });
}

/// The [`LINK_ATTRIBUTES`] of the root element with the places of their raw
/// values. `None` when the part cannot be parsed.
fn property_links(xml: &str) -> Option<Vec<(Range<usize>, String)>> {
    let text = xml.strip_prefix('\u{feff}').unwrap_or(xml);
    let skipped = xml.len() - text.len();
    let mut reader = quick_xml::Reader::from_str(text);
    let mut root = None;
    let mut depth = 0usize;
    loop {
        let start = usize::try_from(reader.buffer_position()).ok()?;
        let event = reader.read_event().ok()?;
        let end = usize::try_from(reader.buffer_position()).ok()?;
        match &event {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth = depth.checked_sub(1)?,
            Event::Eof => break,
            _ => {}
        }
        match event {
            Event::Start(element) | Event::Empty(element) if root.is_none() => {
                if element.attributes().any(|attribute| attribute.is_err()) {
                    return None;
                }
                root = Some(skipped + start..skipped + end);
            }
            _ => {}
        }
    }
    let root = root.filter(|_| depth == 0)?;
    let mut links = Vec::new();
    for (name, value) in attribute_values(xml, root) {
        if LINK_ATTRIBUTES.contains(&name) {
            let text = quick_xml::escape::unescape(&xml[value.clone()]).ok()?;
            links.push((value.clone(), text.into_owned()));
        }
    }
    Some(links)
}

/// The attribute names in a well-formed start tag and the places of their raw
/// values.
pub(in crate::workbook) fn attribute_values(
    xml: &str,
    tag: Range<usize>,
) -> Vec<(&str, Range<usize>)> {
    let mut values = Vec::new();
    // The part before the first quote ends with the first attribute name.
    let mut at = tag.start;
    while let Some(open) = xml[at..tag.end].find(['"', '\'']) {
        let open = at + open;
        let quote = &xml[open..=open];
        let Some(length) = xml[open + 1..tag.end].find(quote) else {
            break;
        };
        let name = xml[at..open].trim_end().trim_end_matches('=').trim_end();
        let name = name.rsplit(char::is_whitespace).next().unwrap_or(name);
        let value = open + 1..open + 1 + length;
        at = value.end + 1;
        values.push((name, value));
    }
    values
}

/// Whether a VML drawing may hold a control with a cell link.
fn may_hold_links(vml: &[u8]) -> bool {
    vml.windows(4).any(|text| text == b"Fmla")
}

impl Walk<'_> {
    /// Visit the corners of a box that moves with its first cell. Its size
    /// follows the cells only with `sizes`.
    fn control_box(&mut self, area: BoxArea, sizes: bool, owner: usize) -> Result<BoxArea> {
        let from = self.control_corner(area.from, owner)?;
        if sizes {
            let to = self.control_corner(area.to, owner)?;
            return Ok(BoxArea { from, to });
        }
        Ok(area.moved_by(from.0 - area.from.0, from.1 - area.from.1))
    }

    fn control_corner(&mut self, corner: (i64, i64), owner: usize) -> Result<(i64, i64)> {
        let (Ok(row), Ok(col)) = (u32::try_from(corner.0), u32::try_from(corner.1)) else {
            return Ok(corner);
        };
        let (row, col) = self.corner(Holder::ControlAnchor, owner, row, col)?;
        Ok((i64::from(row), i64::from(col)))
    }

    /// Visit the links in `links` and return the edits that change them, with
    /// the new text escaped by `escape`.
    fn link_edits(
        &mut self,
        links: &[(Range<usize>, String)],
        owner: usize,
        escape: fn(&str) -> String,
    ) -> Result<Vec<TextEdit>> {
        let mut edits = Vec::new();
        for (range, text) in links {
            let outcome = self.ask(Holder::ControlLink, RefKind::Formula, Some(owner), text)?;
            if let SiteOutcome::Replace(new) = outcome {
                edits.push((range.clone(), escape(&new)));
            }
        }
        Ok(edits)
    }

    /// Visit the cell and the link of a control added in this session.
    fn session_control(&mut self, control: &mut FormControlConfig, owner: usize) -> Result<()> {
        let own = Some(owner);
        let outcome = self.ask(Holder::ControlAnchor, RefKind::Cell, own, &control.cell)?;
        if let (SiteOutcome::Replace(cell), true) = (outcome, self.applies()) {
            place_on_grid(control, &cell)?;
        }
        if let Some(link) = &mut control.cell_link {
            self.visit(Holder::ControlLink, RefKind::Formula, own, link)?;
        }
        Ok(())
    }
}

/// Move a control to `cell`, or less far when it would not fit on the grid
/// there.
fn place_on_grid(control: &mut FormControlConfig, cell: &str) -> Result<()> {
    let (old_col, old_row) = cell_name_to_coordinates(&control.cell)?;
    let (mut col, mut row) = cell_name_to_coordinates(cell)?;
    // The link is checked elsewhere and may have lost its cell.
    let mut probe = FormControlConfig {
        cell_link: None,
        ..control.clone()
    };
    loop {
        probe.cell = coordinates_to_cell_name(col, row)?;
        if probe.validate().is_ok() || (col <= old_col && row <= old_row) {
            break;
        }
        // At most as many steps as the control covers rows or columns.
        col = col.saturating_sub(1).max(old_col.min(col));
        row = row.saturating_sub(1).max(old_row.min(row));
    }
    control.cell = probe.cell;
    Ok(())
}

impl Workbook {
    /// Load the VML drawings of the sheets, except the one at `loaded`, whose
    /// controls can name cells of another sheet. Sheets without controls cost a
    /// look at their relationships.
    pub(super) fn load_linked_controls(&mut self, loaded: Option<usize>) {
        for idx in 0..self.worksheets.len() {
            if Some(idx) != loaded && self.has_unloaded_links(idx) {
                self.load_note_vml(idx);
            }
        }
    }

    fn has_unloaded_links(&self, idx: usize) -> bool {
        if self.sheet_vml[idx].is_some() {
            return false;
        }
        if self.has_control_properties(idx) {
            return true;
        }
        let Some(path) = self.note_vml_path(idx) else {
            return false;
        };
        let unknown = self.unknown_parts.iter().find(|(name, _)| *name == path);
        self.deferred_parts
            .get_path(aux::AuxCategory::Vml, &path)
            .or(unknown.map(|(_, bytes)| bytes.as_slice()))
            .is_some_and(may_hold_links)
    }

    fn has_control_properties(&self, idx: usize) -> bool {
        self.worksheet_rels.get(&idx).is_some_and(|rels| {
            rels.relationships
                .iter()
                .any(|relationship| relationship.rel_type == rel_types::CONTROL_PROPERTIES)
        })
    }

    /// Visit the form controls and embedded objects of one sheet.
    pub(super) fn visit_controls(&mut self, walk: &mut Walk<'_>, owner: usize) -> Result<()> {
        let mut stored = 0;
        if let Some(vml) = self.sheet_vml[owner].take() {
            let visited = self.visit_stored_controls(walk, owner, &vml);
            if !self.sheet_form_controls[owner].is_empty() {
                let text = String::from_utf8_lossy(&vml);
                stored = crate::control::parse_form_controls(&text).len();
            }
            let (moved, result) = match visited {
                Ok(moved) => (moved, Ok(())),
                Err(error) => (None, Err(error)),
            };
            self.sheet_vml[owner] = Some(moved.unwrap_or(vml));
            result?;
        }

        // The loaded configurations start with those of the drawing.
        let controls = &mut self.sheet_form_controls[owner];
        if let (Some(vml), true) = (&self.sheet_vml[owner], stored > 0 && walk.applies()) {
            let text = String::from_utf8_lossy(vml);
            let loaded = crate::control::parse_form_control_configs(&text);
            controls
                .iter_mut()
                .zip(loaded)
                .for_each(|(control, loaded)| *control = loaded);
        }
        for control in controls.iter_mut().skip(stored) {
            walk.session_control(control, owner)?;
        }
        Ok(())
    }

    /// Visit the controls and objects that the VML drawing `vml` of a sheet
    /// holds, together with their worksheet elements and properties parts.
    /// Returns the new drawing when it changes.
    fn visit_stored_controls(
        &mut self,
        walk: &mut Walk<'_>,
        owner: usize,
        vml: &[u8],
    ) -> Result<Option<Vec<u8>>> {
        if Some(owner) != walk.target && !self.has_control_properties(owner) && !may_hold_links(vml)
        {
            return Ok(None);
        }
        let Ok(vml) = std::str::from_utf8(vml) else {
            return Ok(None);
        };
        let shapes = crate::vml::control_shapes(vml).unwrap_or_default();
        let Some(worksheet) = self.worksheets[owner]
            .1
            .get()
            .filter(|_| !shapes.is_empty())
        else {
            return Ok(None);
        };
        let listed = listed_controls(worksheet);

        let mut vml_edits = Vec::new();
        let mut moved = HashMap::new();
        for shape in &shapes {
            let control = shape.id.and_then(|id| listed.get(&id));
            let properties = match control.and_then(|control| control.properties.as_deref()) {
                Some(id) => match self.control_property_links(owner, id) {
                    Some(properties) => Some(properties),
                    None => continue,
                },
                None => None,
            };

            let anchor = control.and_then(|control| control.anchor);
            if anchor.is_none_or(|anchor| anchor.moves) {
                let sizes = anchor.is_some_and(|anchor| anchor.sizes);
                if let Some(area) = shape.area() {
                    let new = walk.control_box(area, sizes, owner)?;
                    vml_edits.extend(shape.move_to(new).filter(|_| new != area));
                }
                if let (Some(id), Some(anchor)) = (shape.id, anchor) {
                    let new = walk.control_box(anchor.area, sizes, owner)?;
                    if new != anchor.area {
                        moved.insert(id, new);
                    }
                }
            }

            vml_edits.extend(walk.link_edits(&shape.links, owner, |text| {
                quick_xml::escape::partial_escape(text).into_owned()
            })?);
            if let Some(PropertyLinks { part, links }) = properties {
                let edits = walk.link_edits(&links, owner, |text| {
                    quick_xml::escape::escape(text).into_owned()
                })?;
                if walk.applies() && !edits.is_empty() {
                    let bytes = &mut self.unknown_parts[part].1;
                    let text = std::str::from_utf8(bytes).ok();
                    if let Some(new) = text.and_then(|text| crate::vml::splice(text, edits)) {
                        *bytes = new.into_bytes();
                    }
                }
            }
        }

        if !walk.applies() {
            return Ok(None);
        }
        if !moved.is_empty() {
            self.mark_sheet_dirty(owner);
            if let Some(worksheet) = self.worksheets[owner].1.get_mut() {
                for child in &mut worksheet.opaque {
                    move_listed(&mut child.fragment, &moved);
                }
            }
        }
        if vml_edits.is_empty() {
            return Ok(None);
        }
        vml_edits.sort_by_key(|(range, _)| range.start);
        Ok(crate::vml::splice(vml, vml_edits).map(String::into_bytes))
    }

    /// The cell links in the properties part with relationship `id`. `None`
    /// when the part is missing or cannot be read.
    fn control_property_links(&self, owner: usize, id: &str) -> Option<PropertyLinks> {
        let relationships = &self.worksheet_rels.get(&owner)?.relationships;
        let relationship = relationships.iter().find(|relationship| {
            relationship.id == id && relationship.rel_type == rel_types::CONTROL_PROPERTIES
        })?;
        let path = resolve_relationship_target(&self.sheet_part_path(owner), &relationship.target);
        let part = self
            .unknown_parts
            .iter()
            .position(|(name, _)| *name == path)?;
        let links = property_links(std::str::from_utf8(&self.unknown_parts[part].1).ok()?)?;
        Some(PropertyLinks { part, links })
    }
}
