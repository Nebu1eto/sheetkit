//! VML (Vector Markup Language) support for Excel legacy comment rendering.
//!
//! Excel uses VML drawing parts (`xl/drawings/vmlDrawingN.vml`) to render
//! comment/note pop-up boxes in the UI. This module generates minimal VML
//! markup for new comments and tracks preserved VML bytes for round-tripping.

use std::borrow::Cow;
use std::collections::HashSet;
use std::ops::Range;

use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{QName, ResolveResult};
use quick_xml::Reader;
use sheetkit_xml::namespace_resolver::NamespaceResolver;

use crate::utils::cell_ref::cell_name_to_coordinates;
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

/// Default comment box width in columns (roughly 2 columns).
const DEFAULT_COMMENT_WIDTH_COLS: u32 = 2;
/// Default comment box height in rows (roughly 4 rows).
const DEFAULT_COMMENT_HEIGHT_ROWS: u32 = 4;

/// Build a complete VML drawing document containing shapes for each comment cell.
///
/// `cells` is a list of cell references (e.g. `["A1", "B3"]`).
/// Returns the VML XML string.
pub fn build_vml_drawing(cells: &[&str]) -> String {
    let shapes = build_comment_shapes(&cell_positions(cells), 1025, 0, "");

    let mut doc = String::with_capacity(1024 + shapes.len());
    doc.push_str("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"");
    doc.push_str(" xmlns:o=\"urn:schemas-microsoft-com:office:office\"");
    doc.push_str(" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\n");
    doc.push_str(" <o:shapelayout v:ext=\"edit\">\n");
    doc.push_str("  <o:idmap v:ext=\"edit\" data=\"1\"/>\n");
    doc.push_str(" </o:shapelayout>\n");
    doc.push_str(" <v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\"");
    doc.push_str(" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\">\n");
    doc.push_str("  <v:stroke joinstyle=\"miter\"/>\n");
    doc.push_str("  <v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/>\n");
    doc.push_str(" </v:shapetype>\n");
    doc.push_str(&shapes);
    doc.push_str("</xml>\n");
    doc
}

/// Merge regenerated comment shapes into preserved VML content.
pub fn merge_vml_comments(existing_vml: &[u8], cells: &[&str], start_shape_id: usize) -> Vec<u8> {
    let existing = String::from_utf8_lossy(existing_vml);
    insert_comment_shapes(&existing, &cell_positions(cells), start_shape_id, 0)
        .unwrap_or_else(|| build_vml_drawing(cells))
        .into_bytes()
}

/// Add a default shape for each of `cells` before the end of the root element.
///
/// Shape IDs start at `start_shape_id`, and the new shapes are stacked above
/// the first `shapes_below` ones. Returns `None` when the root has no end tag.
fn insert_comment_shapes(
    existing: &str,
    cells: &[NoteCell],
    start_shape_id: usize,
    shapes_below: usize,
) -> Option<String> {
    insert_shapes(existing, 202, |namespaces| {
        build_comment_shapes(cells, start_shape_id, shapes_below, namespaces)
    })
}

/// Add shapes before the end of the root element of `vml`.
///
/// `build` writes the shapes with the prefixes `v`, `o` and `x` and adds the
/// declarations that it gets to the start tag of each. `shape_type` is the
/// number of the shape type they use, which is added unless `vml` defines it.
/// Everything else keeps its bytes. Returns `None` when the root has no end tag.
pub(crate) fn insert_shapes(
    vml: &str,
    shape_type: u16,
    build: impl FnOnce(&str) -> String,
) -> Option<String> {
    let shape_type_id = format!("_x0000_t{shape_type}");
    let InsertionPoint {
        offset,
        namespaces,
        has_shape_type,
    } = insertion_point(vml, &shape_type_id)?;
    let shapes = build(&namespaces);
    let mut result = String::with_capacity(vml.len() + shapes.len());
    result.push_str(vml.get(..offset)?);
    if !has_shape_type {
        result.push_str(&format!(
            " <v:shapetype id=\"{shape_type_id}\" coordsize=\"21600,21600\" \
             o:spt=\"{shape_type}\" path=\"m,l,21600r21600,l21600,xe\"{namespaces}>\n  \
             <v:stroke joinstyle=\"miter\"/>\n  \
             <v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/>\n \
             </v:shapetype>\n"
        ));
    }
    result.push_str(&shapes);
    result.push_str(vml.get(offset..)?);
    Some(result)
}

/// Where new shapes go in a VML drawing, and what they find there.
struct InsertionPoint {
    /// Offset of the end tag of the root element.
    offset: usize,
    /// Declarations for the start tag of each new element, see
    /// [`missing_namespace_declarations`].
    namespaces: String,
    has_shape_type: bool,
}

/// The end of the root element of `vml`. An end tag inside a comment or a CDATA
/// section is never taken for it. When the text cannot be read to its end, the
/// last literal end tag counts, so that existing content is not discarded.
fn insertion_point(vml: &str, shape_type_id: &str) -> Option<InsertionPoint> {
    let bom = byte_order_mark_len(vml);
    let mut reader = lenient_reader(vml.get(bom..)?);
    let mut root: Option<(String, String)> = None;
    let mut offset = None;
    let mut has_shape_type = false;
    loop {
        let event_start = bom + usize::try_from(reader.buffer_position()).ok()?;
        match reader.read_event() {
            Ok(Event::Start(element) | Event::Empty(element)) => {
                if root.is_none() {
                    let name = element.name().as_ref().to_string();
                    root = Some((name, missing_namespace_declarations(&element)));
                }
                has_shape_type |= element.local_name().as_ref() == "shapetype"
                    && element.attributes().flatten().any(|attribute| {
                        attribute.key.as_ref() == "id" && attribute.value == shape_type_id
                    });
            }
            Ok(Event::End(element)) => {
                let is_root = |(name, _): &(String, String)| name == element.name().as_ref();
                if root.as_ref().is_some_and(is_root) {
                    offset = Some(event_start);
                }
            }
            Ok(Event::Eof) => break,
            Ok(_) => {}
            Err(_) => {
                let (name, _) = root.as_ref()?;
                offset = offset.or_else(|| vml.rfind(&format!("</{name}>")));
                break;
            }
        }
    }
    let (_, namespaces) = root?;
    Some(InsertionPoint {
        offset: offset?,
        namespaces,
        has_shape_type,
    })
}

/// A reader for legacy markup, which may hold HTML-style unclosed tags such as
/// `<br>` and a bare `&`. Its text is never decoded.
fn lenient_reader(vml: &str) -> Reader<&[u8]> {
    let mut reader = Reader::from_str(vml);
    reader.config_mut().check_end_names = false;
    reader.config_mut().allow_dangling_amp = true;
    reader
}

/// Length of the byte order mark at the start of `text`. The XML reader skips
/// the mark without counting it in its positions.
pub(crate) fn byte_order_mark_len(text: &str) -> usize {
    if text.starts_with('\u{feff}') {
        '\u{feff}'.len_utf8()
    } else {
        0
    }
}

/// Declarations that make generated markup right directly below `root`: the
/// prefixes `v`, `o` and `x` where `root` binds them to something else or not
/// at all, and no default namespace, because text boxes hold plain HTML tags.
fn missing_namespace_declarations(root: &BytesStart<'_>) -> String {
    let declared = |name: &str| {
        root.attributes()
            .with_checks(false)
            .flatten()
            .filter(|attribute| attribute.key.as_ref() == name)
            .last()
            .map(|attribute| attribute.value.into_owned())
    };
    let mut declarations = String::new();
    for (name, uri) in [
        ("xmlns:v", "urn:schemas-microsoft-com:vml"),
        ("xmlns:o", "urn:schemas-microsoft-com:office:office"),
        ("xmlns:x", "urn:schemas-microsoft-com:office:excel"),
    ] {
        if declared(name).as_deref() != Some(uri) {
            declarations.push_str(&format!(" {name}=\"{uri}\""));
        }
    }
    if declared("xmlns").is_some_and(|uri| !uri.is_empty()) {
        declarations.push_str(" xmlns=\"\"");
    }
    declarations
}

/// The numbers in the shape IDs of `text`, such as `_x0000_s1025`, with their
/// places.
fn shape_numbers(text: &str) -> impl Iterator<Item = (Range<usize>, u32)> + '_ {
    const PREFIX: &str = "_x0000_s";
    text.match_indices(PREFIX).filter_map(|(at, _)| {
        let start = at + PREFIX.len();
        let digits = text[start..].bytes().take_while(u8::is_ascii_digit);
        let range = start..start + digits.count();
        Some((range.clone(), text[range].parse().ok()?))
    })
}

/// How many shape numbers belong to one entry of `o:idmap`.
pub(crate) const SHAPES_PER_BLOCK: u32 = 1024;

/// The lowest block of shape numbers that `vml` uses, or `None` without any.
pub(crate) fn first_shape_block(vml: &str) -> Option<u32> {
    let blocks = shape_numbers(vml).map(|(_, number)| number / SHAPES_PER_BLOCK);
    blocks.min()
}

/// `vml` with the numbers of its shapes moved up by `blocks` blocks, in every
/// attribute that names a shape and in the list of blocks. Text and all other
/// markup keep their bytes. `None` when the markup cannot be read or a number
/// gets too large.
pub(crate) fn with_moved_shape_ids(vml: &str, blocks: u32) -> Option<String> {
    let bom = byte_order_mark_len(vml);
    let mut reader = lenient_reader(vml.get(bom..)?);
    let mut edits: Vec<TextEdit> = Vec::new();
    loop {
        let start = bom + usize::try_from(reader.buffer_position()).ok()?;
        let event = reader.read_event().ok()?;
        let end = bom + usize::try_from(reader.buffer_position()).ok()?;
        let element = match event {
            Event::Start(element) | Event::Empty(element) => element,
            Event::Eof => break,
            _ => continue,
        };
        let tag = vml.get(start..end)?;
        let distance = blocks.checked_mul(SHAPES_PER_BLOCK)?;
        for (range, number) in shape_numbers(tag) {
            let moved = number.checked_add(distance)?.to_string();
            edits.push((start + range.start..start + range.end, moved));
        }
        if element.local_name().as_ref() != "idmap" {
            continue;
        }
        let list = element
            .attributes()
            .flatten()
            .find(|attribute| attribute.key.as_ref() == "data");
        if let Some(list) = list {
            let moved: Option<Vec<String>> = list
                .value
                .split(',')
                .map(|block| {
                    Some((block.trim().parse::<u32>().ok()?.checked_add(blocks)?).to_string())
                })
                .collect();
            let name = tag.match_indices("data").find(|(at, name)| {
                tag[..*at].ends_with(char::is_whitespace)
                    && tag[at + name.len()..].trim_start().starts_with('=')
            });
            let (name, _) = name?;
            let value = name + tag[name..].find(list.value.as_ref())?;
            let range = start + value..start + value + list.value.len();
            edits.push((range, moved?.join(",")));
        }
    }
    splice(vml, edits)
}

/// VML namespace URI for `v:` elements.
const VML_NS: &[u8] = b"urn:schemas-microsoft-com:vml";
/// Excel namespace URI for `x:` elements such as `x:ClientData`.
const EXCEL_NS: &[u8] = b"urn:schemas-microsoft-com:office:excel";

/// Remove comment shapes while retaining non-comment VML content.
///
/// A comment shape is a VML `shape` element containing an Excel `ClientData`
/// element whose `ObjectType` is `Note`. Elements are matched by namespace and
/// local name, so any prefix, quote style, or attribute whitespace is accepted.
/// All other content is preserved byte-for-byte. Returns `None` when no
/// non-comment shape remains or the VML cannot be parsed.
pub fn strip_vml_comment_shapes_from_vml(vml_bytes: &[u8]) -> Option<Vec<u8>> {
    let vml = String::from_utf8_lossy(vml_bytes);
    let scan = VmlScan::of(&vml);
    if !scan.is_complete {
        return None;
    }
    scan.without_shapes(&vml, |shape| shape.is_note)
}

/// Zero-based row and column of the cell that a note belongs to.
pub(crate) type NoteCell = (u32, u32);

/// The cells of the valid references among `cells`.
pub(crate) fn cell_positions(cells: &[&str]) -> Vec<NoteCell> {
    cells
        .iter()
        .filter_map(|cell| cell_name_to_coordinates(cell).ok())
        .map(|(col, row)| (row - 1, col - 1))
        .collect()
}

/// Whether the VML holds a note shape. VML that cannot be parsed counts as
/// holding one when its text names the object type.
pub(crate) fn has_note_shapes(vml_bytes: &[u8]) -> bool {
    let vml = String::from_utf8_lossy(vml_bytes);
    match scan_vml_shapes(&vml) {
        Some(shapes) => shapes.iter().any(|shape| shape.is_note),
        None => vml.contains("ObjectType=\"Note\""),
    }
}

/// Make the note shapes of the VML match `cells`: cut the shapes of other
/// cells and add a default shape for each cell without one.
///
/// Everything else keeps its bytes, and the result is borrowed when nothing
/// changes. New shapes get IDs above all existing ones. Returns `None` when the
/// VML cannot be parsed or a note shape does not name its cell.
pub(crate) fn sync_note_shapes<'a>(
    vml_bytes: &'a [u8],
    cells: &[NoteCell],
) -> Option<Cow<'a, [u8]>> {
    let vml = String::from_utf8_lossy(vml_bytes);
    let shapes = scan_vml_shapes(&vml)?;
    let wanted: HashSet<NoteCell> = cells.iter().copied().collect();
    let mut drawn = HashSet::with_capacity(cells.len());
    let mut edits = Vec::new();
    for shape in shapes.iter().filter(|shape| shape.is_note) {
        let cell = shape.cell(&vml)?;
        if wanted.contains(&cell) {
            drawn.insert(cell);
        } else {
            edits.push(removal(&vml, &shape.range));
        }
    }
    let missing: Vec<NoteCell> = cells
        .iter()
        .copied()
        .filter(|cell| drawn.insert(*cell))
        .collect();
    if edits.is_empty() && missing.is_empty() {
        return Some(Cow::Borrowed(vml_bytes));
    }
    let mut synced = splice(&vml, edits)?;
    if !missing.is_empty() {
        let start_id = crate::control::next_vml_shape_id(vml_bytes);
        synced = insert_comment_shapes(&synced, &missing, start_id, shapes.len())?;
    }
    Some(Cow::Owned(synced.into_bytes()))
}

/// Move the note shapes of the VML with their cells after a structural edit.
///
/// `moved` maps the cell of a note to its new cell, or to `None` when the cell
/// was deleted, which cuts the shape. A box moves by the same distance as its
/// cell and stays on the grid. Everything else keeps its bytes. Returns `None`
/// when the VML cannot be parsed, a note shape does not name its cell, or no
/// shape remains.
pub(crate) fn move_note_shapes(
    vml_bytes: &[u8],
    mut moved: impl FnMut(NoteCell) -> Option<NoteCell>,
) -> Option<Vec<u8>> {
    let vml = String::from_utf8_lossy(vml_bytes);
    let shapes = scan_vml_shapes(&vml)?;
    let mut edits = Vec::new();
    let mut remaining = shapes.len();
    for shape in shapes.iter().filter(|shape| shape.is_note) {
        let cell = shape.cell(&vml)?;
        let Some(target) = moved(cell) else {
            edits.push(removal(&vml, &shape.range));
            remaining -= 1;
            continue;
        };
        if target == cell {
            continue;
        }
        let start = edits.len();
        edits.push((shape.field("Row")?, target.0.to_string()));
        edits.push((shape.field("Column")?, target.1.to_string()));
        if let Some(range) = shape.field("Anchor") {
            if let Some(anchor) = move_anchor(vml.get(range.clone())?, cell, target) {
                edits.push((range, anchor));
            }
        }
        edits[start..].sort_by_key(|(range, _)| range.start);
    }
    if remaining == 0 {
        return None;
    }
    splice(&vml, edits).map(String::into_bytes)
}

/// `anchor` moved by the distance between two cells, less where the box would
/// leave the grid. Returns `None` for text that is not an anchor.
fn move_anchor(anchor: &str, from: NoteCell, to: NoteCell) -> Option<String> {
    let anchor = parse_anchor(anchor)?;
    let moved = anchor_area(&anchor).moved_by(
        i64::from(to.0) - i64::from(from.0),
        i64::from(to.1) - i64::from(from.1),
    );
    Some(anchor_text(&anchor, moved))
}

/// The numbers of an `x:Anchor` text: left column, offset, top row, offset,
/// right column, offset, bottom row, offset.
type Anchor = [i64; 8];

fn parse_anchor(anchor: &str) -> Option<Anchor> {
    let parsed: Result<Vec<i64>, _> = anchor.split(',').map(|part| part.trim().parse()).collect();
    Anchor::try_from(parsed.ok()?).ok()
}

fn anchor_area(anchor: &Anchor) -> BoxArea {
    BoxArea {
        from: (anchor[2], anchor[0]),
        to: (anchor[6], anchor[4]),
    }
}

/// The text of `anchor` with its corners in the cells of `area`.
fn anchor_text(anchor: &Anchor, area: BoxArea) -> String {
    let mut values = *anchor;
    (values[2], values[0]) = area.from;
    (values[6], values[4]) = area.to;
    values.map(|value| value.to_string()).join(", ")
}

/// The cells that hold the first and the last corner of a box, each as
/// zero-based row and column.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct BoxArea {
    pub(crate) from: (i64, i64),
    pub(crate) to: (i64, i64),
}

impl BoxArea {
    /// The box moved with its size kept, less far where it would leave the
    /// grid.
    pub(crate) fn moved_by(self, rows: i64, columns: i64) -> Self {
        let distance = |first: i64, last: i64, wanted: i64, size: u32| {
            let end = i64::from(size) - 1;
            wanted.clamp(-first.max(0), end - last.clamp(0, end))
        };
        let rows = distance(self.from.0, self.to.0, rows, MAX_ROWS);
        let columns = distance(self.from.1, self.to.1, columns, MAX_COLUMNS);
        let moved =
            |(row, column): (i64, i64)| (row.saturating_add(rows), column.saturating_add(columns));
        Self {
            from: moved(self.from),
            to: moved(self.to),
        }
    }
}

/// A shape of a VML drawing that stands on the grid and is not a note, such as
/// a form control or the picture of an embedded object.
#[derive(Debug)]
pub(crate) struct ControlShape {
    /// The number that a `control` element of the worksheet calls `shapeId`.
    pub(crate) id: Option<u32>,
    anchor: Option<(Range<usize>, Anchor)>,
    /// The references in its linked cell and list range, with their places.
    pub(crate) links: Vec<(Range<usize>, String)>,
}

impl ControlShape {
    /// The cells under the corners of the shape.
    pub(crate) fn area(&self) -> Option<BoxArea> {
        self.anchor.as_ref().map(|(_, anchor)| anchor_area(anchor))
    }

    /// The edit that puts the corners of the shape into the cells of `area`.
    pub(crate) fn move_to(&self, area: BoxArea) -> Option<TextEdit> {
        let (range, anchor) = self.anchor.as_ref()?;
        Some((range.clone(), anchor_text(anchor, area)))
    }
}

/// The control shapes in document order. Returns `None` when the VML cannot be
/// parsed.
pub(crate) fn control_shapes(vml: &str) -> Option<Vec<ControlShape>> {
    let mut controls = Vec::new();
    for shape in scan_vml_shapes(vml)? {
        if !shape.is_control {
            continue;
        }
        let anchor = shape.field("Anchor").and_then(|range| {
            let anchor = parse_anchor(vml.get(range.clone())?)?;
            Some((range, anchor))
        });
        let mut links = Vec::new();
        for (name, range) in shape.fields {
            if !LINK_ELEMENTS.contains(&name) {
                continue;
            }
            let text = quick_xml::escape::unescape(vml.get(range.clone())?).ok()?;
            links.push((range, text.into_owned()));
        }
        controls.push(ControlShape {
            id: shape.id,
            anchor,
            links,
        });
    }
    Some(controls)
}

/// Default shapes for the notes on `cells`. `namespaces` is added to the
/// attributes of every shape.
fn build_comment_shapes(
    cells: &[NoteCell],
    start_shape_id: usize,
    shapes_below: usize,
    namespaces: &str,
) -> String {
    let mut shapes = String::new();
    for (i, &(row, col)) in cells.iter().enumerate() {
        write_vml_shape(
            &mut shapes,
            start_shape_id.saturating_add(i),
            shapes_below + i + 1,
            &comment_anchor(col + 1, row + 1),
            (row, col),
            namespaces,
        );
    }
    shapes
}

/// Whether `ns` is the namespace `uri`, also accepting an undeclared
/// conventional prefix for leniency with hand-written VML.
fn in_namespace(ns: &ResolveResult<'_>, uri: &[u8], conventional_prefix: &[u8]) -> bool {
    match ns {
        ResolveResult::Bound(bound) => bound.as_ref().as_bytes() == uri,
        ResolveResult::Unknown(prefix) => prefix.as_bytes() == conventional_prefix,
        ResolveResult::Unbound => false,
    }
}

/// Whether `name` is in the VML namespace.
fn is_vml(namespaces: &NamespaceResolver, name: QName<'_>) -> bool {
    in_namespace(&namespaces.resolve_element(name).0, VML_NS, b"v")
}

/// The object type that an Excel `ClientData` element gives its shape, empty
/// when it gives none. `None` for every other element.
fn client_data_type(namespaces: &NamespaceResolver, element: &BytesStart<'_>) -> Option<String> {
    let is_client_data = element.local_name().as_ref() == "ClientData"
        && in_namespace(
            &namespaces.resolve_element(element.name()).0,
            EXCEL_NS,
            b"x",
        );
    is_client_data.then(|| {
        element
            .attributes()
            .flatten()
            .find(|attr| attr.key.as_ref().as_bytes() == b"ObjectType")
            .and_then(|attr| {
                let value = quick_xml::escape::unescape(&attr.value).ok()?;
                Some(value.trim().to_string())
            })
            .unwrap_or_default()
    })
}

/// The number in the shape ID `_x0000_s1025`. A shape with a name of its own
/// has it in `o:spid`.
fn shape_number(element: &BytesStart<'_>) -> Option<u32> {
    element.attributes().flatten().find_map(|attribute| {
        let is_id = matches!(attribute.key.local_name().as_ref(), "id" | "spid");
        let value = attribute.value.trim();
        value
            .strip_prefix("_x0000_s")
            .filter(|_| is_id)?
            .parse()
            .ok()
    })
}

/// An outermost VML `shape` element and, for a note or a control, the places of
/// the texts that say what it is.
#[derive(Debug)]
pub(crate) struct ScannedShape<'a> {
    range: Range<usize>,
    /// The number in its shape ID.
    pub(crate) id: Option<u32>,
    is_note: bool,
    /// Whether it stands on the grid without being a note.
    is_control: bool,
    /// The type in its first `ClientData` element, such as `Button`.
    pub(crate) object_type: Option<String>,
    /// Local name and text range of the elements in `ClientData`: those in
    /// [`NOTE_FIELDS`] of a note, all of a control.
    fields: Vec<(&'a str, Range<usize>)>,
    /// The content of the text box of a control.
    pub(crate) text_box: Option<Range<usize>>,
}

/// Elements of a note that say where it is.
const NOTE_FIELDS: [&str; 3] = ["Row", "Column", "Anchor"];

/// Elements of a control that name cells: the linked cell, the list range, and
/// the cell that a text box shows.
const LINK_ELEMENTS: [&str; 3] = ["FmlaLink", "FmlaRange", "FmlaTxbx"];

/// VML elements other than `shape` that draw something.
const OTHER_DRAWN_ELEMENTS: [&str; 10] = [
    "arc",
    "background",
    "curve",
    "group",
    "image",
    "line",
    "oval",
    "polyline",
    "rect",
    "roundrect",
];

impl<'a> ScannedShape<'a> {
    /// Remember the element `name`, whose tag has its name at `name_start` and
    /// which holds `text`, if it is a wanted one in `ClientData`.
    fn add_field(
        &mut self,
        namespaces: &NamespaceResolver,
        name: QName<'_>,
        vml: &'a str,
        name_start: usize,
        text: Range<usize>,
    ) {
        let local_name = name.local_name();
        let is_wanted = if self.is_control {
            local_name.as_ref() != "ClientData"
        } else {
            self.is_note && NOTE_FIELDS.contains(&local_name.as_ref())
        };
        if !is_wanted || !in_namespace(&namespaces.resolve_element(name).0, EXCEL_NS, b"x") {
            return;
        }
        let name_end = name_start + name.as_ref().len();
        let local_start = name_end - local_name.as_ref().len();
        if let Some(name) = vml.get(local_start..name_end) {
            self.fields.push((name, text));
        }
    }

    /// Text range of the first element called `name` in `ClientData`.
    pub(crate) fn field(&self, name: &str) -> Option<Range<usize>> {
        let mut fields = self.fields.iter();
        fields
            .find(|(field, _)| *field == name)
            .map(|(_, range)| range.clone())
    }

    /// The cell of the note, or `None` when the shape does not name one.
    fn cell(&self, vml: &str) -> Option<NoteCell> {
        let number =
            |name: &str| -> Option<u32> { vml.get(self.field(name)?)?.trim().parse().ok() };
        Some((number("Row")?, number("Column")?))
    }
}

#[cfg(test)]
thread_local! {
    /// How many bytes of VML drawings this thread has scanned.
    pub(crate) static SCANNED_BYTES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// What one pass over a VML drawing finds.
#[derive(Debug, Default)]
pub(crate) struct VmlScan<'a> {
    /// The closed outermost shapes in document order, up to the first place
    /// where the markup cannot be read.
    pub(crate) shapes: Vec<ScannedShape<'a>>,
    /// Whether all of the markup was read and every shape is closed.
    is_complete: bool,
    /// Whether something other than shapes is drawn.
    draws_more: bool,
}

impl<'a> VmlScan<'a> {
    pub(crate) fn of(vml: &'a str) -> Self {
        let mut scan = Self::default();
        scan.is_complete = scan.read(vml).is_some();
        scan
    }

    /// `vml`, the text that was scanned, without the shapes that `is_removed`
    /// selects. Everything else keeps its bytes. `None` when nothing drawn
    /// remains.
    pub(crate) fn without_shapes(
        &self,
        vml: &str,
        is_removed: impl Fn(&ScannedShape<'_>) -> bool,
    ) -> Option<Vec<u8>> {
        let removed = self.shapes.iter().filter(|shape| is_removed(shape));
        let edits: Vec<TextEdit> = removed.map(|shape| removal(vml, &shape.range)).collect();
        if edits.len() == self.shapes.len() && !self.draws_more {
            return None;
        }
        splice(vml, edits).map(String::into_bytes)
    }

    /// Collect the shapes. Returns `None` if the markup cannot be parsed or a
    /// shape is not closed.
    fn read(&mut self, vml: &'a str) -> Option<()> {
        #[cfg(test)]
        SCANNED_BYTES.with(|bytes| bytes.set(bytes.get() + vml.len()));
        let bom = byte_order_mark_len(vml);
        let mut reader = lenient_reader(vml.get(bom..)?);
        let mut namespaces = NamespaceResolver::new();
        // The shape currently open, whose range ends where it starts, and the
        // number of open shapes inside it.
        let mut open_shape: Option<(ScannedShape<'a>, usize)> = None;
        // Start of the content of the element last opened in the shape.
        let mut text_start = 0;
        let mut text_box_start = None;

        loop {
            let event_start = bom + usize::try_from(reader.buffer_position()).ok()?;
            let event = reader.read_event().ok()?;
            let event_end = bom + usize::try_from(reader.buffer_position()).ok()?;
            namespaces.observe(&event).ok()?;
            match event {
                Event::Start(ref e) | Event::Empty(ref e) => {
                    let is_empty = matches!(event, Event::Empty(_));
                    let Some((shape, nested)) = open_shape.as_mut() else {
                        if !is_vml(&namespaces, e.name()) {
                            continue;
                        }
                        let local_name = e.local_name();
                        if local_name.as_ref() != "shape" {
                            self.draws_more |= OTHER_DRAWN_ELEMENTS.contains(&local_name.as_ref());
                            continue;
                        }
                        let shape = ScannedShape {
                            range: event_start..event_end,
                            id: shape_number(e),
                            is_note: false,
                            is_control: false,
                            object_type: None,
                            fields: Vec::new(),
                            text_box: None,
                        };
                        if is_empty {
                            self.shapes.push(shape);
                        } else {
                            open_shape = Some((shape, 0));
                            text_box_start = None;
                        }
                        continue;
                    };
                    text_start = event_end;
                    if let Some(object_type) = client_data_type(&namespaces, e) {
                        let is_note = object_type == "Note";
                        shape.is_note |= is_note;
                        shape.is_control |= !is_note;
                        shape.object_type.get_or_insert(object_type);
                    } else if is_empty {
                        let text = event_end..event_end;
                        shape.add_field(&namespaces, e.name(), vml, event_start + 1, text);
                    } else if is_vml(&namespaces, e.name()) {
                        match e.local_name().as_ref() {
                            "shape" => *nested += 1,
                            "textbox" => text_box_start = Some(event_end),
                            _ => {}
                        }
                    }
                }
                Event::End(ref e) => {
                    let Some((shape, nested)) = open_shape.as_mut() else {
                        continue;
                    };
                    if !is_vml(&namespaces, e.name()) {
                        let text = text_start..event_start;
                        shape.add_field(&namespaces, e.name(), vml, event_start + 2, text);
                        continue;
                    }
                    match e.local_name().as_ref() {
                        "textbox" => {
                            if let Some(start) = text_box_start.take() {
                                shape.text_box.get_or_insert(start..event_start);
                            }
                        }
                        "shape" if *nested > 0 => *nested -= 1,
                        "shape" => {
                            shape.range.end = event_end;
                            self.shapes
                                .extend(open_shape.take().map(|(shape, _)| shape));
                        }
                        _ => {}
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        open_shape.is_none().then_some(())
    }
}

/// The outermost VML shapes in document order. Returns `None` if the markup
/// cannot be parsed or a shape is not closed.
fn scan_vml_shapes(vml: &str) -> Option<Vec<ScannedShape<'_>>> {
    let scan = VmlScan::of(vml);
    scan.is_complete.then_some(scan.shapes)
}

/// New text for a range of a document.
pub(crate) type TextEdit = (Range<usize>, String);

/// The edit that cuts `range` and one line break after it.
fn removal(vml: &str, range: &Range<usize>) -> TextEdit {
    let rest = vml.get(range.end..).unwrap_or_default();
    let line_break = if rest.starts_with("\r\n") {
        2
    } else {
        usize::from(rest.starts_with('\n'))
    };
    (range.start..range.end + line_break, String::new())
}

/// `text` with each range replaced by its new content. The edits are in
/// document order and do not overlap.
pub(crate) fn splice(text: &str, edits: Vec<TextEdit>) -> Option<String> {
    let mut result = String::with_capacity(text.len());
    let mut cursor = 0;
    for (range, content) in edits {
        result.push_str(text.get(cursor..range.start)?);
        result.push_str(&content);
        cursor = range.end;
    }
    result.push_str(text.get(cursor..)?);
    Some(result)
}

/// Write a single VML shape element for a comment to the output string.
fn write_vml_shape(
    out: &mut String,
    shape_id: usize,
    z_index: usize,
    anchor: &str,
    (row_0, col_0): NoteCell,
    namespaces: &str,
) {
    use std::fmt::Write;
    let _ = write!(out, " <v:shape id=\"_x0000_s{}\"", shape_id);
    out.push_str(" type=\"#_x0000_t202\"");
    let _ = write!(
        out,
        " style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;\
         width:108pt;height:59.25pt;z-index:{};visibility:hidden\"",
        z_index
    );
    let _ = writeln!(
        out,
        " fillcolor=\"#ffffe1\" o:insetmode=\"auto\"{namespaces}>"
    );
    out.push_str("  <v:fill color2=\"#ffffe1\"/>\n");
    out.push_str("  <v:shadow on=\"t\" color=\"black\" obscured=\"t\"/>\n");
    out.push_str("  <v:path o:connecttype=\"none\"/>\n");
    out.push_str("  <v:textbox/>\n");
    out.push_str("  <x:ClientData ObjectType=\"Note\">\n");
    out.push_str("   <x:MoveWithCells/>\n");
    out.push_str("   <x:SizeWithCells/>\n");
    let _ = writeln!(out, "   <x:Anchor>{}</x:Anchor>", anchor);
    let _ = writeln!(out, "   <x:Row>{}</x:Row>", row_0);
    let _ = writeln!(out, "   <x:Column>{}</x:Column>", col_0);
    out.push_str("  </x:ClientData>\n");
    out.push_str(" </v:shape>\n");
}

/// Compute the 8-value anchor string for a comment box near a cell.
///
/// Format: "LeftCol, LeftOff, TopRow, TopOff, RightCol, RightOff, BottomRow, BottomOff"
/// Offsets are in Excel internal units (EMU/15). We use zero offsets for simplicity.
fn comment_anchor(col: u32, row: u32) -> String {
    let left_col = col;
    let top_row = if row > 1 { row - 2 } else { 0 };
    let right_col = col + DEFAULT_COMMENT_WIDTH_COLS;
    let bottom_row = top_row + DEFAULT_COMMENT_HEIGHT_ROWS;
    format!("{left_col}, 15, {top_row}, 10, {right_col}, 15, {bottom_row}, 4")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_build_vml_drawing_single_cell() {
        let vml = build_vml_drawing(&["A1"]);
        assert!(vml.contains("xmlns:v=\"urn:schemas-microsoft-com:vml\""));
        assert!(vml.contains("<x:Row>0</x:Row>"));
        assert!(vml.contains("<x:Column>0</x:Column>"));
        assert!(vml.contains("ObjectType=\"Note\""));
        assert!(vml.contains("_x0000_t202"));
        assert!(vml.contains("fillcolor=\"#ffffe1\""));
    }

    #[test]
    fn test_build_vml_drawing_multiple_cells() {
        let vml = build_vml_drawing(&["A1", "C5"]);
        assert!(vml.contains("<x:Row>0</x:Row>"));
        assert!(vml.contains("<x:Column>0</x:Column>"));
        assert!(vml.contains("<x:Row>4</x:Row>"));
        assert!(vml.contains("<x:Column>2</x:Column>"));
        assert!(vml.contains("_x0000_s1025"));
        assert!(vml.contains("_x0000_s1026"));
    }

    #[test]
    fn test_build_vml_drawing_empty() {
        let vml = build_vml_drawing(&[]);
        assert!(vml.contains("<o:shapelayout"));
        assert!(vml.contains("<v:shapetype"));
        assert!(!vml.contains("<v:shape id="));
    }

    #[test]
    fn built_shapes_name_their_cells() {
        let vml = build_vml_drawing(&["B3", "D10"]);
        assert_eq!(note_cells(&vml), [(2, 1), (9, 3)]);
    }

    #[test]
    fn test_comment_anchor_format() {
        let anchor = comment_anchor(1, 1);
        assert!(anchor.contains(", "));
        let parts: Vec<&str> = anchor.split(", ").collect();
        assert_eq!(parts.len(), 8);
    }

    const VML_NS_HEADER: &str = "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">";

    #[test]
    fn test_strip_comment_shapes_single_quoted_object_type() {
        let vml = format!(
            "{VML_NS_HEADER}\n<v:shape id='c1'><x:ClientData ObjectType='Note'><x:Row>0</x:Row></x:ClientData></v:shape>\n<v:shape id='b1'><x:ClientData ObjectType='Button'/></v:shape>\n</xml>\n"
        );
        let out =
            String::from_utf8(strip_vml_comment_shapes_from_vml(vml.as_bytes()).unwrap()).unwrap();
        assert!(!out.contains("c1"), "{out}");
        assert!(out.contains("<v:shape id='b1'><x:ClientData ObjectType='Button'/></v:shape>"));
        assert!(out.trim_end().ends_with("</xml>"));
    }

    #[test]
    fn test_strip_comment_shapes_whitespace_and_newlines_in_attributes() {
        let vml = format!(
            "{VML_NS_HEADER}\n<v:shape\n id=\"c1\"><x:ClientData\n   ObjectType = \"Note\"\n></x:ClientData></v:shape\n>\n<v:shape\tid=\"b1\"><x:ClientData ObjectType=\"Drop\"/></v:shape>\n</xml>\n"
        );
        let out =
            String::from_utf8(strip_vml_comment_shapes_from_vml(vml.as_bytes()).unwrap()).unwrap();
        assert!(!out.contains("c1"), "{out}");
        assert!(out.contains("<v:shape\tid=\"b1\">"));
    }

    #[test]
    fn test_strip_comment_shapes_alternate_vml_prefix() {
        let vml = "<xml xmlns:s=\"urn:schemas-microsoft-com:vml\" xmlns:e=\"urn:schemas-microsoft-com:office:excel\">\n<s:shape id=\"c1\"><e:ClientData ObjectType=\"Note\"/></s:shape>\n<s:shape id=\"b1\"><e:ClientData ObjectType=\"Button\"/></s:shape>\n</xml>\n";
        let out =
            String::from_utf8(strip_vml_comment_shapes_from_vml(vml.as_bytes()).unwrap()).unwrap();
        assert!(!out.contains("c1"), "{out}");
        assert!(out.contains("<s:shape id=\"b1\"><e:ClientData ObjectType=\"Button\"/></s:shape>"));
        assert!(out.starts_with("<xml xmlns:s="));
    }

    #[test]
    fn test_strip_comment_shapes_preserves_surrounding_content() {
        let vml = format!(
            "{VML_NS_HEADER}\n <o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>\n<v:shapetype id=\"_x0000_t201\"/>\n<v:shape id=\"b1\"><x:ClientData ObjectType=\"Button\"/></v:shape>\n<v:shapetype id=\"_x0000_t202\"/>\n<v:shape id=\"c1\"><x:ClientData ObjectType=\"Note\"/></v:shape>\n<v:rect id=\"r1\"/>\n</xml>\n"
        );
        let out =
            String::from_utf8(strip_vml_comment_shapes_from_vml(vml.as_bytes()).unwrap()).unwrap();
        assert!(!out.contains("c1"), "{out}");
        for kept in [
            "<o:shapelayout",
            "_x0000_t201",
            "_x0000_t202",
            "id=\"b1\"",
            "<v:rect id=\"r1\"/>",
        ] {
            assert!(out.contains(kept), "missing {kept}: {out}");
        }
        assert_eq!(out.matches("</xml>").count(), 1);
    }

    #[test]
    fn test_strip_comment_shapes_only_comments_returns_none() {
        let vml = build_vml_drawing(&["A1", "B2"]);
        assert!(strip_vml_comment_shapes_from_vml(vml.as_bytes()).is_none());
    }

    #[test]
    fn test_strip_comment_shapes_ignores_foreign_namespace_lookalikes() {
        // A `shape` element outside the VML namespace is not a VML shape, and a
        // `ClientData` element outside the Excel namespace does not mark a note.
        let vml = format!(
            "{VML_NS_HEADER}<other:shape xmlns:other=\"urn:other\" id=\"f1\"/><v:shape id=\"k1\"><y:ClientData xmlns:y=\"urn:other\" ObjectType=\"Note\"/></v:shape></xml>"
        );
        let out =
            String::from_utf8(strip_vml_comment_shapes_from_vml(vml.as_bytes()).unwrap()).unwrap();
        assert!(out.contains("id=\"f1\""));
        assert!(out.contains("id=\"k1\""));
    }

    #[test]
    fn test_strip_comment_shapes_then_merge_has_no_stale_notes() {
        let mut vml = build_vml_drawing(&["A1"]);
        let button = " <v:shape id='_x0000_s2000' type='#_x0000_t201'><x:ClientData ObjectType='Button'/></v:shape>\n";
        vml.insert_str(vml.rfind("</xml>").unwrap(), button);
        let vml = vml.replace("ObjectType=\"Note\"", "ObjectType='Note'");

        let stripped = strip_vml_comment_shapes_from_vml(vml.as_bytes()).unwrap();
        let merged = String::from_utf8(merge_vml_comments(&stripped, &["C3"], 3000)).unwrap();
        assert_eq!(note_cells(&merged), [(2, 2)]);
        assert!(merged.contains("_x0000_s2000"));
    }

    #[test]
    fn test_strip_comment_shapes_never_panics() {
        for input in [
            "",
            "<xml>",
            "<v:shape ",
            "<v:shape id='a'>",
            "</v:shape><v:shape id='a'></v:shape>",
            "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:shape><v:shape></v:shape>",
            "\u{0}\u{ff}<",
        ] {
            let _ = strip_vml_comment_shapes_from_vml(input.as_bytes());
        }
    }

    #[test]
    fn test_strip_comment_shapes_cost_does_not_grow_with_namespace_declarations() {
        use std::time::{Duration, Instant};

        let head = r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">"#;
        let shapes = r#"<v:shape id="note"><x:ClientData ObjectType="Note"/></v:shape><v:shape id="button"><x:ClientData ObjectType="Button"/></v:shape></xml>"#;
        let levels = 50_000;
        let deep = format!(
            "{head}{}{}{}{shapes}",
            r#"<p:x xmlns:p="urn:p">"#.repeat(levels),
            "<a/>".repeat(levels),
            "</p:x>".repeat(levels)
        );
        let declarations: String = (0..20_000)
            .map(|i| format!(r#" xmlns:p{i}="urn:p""#))
            .collect();
        let wide = format!(
            "{head}<w{declarations}>{}</w>{shapes}",
            "<a/>".repeat(100_000)
        );
        let control = format!("{head}{}{shapes}", "<a/>".repeat(500_000));
        let timed = |xml: &str| {
            let started = Instant::now();
            let stripped = strip_vml_comment_shapes_from_vml(xml.as_bytes()).unwrap();
            let stripped = String::from_utf8(stripped).unwrap();
            assert!(!stripped.contains(r#"id="note""#));
            assert!(stripped.contains(r#"id="button""#));
            started.elapsed()
        };
        let control_time = timed(&control);
        let bound = control_time * 20 + Duration::from_secs(2);
        for (name, xml) in [("deep", deep), ("wide", wide)] {
            let elapsed = timed(&xml);
            assert!(
                elapsed < bound,
                "{name}: {elapsed:?} exceeds {bound:?} (control {control_time:?})"
            );
        }
    }

    /// The cells of the note shapes, in document order.
    fn note_cells(vml: &str) -> Vec<NoteCell> {
        let shapes = scan_vml_shapes(vml).unwrap();
        let notes = shapes.iter().filter(|shape| shape.is_note);
        notes.map(|shape| shape.cell(vml).unwrap()).collect()
    }

    #[test]
    fn sync_adds_and_cuts_only_the_shapes_that_differ() {
        let vml = build_vml_drawing(&["A1", "B2"]).replace("108pt", "300pt");
        let same = sync_note_shapes(vml.as_bytes(), &[(1, 1), (0, 0)]).unwrap();
        assert!(matches!(same, Cow::Borrowed(_)));

        let synced = sync_note_shapes(vml.as_bytes(), &[(1, 1), (4, 2), (4, 2)]).unwrap();
        let synced = String::from_utf8(synced.into_owned()).unwrap();
        assert_eq!(note_cells(&synced), [(1, 1), (4, 2)]);
        assert_eq!(synced.matches("300pt").count(), 1);
        assert!(synced.contains("id=\"_x0000_s1027\""), "{synced}");
        assert!(synced.contains("z-index:3"), "{synced}");
    }

    #[test]
    fn sync_reads_other_prefixes_and_declares_its_own() {
        let vml = "\u{feff}<?xml version='1.0'?><xml xmlns:s=\"urn:schemas-microsoft-com:vml\" xmlns:e='urn:schemas-microsoft-com:office:excel'><s:shape id='_x0000_s99999999999999999999'><e:ClientData ObjectType='Note'><e:Row> 3 </e:Row><e:Column>4</e:Column></e:ClientData></s:shape></xml><!-- end -->";
        let synced = sync_note_shapes(vml.as_bytes(), &[(3, 4), (0, 0)]).unwrap();
        let synced = String::from_utf8(synced.into_owned()).unwrap();
        assert_eq!(note_cells(&synced), [(3, 4), (0, 0)]);
        assert!(synced.ends_with("</xml><!-- end -->"), "{synced}");
        let start = vml.find("</xml>").unwrap();
        assert_eq!(synced[..start], vml[..start]);
        for prefix in ["v", "o", "x"] {
            assert!(synced.contains(&format!(" xmlns:{prefix}=\"")), "{prefix}");
        }
    }

    #[test]
    fn sync_refuses_note_shapes_that_it_cannot_place() {
        let vml = build_vml_drawing(&["A1"]);
        for broken in [
            vml.replace("<x:Row>0</x:Row>", ""),
            vml.replace("<x:Row>0</x:Row>", "<x:Row>-1</x:Row>"),
            vml.replace("</v:shape>", ""),
            String::new(),
        ] {
            assert!(sync_note_shapes(broken.as_bytes(), &[(0, 0), (1, 1)]).is_none());
        }
    }

    #[test]
    fn moved_shapes_keep_their_size_and_stay_on_the_grid() {
        let vml = build_vml_drawing(&["B3", "C9", "D1"]).replace("108pt", "300pt");
        let moved = move_note_shapes(vml.as_bytes(), |(row, column)| match row {
            2 => Some((1_048_575, column + 1)),
            8 => None,
            _ => Some((row, column)),
        });
        let moved = String::from_utf8(moved.unwrap()).unwrap();
        assert_eq!(note_cells(&moved), [(1_048_575, 2), (0, 3)]);
        assert_eq!(moved.matches("300pt").count(), 2);
        assert!(
            moved.contains("<x:Anchor>3, 15, 1048571, 10, 5, 15, 1048575, 4</x:Anchor>"),
            "{moved}"
        );
        assert!(moved.contains(&format!("<x:Anchor>{}</x:Anchor>", comment_anchor(4, 1))));

        assert_eq!(
            move_anchor("0, 0, 1, 0, 2, 0, 3, 0", (5, 5), (0, 0)).as_deref(),
            Some("0, 0, 0, 0, 2, 0, 2, 0")
        );
        assert_eq!(move_anchor("1, 2, 3", (0, 0), (1, 1)), None);
        assert!(move_note_shapes(vml.as_bytes(), |_| None).is_none());
    }
}
