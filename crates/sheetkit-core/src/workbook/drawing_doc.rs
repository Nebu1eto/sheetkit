//! Spreadsheet drawing parts kept as XML text.
//!
//! The typed drawing model covers only what SheetKit writes itself, so a part
//! is never rebuilt from it. [`DrawingDoc`] holds the text of a part next to an
//! index of its anchors. An edit inserts, cuts or changes single spans of the
//! text and leaves every other byte as it was.
//!
//! Elements and relationship attributes are recognized by namespace, never by
//! prefix.

use std::ops::Range;

use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{QName, ResolveResult};
use sheetkit_xml::drawing::{SLICER_DRAWING_2010_NS, SLICER_DRAWING_2012_NS};
use sheetkit_xml::namespace_resolver::NamespaceResolver;
use sheetkit_xml::namespaces::{
    DRAWING_ML, DRAWING_ML_CHART, DRAWING_ML_SPREADSHEET, MC, RELATIONSHIPS,
};
use sheetkit_xml::raw::MAX_FRAGMENT_DEPTH;

use super::aux::{aux_part_error, decode_aux_xml};
use super::io::budget_error_or;
use crate::error::{Error, Result};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

/// Prefixes that the anchors SheetKit writes rely on, with their namespaces.
const ANCHOR_NAMESPACES: [(&str, &str); 3] = [
    ("xdr", DRAWING_ML_SPREADSHEET),
    ("a", DRAWING_ML),
    ("r", RELATIONSHIPS),
];

/// Bytes charged to the element budget for one retained string.
const STRING_BYTES: usize = 48;

/// What an anchor holds.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum AnchorObject {
    Picture,
    Chart,
    Shape,
    /// The frame that draws the slicer of this name.
    Slicer {
        name: String,
    },
    /// A group. Pictures and shapes in it are not listed on their own.
    Group,
    Connector,
    /// Anything else, for example a diagram or ink.
    Other,
}

/// Ids that a span of the part uses.
#[derive(Debug, Clone, Default)]
struct UsedIds {
    /// Every attribute in the relationships namespace.
    relationships: Vec<String>,
    /// The largest `cNvPr` id.
    max_object: u32,
}

impl UsedIds {
    fn merge(&mut self, other: Self) {
        self.relationships.extend(other.relationships);
        self.max_object = self.max_object.max(other.max_object);
    }
}

/// One anchor of a drawing. An anchor inside `mc:AlternateContent` is listed
/// as its first `mc:Choice` shows it.
#[derive(Debug, Clone)]
pub(crate) struct AnchorInfo {
    /// Bytes to cut: the anchor element, or the `mc:AlternateContent` around it
    /// when that holds no other anchor.
    range: Range<usize>,
    /// Zero-based column and row of the top left cell.
    pub from: Option<(u32, u32)>,
    /// Width and height in EMU: those of the picture, else of the anchor.
    pub extent: Option<(u64, u64)>,
    pub object: AnchorObject,
    /// Relationship id of the image that a picture embeds.
    pub embed_rid: Option<String>,
    /// Relationship id of the chart in a chart frame.
    pub chart_rid: Option<String>,
    ids: UsedIds,
}

impl AnchorInfo {
    /// Every relationship id that the anchor uses, in document order and with
    /// repetitions.
    pub(crate) fn relationship_ids(&self) -> &[String] {
        &self.ids.relationships
    }

    /// The slicer that the anchor draws.
    pub(crate) fn slicer_name(&self) -> Option<&str> {
        match &self.object {
            AnchorObject::Slicer { name } => Some(name),
            _ => None,
        }
    }
}

/// How an anchor follows structural edits (ECMA-376 ST_EditAs).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum EditAs {
    /// Both markers follow their cells. The default.
    TwoCell,
    /// The anchor moves with its first cell and keeps its size.
    OneCell,
    /// The anchor stays where it is.
    Absolute,
}

/// A zero-based column or row number and the bytes of its text.
#[derive(Debug, Clone)]
struct Coordinate {
    value: u32,
    span: Range<usize>,
}

/// An `xdr:from` or `xdr:to` element.
#[derive(Debug, Clone)]
struct Marker {
    col: Coordinate,
    row: Coordinate,
}

/// The markers of one anchor element. Copies of an anchor in other branches of
/// `mc:AlternateContent` have markers of their own.
#[derive(Debug, Clone)]
struct AnchorMarkers {
    /// Offset of the anchor element.
    start: usize,
    edit_as: EditAs,
    from: Option<Marker>,
    to: Option<Marker>,
    /// Whether the anchor kind requires an end marker.
    has_end: bool,
}

/// Where the root element ends.
#[derive(Debug, Clone)]
enum RootEnd {
    /// Offset of the end tag.
    Tag(usize),
    /// Offset of the `/>` of an empty root with this name.
    SelfClosed { at: usize, name: String },
}

/// The anchors of a drawing part, with offsets into its text.
#[derive(Debug, Clone)]
pub(crate) struct DrawingIndex {
    anchors: Vec<AnchorInfo>,
    markers: Vec<AnchorMarkers>,
    /// Ids used outside of the listed anchors.
    other_ids: UsedIds,
    /// Child elements of the root that no listed anchor covers.
    other_children: usize,
    /// Whether the root binds each prefix of [`ANCHOR_NAMESPACES`].
    bound_prefixes: [bool; ANCHOR_NAMESPACES.len()],
    root_end: RootEnd,
}

impl DrawingIndex {
    /// Index the drawing part at `path`.
    ///
    /// Fails with `Error::XmlDeserialize` naming `path` when the part is not
    /// UTF-8, not well-formed, no spreadsheet drawing, or nested deeper than
    /// captured fragments may be, and with the resource-limit error when the
    /// active element budget does not cover the index.
    pub(crate) fn scan(path: &str, bytes: &[u8]) -> Result<Self> {
        Scanner::new(path).run(decode_aux_xml(path, bytes)?)
    }

    /// The anchors in document order.
    pub(crate) fn anchors(&self) -> &[AnchorInfo] {
        &self.anchors
    }

    /// Check that [`DrawingDoc::move_markers`] with the same arguments would
    /// succeed.
    pub(crate) fn check_move<F>(&self, path: &str, move_point: F) -> Result<()>
    where
        F: FnMut(u32, u32) -> Result<(u32, u32)>,
    {
        self.marker_changes(path, move_point).map(drop)
    }

    /// The new number for every marker coordinate that a move changes.
    fn marker_changes<F>(&self, path: &str, mut move_point: F) -> Result<Vec<(Range<usize>, u32)>>
    where
        F: FnMut(u32, u32) -> Result<(u32, u32)>,
    {
        let mut changes = Vec::new();
        let mut change = |old: &Coordinate, new: u32| {
            if new != old.value {
                changes.push((old.span.clone(), new));
            }
        };
        let mut moved = |marker: &Marker| -> Result<(u32, u32)> {
            let (col, row) = move_point(marker.col.value, marker.row.value)?;
            Ok((
                keep_on_grid(marker.col.value, col, MAX_COLUMNS),
                keep_on_grid(marker.row.value, row, MAX_ROWS),
            ))
        };
        for anchor in &self.markers {
            if anchor.edit_as == EditAs::Absolute {
                continue;
            }
            let from = anchor.from.as_ref();
            let Some(from) = from.filter(|_| anchor.to.is_some() || !anchor.has_end) else {
                return Err(Error::InvalidArgument(format!(
                    "cannot move the drawing anchors in '{path}': an anchor has no valid cell marker"
                )));
            };
            let (from_col, from_row) = moved(from)?;
            if let Some(to) = &anchor.to {
                let (to_col, to_row) = if anchor.edit_as == EditAs::OneCell {
                    (
                        follow(to.col.value, from.col.value, from_col, MAX_COLUMNS),
                        follow(to.row.value, from.row.value, from_row, MAX_ROWS),
                    )
                } else {
                    moved(to)?
                };
                change(&to.col, to_col);
                change(&to.row, to_row);
            }
            change(&from.col, from_col);
            change(&from.row, from_row);
        }
        Ok(changes)
    }

    /// Apply `map` to every offset.
    fn map_offsets(&mut self, map: impl Fn(usize) -> usize) {
        let map_range = |range: &mut Range<usize>| *range = map(range.start)..map(range.end);
        for anchor in &mut self.anchors {
            map_range(&mut anchor.range);
        }
        for anchor in &mut self.markers {
            anchor.start = map(anchor.start);
            for marker in [&mut anchor.from, &mut anchor.to].into_iter().flatten() {
                map_range(&mut marker.col.span);
                map_range(&mut marker.row.span);
            }
        }
        match &mut self.root_end {
            RootEnd::Tag(at) | RootEnd::SelfClosed { at, .. } => *at = map(*at),
        }
    }
}

/// `new`, or the last index below `count` when the move leaves the grid. An
/// unchanged number is never touched.
fn keep_on_grid(old: u32, new: u32, count: u32) -> u32 {
    if new == old {
        old
    } else {
        new.min(count - 1)
    }
}

/// `value` moved by the distance from `old` to `new`.
fn follow(value: u32, old: u32, new: u32, count: u32) -> u32 {
    let moved = i64::from(value) + i64::from(new) - i64::from(old);
    let moved = u32::try_from(moved.max(0)).unwrap_or(u32::MAX);
    keep_on_grid(value, moved, count)
}

/// The text of a drawing part and the index of its anchors.
#[derive(Debug, Clone)]
pub(crate) struct DrawingDoc {
    xml: String,
    index: DrawingIndex,
}

impl DrawingDoc {
    /// A drawing without anchors.
    pub(crate) fn empty() -> Self {
        let declarations: String = ANCHOR_NAMESPACES
            .iter()
            .map(|(prefix, uri)| format!(" xmlns:{prefix}=\"{uri}\""))
            .collect();
        let xml = format!(
            "{}\n<xdr:wsDr{declarations}></xdr:wsDr>",
            super::XML_DECLARATION
        );
        let end = xml.len() - "</xdr:wsDr>".len();
        Self {
            xml,
            index: DrawingIndex {
                anchors: Vec::new(),
                markers: Vec::new(),
                other_ids: UsedIds::default(),
                other_children: 0,
                bound_prefixes: [true; ANCHOR_NAMESPACES.len()],
                root_end: RootEnd::Tag(end),
            },
        }
    }

    /// Read the drawing part at `path`; fails like [`DrawingIndex::scan`].
    pub(crate) fn parse(path: &str, bytes: &[u8]) -> Result<Self> {
        let index = DrawingIndex::scan(path, bytes)?;
        let xml = decode_aux_xml(path, bytes)?.to_string();
        Ok(Self { xml, index })
    }

    /// The part as it is saved.
    pub(crate) fn as_bytes(&self) -> &[u8] {
        self.xml.as_bytes()
    }

    pub(crate) fn index(&self) -> &DrawingIndex {
        &self.index
    }

    /// The anchors in document order.
    pub(crate) fn anchors(&self) -> &[AnchorInfo] {
        self.index.anchors()
    }

    /// Whether the root element has no child elements.
    pub(crate) fn is_empty(&self) -> bool {
        self.index.anchors.is_empty() && self.index.other_children == 0
    }

    /// An object id larger than every one in the part, and at least 2.
    pub(crate) fn next_object_id(&self) -> Result<u32> {
        let anchors = self.index.anchors.iter().map(|anchor| &anchor.ids);
        let largest = anchors
            .chain([&self.index.other_ids])
            .map(|ids| ids.max_object)
            .max();
        largest
            .unwrap_or(0)
            .max(1)
            .checked_add(1)
            .ok_or_else(|| Error::InvalidArgument("drawing object ID overflow".to_string()))
    }

    /// Whether anything in the part names the relationship `rid`.
    pub(crate) fn rel_id_in_use(&self, rid: &str) -> bool {
        let anchors = self.index.anchors.iter().map(|anchor| &anchor.ids);
        anchors
            .chain([&self.index.other_ids])
            .any(|ids| ids.relationships.iter().any(|used| used == rid))
    }

    /// Append one anchor, serialized with the prefixes `xdr`, `a` and `r`. A
    /// prefix that the root does not bind to its usual namespace is declared
    /// on the anchor.
    pub(crate) fn append_anchor(&mut self, anchor_xml: &str) -> Result<()> {
        let invalid = || Error::Internal("a drawing anchor was not serialized as one".to_string());
        let name_end = anchor_xml
            .find(|ch: char| ch.is_ascii_whitespace() || ch == '>' || ch == '/')
            .ok_or_else(invalid)?;
        let mut anchor = anchor_xml[..name_end].to_string();
        for ((prefix, uri), bound) in ANCHOR_NAMESPACES.iter().zip(self.index.bound_prefixes) {
            if !bound {
                anchor.push_str(&format!(" xmlns:{prefix}=\"{uri}\""));
            }
        }
        anchor.push_str(&anchor_xml[name_end..]);

        // Index the anchor in a document of its own, then move its offsets.
        let mut single = Self::empty();
        let RootEnd::Tag(prefix_len) = single.index.root_end else {
            return Err(invalid());
        };
        single.xml.insert_str(prefix_len, &anchor);
        let mut added = DrawingIndex::scan("new drawing anchor", single.as_bytes())?;
        let is_one_anchor = added.other_children == 0
            && added.anchors.len() == 1
            && added.anchors[0].range == (prefix_len..prefix_len + anchor.len());
        if !is_one_anchor {
            return Err(invalid());
        }

        let at = match &self.index.root_end {
            RootEnd::Tag(at) => {
                self.xml.insert_str(*at, &anchor);
                *at
            }
            RootEnd::SelfClosed { at, name } => {
                let content = format!(">{anchor}</{name}>");
                self.xml.replace_range(*at..*at + "/>".len(), &content);
                *at + 1
            }
        };
        self.index.root_end = RootEnd::Tag(at + anchor.len());
        added.map_offsets(|offset| offset - prefix_len + at);
        self.index.anchors.append(&mut added.anchors);
        self.index.markers.append(&mut added.markers);
        Ok(())
    }

    /// Cut the anchor at `index` out of the text and return it.
    pub(crate) fn remove_anchor(&mut self, index: usize) -> AnchorInfo {
        let anchor = self.index.anchors.remove(index);
        let cut = anchor.range.clone();
        self.xml.replace_range(cut.clone(), "");
        self.index
            .markers
            .retain(|markers| !cut.contains(&markers.start));
        self.index.map_offsets(|offset| {
            if offset >= cut.end {
                offset - cut.len()
            } else {
                offset
            }
        });
        anchor
    }

    /// Move the anchors with their cells. `move_point` maps a zero-based column
    /// and row to the new ones; its errors are returned, and the part is then
    /// unchanged. Returns whether a marker changed.
    ///
    /// The `editAs` attribute decides what moves: both markers on their own by
    /// default, both by the distance of the first marker for `oneCell`, and
    /// nothing for `absolute`. A marker that would leave the grid stays on its
    /// last row or column. All copies of an anchor in `mc:AlternateContent`
    /// move alike. An anchor without a readable marker is an
    /// `Error::InvalidArgument` naming `path`.
    pub(crate) fn move_markers<F>(&mut self, path: &str, move_point: F) -> Result<bool>
    where
        F: FnMut(u32, u32) -> Result<(u32, u32)>,
    {
        let mut changes = self.index.marker_changes(path, move_point)?;
        if changes.is_empty() {
            return Ok(false);
        }
        changes.sort_unstable_by_key(|(span, _)| span.start);
        let mut xml = String::with_capacity(self.xml.len() + changes.len());
        let mut copied = 0;
        for (span, value) in changes {
            xml.push_str(&self.xml[copied..span.start]);
            xml.push_str(&value.to_string());
            copied = span.end;
        }
        xml.push_str(&self.xml[copied..]);
        self.index = DrawingIndex::scan(path, xml.as_bytes())?;
        self.xml = xml;
        Ok(true)
    }
}

/// One end of an anchor.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Side {
    From,
    To,
}

/// Meaning of an open element.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Node {
    Root,
    /// `mc:AlternateContent` around whole anchors.
    AnchorChoice,
    /// A branch of [`Node::AnchorChoice`]; only the first choice is listed.
    AnchorBranch {
        listed: bool,
    },
    Anchor {
        listed: bool,
    },
    Marker(Side),
    /// A marker's `col` (`true`) or `row`.
    Coordinate(Side, bool),
    /// `mc:AlternateContent` around the object of a listed anchor.
    ObjectChoice,
    /// The first choice of [`Node::ObjectChoice`].
    ObjectBranch,
    Picture,
    PictureTransform,
    Frame,
    Other,
}

/// Namespaces that the index tells apart.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Family {
    Drawing,
    Main,
    Chart,
    Slicer,
    Compatibility,
    /// No namespace at all.
    Unbound,
    Other,
}

impl Family {
    fn of(namespace: &ResolveResult<'_>) -> Self {
        let ResolveResult::Bound(namespace) = namespace else {
            return match namespace {
                ResolveResult::Unbound => Self::Unbound,
                _ => Self::Other,
            };
        };
        match namespace.as_ref() {
            DRAWING_ML_SPREADSHEET => Self::Drawing,
            DRAWING_ML => Self::Main,
            DRAWING_ML_CHART => Self::Chart,
            SLICER_DRAWING_2010_NS | SLICER_DRAWING_2012_NS => Self::Slicer,
            MC => Self::Compatibility,
            _ => Self::Other,
        }
    }
}

/// A marker being read.
#[derive(Default)]
struct OpenMarker {
    col: Option<Coordinate>,
    row: Option<Coordinate>,
}

/// The content of an open `col` or `row` element.
struct OpenCoordinate {
    start: usize,
    text: String,
}

/// An open `mc:AlternateContent` around anchors.
struct OpenChoice {
    start: usize,
    /// Number of anchors listed before it.
    first_anchor: usize,
    ids: UsedIds,
}

/// Builds a [`DrawingIndex`] in one pass over the events of a part.
struct Scanner<'p> {
    path: &'p str,
    namespaces: NamespaceResolver,
    open: Vec<Node>,
    anchors: Vec<AnchorInfo>,
    markers: Vec<AnchorMarkers>,
    other_ids: UsedIds,
    other_children: usize,
    bound_prefixes: [bool; ANCHOR_NAMESPACES.len()],
    root_end: Option<RootEnd>,
    /// The listed anchor being read, and whether its object was found.
    anchor: Option<(AnchorInfo, bool)>,
    /// Markers of the anchor being read, listed or not.
    anchor_markers: Option<AnchorMarkers>,
    marker: OpenMarker,
    coordinate: Option<OpenCoordinate>,
    choice: Option<OpenChoice>,
    seen_anchor_choice: bool,
    seen_object_choice: bool,
}

impl<'p> Scanner<'p> {
    fn new(path: &'p str) -> Self {
        Self {
            path,
            namespaces: NamespaceResolver::new(),
            open: Vec::new(),
            anchors: Vec::new(),
            markers: Vec::new(),
            other_ids: UsedIds::default(),
            other_children: 0,
            bound_prefixes: [false; ANCHOR_NAMESPACES.len()],
            root_end: None,
            anchor: None,
            anchor_markers: None,
            marker: OpenMarker::default(),
            coordinate: None,
            choice: None,
            seen_anchor_choice: false,
            seen_object_choice: false,
        }
    }

    fn error(&self, error: impl std::fmt::Display) -> Error {
        aux_part_error(self.path, error)
    }

    fn charge(&self, bytes: usize) -> Result<()> {
        if sheetkit_xml::element_budget::charge(bytes as u64) {
            Ok(())
        } else {
            Err(budget_error_or(self.error("element budget exceeded")))
        }
    }

    fn run(mut self, xml: &str) -> Result<DrawingIndex> {
        // The reader skips a byte order mark without counting it.
        let text = xml.strip_prefix('\u{feff}').unwrap_or(xml);
        let base = xml.len() - text.len();
        let mut reader = quick_xml::Reader::from_reader(text.as_bytes());
        loop {
            let start = base + self.position(&reader)?;
            let event = reader.read_event().map_err(|error| self.error(error))?;
            let end = base + self.position(&reader)?;
            self.namespaces
                .observe(&event)
                .map_err(|error| self.error(error))?;
            match &event {
                Event::Start(element) => self.enter(element, start, end)?,
                Event::Empty(element) => {
                    self.enter(element, start, end)?;
                    if self.open.len() == 1 {
                        self.root_end = Some(RootEnd::SelfClosed {
                            at: end - "/>".len(),
                            name: element.name().as_ref().to_string(),
                        });
                    }
                    self.leave(end, end)?;
                }
                Event::End(_) => {
                    if self.open.len() == 1 {
                        self.root_end = Some(RootEnd::Tag(start));
                    }
                    self.leave(start, end)?;
                }
                Event::Text(content) => {
                    if let Some(open) = &mut self.coordinate {
                        open.text.push_str(&content.xml10_content());
                    }
                }
                Event::CData(content) => {
                    if let Some(open) = &mut self.coordinate {
                        open.text.push_str(&content.xml10_content());
                    }
                }
                Event::GeneralRef(reference) => {
                    if let Some(open) = &mut self.coordinate {
                        crate::utils::push_general_ref(&mut open.text, reference)
                            .map_err(|error| aux_part_error(self.path, error))?;
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        if !self.open.is_empty() {
            return Err(self.error("unclosed element at end of part"));
        }
        let Some(root_end) = self.root_end else {
            return Err(self.error("the part has no root element"));
        };
        Ok(DrawingIndex {
            anchors: self.anchors,
            markers: self.markers,
            other_ids: self.other_ids,
            other_children: self.other_children,
            bound_prefixes: self.bound_prefixes,
            root_end,
        })
    }

    fn position(&self, reader: &quick_xml::Reader<&[u8]>) -> Result<usize> {
        usize::try_from(reader.buffer_position())
            .map_err(|_| self.error("XML offset exceeds the address space"))
    }

    /// Handle a start tag at `start..end`.
    fn enter(&mut self, element: &BytesStart<'_>, start: usize, end: usize) -> Result<()> {
        if self.open.len() == MAX_FRAGMENT_DEPTH {
            return Err(self.error(format!(
                "the drawing nests elements deeper than {MAX_FRAGMENT_DEPTH} levels"
            )));
        }
        let (namespace, local) = self.namespaces.resolve_element(element.name());
        let family = Family::of(&namespace);
        let local = local.as_ref();
        let node = match self.open.last().copied() {
            None => self.enter_root(family, local)?,
            Some(parent) => self.enter_child(parent, family, local, element, start)?,
        };
        self.collect_ids(element, local)?;
        if let Node::Coordinate(..) = node {
            self.coordinate = Some(OpenCoordinate {
                start: end,
                text: String::new(),
            });
        }
        self.open.push(node);
        Ok(())
    }

    fn enter_root(&mut self, family: Family, local: &str) -> Result<Node> {
        // SheetKit 1.0 wrote the root without its prefix.
        let is_drawing = local == "wsDr" && matches!(family, Family::Drawing | Family::Unbound);
        if !is_drawing || self.root_end.is_some() {
            return Err(self.error("the part is not a spreadsheet drawing"));
        }
        for (bound, (prefix, uri)) in self.bound_prefixes.iter_mut().zip(ANCHOR_NAMESPACES) {
            let name = format!("{prefix}:x");
            let (namespace, _) = self.namespaces.resolve_element(QName(&name));
            *bound = matches!(namespace, ResolveResult::Bound(bound) if bound.as_ref() == uri);
        }
        Ok(Node::Root)
    }

    /// The meaning of an element below `parent`. Records what its tag tells.
    fn enter_child(
        &mut self,
        parent: Node,
        family: Family,
        local: &str,
        element: &BytesStart<'_>,
        start: usize,
    ) -> Result<Node> {
        let node = match (parent, family, local) {
            (Node::Root, Family::Compatibility, "AlternateContent") => {
                self.choice = Some(OpenChoice {
                    start,
                    first_anchor: self.anchors.len(),
                    ids: UsedIds::default(),
                });
                self.seen_anchor_choice = false;
                Node::AnchorChoice
            }
            (Node::AnchorChoice, Family::Compatibility, "Choice") => Node::AnchorBranch {
                listed: !std::mem::replace(&mut self.seen_anchor_choice, true),
            },
            (Node::AnchorChoice, Family::Compatibility, "Fallback") => {
                Node::AnchorBranch { listed: false }
            }
            (
                Node::Root | Node::AnchorBranch { .. },
                Family::Drawing,
                "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor",
            ) => {
                let listed = parent != Node::AnchorBranch { listed: false };
                self.enter_anchor(local, listed, element, start)?;
                Node::Anchor { listed }
            }
            (Node::Root, ..) => {
                self.other_children += 1;
                Node::Other
            }
            (Node::Anchor { .. }, Family::Drawing, "from" | "to") => {
                self.marker = OpenMarker::default();
                Node::Marker(if local == "from" {
                    Side::From
                } else {
                    Side::To
                })
            }
            (Node::Marker(side), Family::Drawing, "col" | "row") => {
                Node::Coordinate(side, local == "col")
            }
            (Node::Anchor { listed: true }, Family::Drawing, "ext") => {
                self.record_extent(element)?;
                Node::Other
            }
            (Node::Anchor { listed: true }, Family::Compatibility, "AlternateContent") => {
                self.seen_object_choice = false;
                Node::ObjectChoice
            }
            (Node::ObjectChoice, Family::Compatibility, "Choice")
                if !std::mem::replace(&mut self.seen_object_choice, true) =>
            {
                Node::ObjectBranch
            }
            (Node::Anchor { listed: true } | Node::ObjectBranch, Family::Drawing, _) => {
                self.enter_object(local)
            }
            (Node::Picture, Family::Main, "blip") => {
                let embed = self.relationship_attribute(element, "embed")?;
                if let Some((anchor, _)) = &mut self.anchor {
                    if anchor.embed_rid.is_none() {
                        anchor.embed_rid = embed;
                    }
                }
                Node::Other
            }
            (Node::Picture, Family::Main, "xfrm") => Node::PictureTransform,
            (Node::Picture, ..) => Node::Picture,
            (Node::PictureTransform, Family::Main, "ext") => {
                self.record_extent(element)?;
                Node::Other
            }
            (Node::Frame, Family::Chart, "chart") => {
                let rid = self.relationship_attribute(element, "id")?;
                if let Some((anchor, _)) = &mut self.anchor {
                    anchor.object = AnchorObject::Chart;
                    anchor.chart_rid = rid;
                }
                Node::Other
            }
            (Node::Frame, Family::Slicer, "slicer") => {
                let name = self.attribute(element, "name")?.unwrap_or_default();
                if let Some((anchor, _)) = &mut self.anchor {
                    anchor.object = AnchorObject::Slicer { name };
                }
                Node::Other
            }
            (Node::Frame, ..) => Node::Frame,
            _ => Node::Other,
        };
        Ok(node)
    }

    fn enter_anchor(
        &mut self,
        local: &str,
        listed: bool,
        element: &BytesStart<'_>,
        start: usize,
    ) -> Result<()> {
        self.charge(size_of::<AnchorMarkers>())?;
        let has_end = local == "twoCellAnchor";
        let edit_as = match self.attribute(element, "editAs")?.as_deref() {
            _ if local == "absoluteAnchor" => EditAs::Absolute,
            Some("oneCell") if has_end => EditAs::OneCell,
            Some("absolute") if has_end => EditAs::Absolute,
            _ => EditAs::TwoCell,
        };
        self.anchor_markers = Some(AnchorMarkers {
            start,
            edit_as,
            from: None,
            to: None,
            has_end,
        });
        if listed {
            self.charge(size_of::<AnchorInfo>())?;
            let anchor = AnchorInfo {
                range: start..start,
                from: None,
                extent: None,
                object: AnchorObject::Other,
                embed_rid: None,
                chart_rid: None,
                ids: UsedIds::default(),
            };
            self.anchor = Some((anchor, false));
        }
        Ok(())
    }

    /// Enter the element `local` that may be the object of the anchor.
    fn enter_object(&mut self, local: &str) -> Node {
        let Some((anchor, has_object)) = &mut self.anchor else {
            return Node::Other;
        };
        if *has_object {
            return Node::Other;
        }
        let (object, node) = match local {
            "pic" => (AnchorObject::Picture, Node::Picture),
            // What the frame holds is known later.
            "graphicFrame" => (AnchorObject::Other, Node::Frame),
            "sp" => (AnchorObject::Shape, Node::Other),
            "grpSp" => (AnchorObject::Group, Node::Other),
            "cxnSp" => (AnchorObject::Connector, Node::Other),
            _ => return Node::Other,
        };
        anchor.object = object;
        *has_object = true;
        node
    }

    /// Handle an end tag at `start..end`; both are the end of an empty tag.
    fn leave(&mut self, start: usize, end: usize) -> Result<()> {
        let Some(node) = self.open.pop() else {
            return Err(self.error("unexpected closing tag"));
        };
        match node {
            Node::Coordinate(_, is_col) => {
                if let Some(open) = self.coordinate.take() {
                    let slot = if is_col {
                        &mut self.marker.col
                    } else {
                        &mut self.marker.row
                    };
                    // An empty tag has no content that could be replaced.
                    if let (Ok(value), None) = (open.text.trim().parse(), &slot) {
                        *slot = Some(Coordinate {
                            value,
                            span: open.start..start,
                        });
                    }
                }
            }
            Node::Marker(side) => {
                let open = std::mem::take(&mut self.marker);
                if let (Some(col), Some(row), Some(anchor)) =
                    (open.col, open.row, &mut self.anchor_markers)
                {
                    let marker = Marker { col, row };
                    match side {
                        Side::From => anchor.from = Some(marker),
                        Side::To => anchor.to = Some(marker),
                    }
                }
            }
            Node::Anchor { .. } => {
                if let Some(markers) = self.anchor_markers.take() {
                    let from = markers.from.as_ref();
                    if let Some((mut anchor, _)) = self.anchor.take() {
                        anchor.from = from.map(|from| (from.col.value, from.row.value));
                        anchor.range.end = end;
                        self.anchors.push(anchor);
                    }
                    self.markers.push(markers);
                }
            }
            Node::AnchorChoice => {
                if let Some(choice) = self.choice.take() {
                    match self.anchors.get_mut(choice.first_anchor..) {
                        Some([anchor]) => {
                            anchor.range = choice.start..end;
                            anchor.ids.merge(choice.ids);
                        }
                        _ => {
                            self.other_children += 1;
                            self.other_ids.merge(choice.ids);
                        }
                    }
                }
            }
            _ => {}
        }
        Ok(())
    }

    /// Record the relationship ids and the object id in the tag of an element.
    fn collect_ids(&mut self, element: &BytesStart<'_>, local: &str) -> Result<()> {
        let mut found = UsedIds::default();
        let mut bytes = 0;
        for attribute in element.attributes().with_checks(false) {
            let attribute = attribute.map_err(|error| self.error(error))?;
            if local == "cNvPr" && attribute.key.as_ref() == "id" {
                found.max_object = attribute.value.trim().parse().unwrap_or(0);
            } else if attribute.key.as_ref().contains(':') {
                let (namespace, _) = self.namespaces.resolve_attribute(attribute.key);
                if is_relationships(&namespace) && !attribute.value.is_empty() {
                    let id = self.unescape(&attribute.value)?;
                    bytes += STRING_BYTES + id.len();
                    found.relationships.push(id);
                }
            }
        }
        if bytes > 0 {
            self.charge(bytes)?;
        }
        let ids = match (&mut self.anchor, &mut self.choice) {
            (Some((anchor, _)), _) => &mut anchor.ids,
            (None, Some(choice)) => &mut choice.ids,
            (None, None) => &mut self.other_ids,
        };
        ids.merge(found);
        Ok(())
    }

    fn record_extent(&mut self, element: &BytesStart<'_>) -> Result<()> {
        let number = |value: Option<String>| value.and_then(|value| value.trim().parse().ok());
        let cx = number(self.attribute(element, "cx")?);
        let cy = number(self.attribute(element, "cy")?);
        if let (Some((anchor, _)), Some(cx), Some(cy)) = (&mut self.anchor, cx, cy) {
            anchor.extent = Some((cx, cy));
        }
        Ok(())
    }

    /// The value of the attribute `name`, which has no prefix.
    fn attribute(&self, element: &BytesStart<'_>, name: &str) -> Result<Option<String>> {
        self.find_attribute(element, |key| key.as_ref() == name)
    }

    /// The non-empty value of an attribute in the relationships namespace.
    fn relationship_attribute(
        &self,
        element: &BytesStart<'_>,
        name: &str,
    ) -> Result<Option<String>> {
        let value = self.find_attribute(element, |key| {
            let (namespace, local) = self.namespaces.resolve_attribute(key);
            local.as_ref() == name && is_relationships(&namespace)
        })?;
        Ok(value.filter(|value| !value.is_empty()))
    }

    fn find_attribute(
        &self,
        element: &BytesStart<'_>,
        matches: impl Fn(QName<'_>) -> bool,
    ) -> Result<Option<String>> {
        for attribute in element.attributes().with_checks(false) {
            let attribute = attribute.map_err(|error| self.error(error))?;
            if matches(attribute.key) {
                return self.unescape(&attribute.value).map(Some);
            }
        }
        Ok(None)
    }

    fn unescape(&self, value: &str) -> Result<String> {
        quick_xml::escape::unescape(value)
            .map(|value| value.into_owned())
            .map_err(|error| self.error(error))
    }
}

fn is_relationships(namespace: &ResolveResult<'_>) -> bool {
    matches!(namespace, ResolveResult::Bound(namespace) if namespace.as_ref() == RELATIONSHIPS)
}

#[cfg(test)]
mod tests {
    use super::*;

    const PATH: &str = "xl/drawings/drawing1.xml";

    fn parse(xml: &str) -> DrawingDoc {
        DrawingDoc::parse(PATH, xml.as_bytes()).unwrap()
    }

    fn text(doc: &DrawingDoc) -> &str {
        std::str::from_utf8(doc.as_bytes()).unwrap()
    }

    /// The index of `doc` equals the one of its text read afresh.
    fn assert_index_is_current(doc: &DrawingDoc) {
        let fresh = DrawingIndex::scan(PATH, doc.as_bytes()).unwrap();
        assert_eq!(format!("{:?}", doc.index), format!("{fresh:?}"));
    }

    fn marker(name: &str, col: u32, row: u32) -> String {
        format!(
            "<xdr:{name}><xdr:col>{col}</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>6</xdr:rowOff></xdr:{name}>"
        )
    }

    fn two_cell(attributes: &str, from: (u32, u32), to: (u32, u32), object: &str) -> String {
        format!(
            "<xdr:twoCellAnchor{attributes}>{}{}{object}<xdr:clientData/></xdr:twoCellAnchor>",
            marker("from", from.0, from.1),
            marker("to", to.0, to.1)
        )
    }

    fn shape(id: u32) -> String {
        format!("<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"{id}\" name=\"s\"/><xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp>")
    }

    fn picture(id: u32, attributes: &str) -> String {
        format!(
            "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"{id}\" name=\"p\"><a:extLst><a:ext uri=\"x\" cx=\"1\" cy=\"1\"/></a:extLst></xdr:cNvPr></xdr:nvPicPr><xdr:blipFill><a:blip {attributes}/></xdr:blipFill><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"952500\" cy=\"190500\"/></a:xfrm></xdr:spPr></xdr:pic>"
        )
    }

    fn slicer_frame(id: u32, name: &str) -> String {
        format!(
            "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{id}\" name=\"f\"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri=\"{SLICER_DRAWING_2010_NS}\"><sle:slicer xmlns:sle=\"{SLICER_DRAWING_2010_NS}\" name=\"{name}\"/></a:graphicData></a:graphic></xdr:graphicFrame>"
        )
    }

    fn drawing(content: &str) -> String {
        format!(
            "<?xml version=\"1.0\"?>\r\n<xdr:wsDr xmlns:xdr=\"{DRAWING_ML_SPREADSHEET}\" xmlns:a=\"{DRAWING_ML}\" xmlns:r=\"{RELATIONSHIPS}\" xmlns:mc=\"{MC}\">\n{content}\n</xdr:wsDr>"
        )
    }

    /// A slicer the way Excel writes it, with a shape for other applications.
    fn wrapped_slicer() -> String {
        format!(
            "<mc:AlternateContent><mc:Choice xmlns:sle15=\"{SLICER_DRAWING_2012_NS}\" Requires=\"sle15\">{}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>",
            two_cell("", (5, 5), (7, 9), &slicer_frame(20, "A &amp; B")),
            two_cell("", (5, 5), (7, 9), &shape(21))
        )
    }

    /// One anchor of every kind that Excel writes.
    fn excel_drawing() -> String {
        let chart = format!(
            "<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id=\"3\" name=\"c\"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData><c:chart xmlns:c=\"{DRAWING_ML_CHART}\" r:id=\"rId2\"/></a:graphicData></a:graphic></xdr:graphicFrame>"
        );
        drawing(
            &[
                two_cell(" editAs=\"oneCell\"", (1, 1), (3, 5), &picture(2, "r:embed=\"rId1\"")),
                two_cell("", (4, 1), (10, 15), &chart),
                two_cell(
                    "",
                    (1, 7),
                    (3, 10),
                    &format!("<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"4\" name=\"g\"/></xdr:nvGrpSpPr>{}{}</xdr:grpSp>", picture(5, "r:embed=\"rId1\""), shape(12)),
                ),
                two_cell("", (3, 8), (4, 9), "<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id=\"6\" name=\"x\"/></xdr:nvCxnSpPr></xdr:cxnSp>"),
                "<xdr:absoluteAnchor><xdr:pos x=\"1\" y=\"2\"/><xdr:ext cx=\"3\" cy=\"4\"/>".to_string() + &shape(8) + "<xdr:clientData/></xdr:absoluteAnchor>",
                wrapped_slicer(),
            ]
            .join("\n"),
        )
    }

    #[test]
    fn lists_every_kind_of_anchor() {
        let doc = parse(&excel_drawing());
        let objects: Vec<&AnchorObject> = doc.anchors().iter().map(|a| &a.object).collect();
        assert_eq!(
            objects,
            [
                &AnchorObject::Picture,
                &AnchorObject::Chart,
                &AnchorObject::Group,
                &AnchorObject::Connector,
                &AnchorObject::Shape,
                &AnchorObject::Slicer {
                    name: "A & B".to_string()
                },
            ]
        );
        let cells: Vec<_> = doc.anchors().iter().map(|a| a.from).collect();
        assert_eq!(
            cells,
            [
                Some((1, 1)),
                Some((4, 1)),
                Some((1, 7)),
                Some((3, 8)),
                None,
                Some((5, 5))
            ]
        );
        assert_eq!(doc.anchors()[0].embed_rid.as_deref(), Some("rId1"));
        assert_eq!(doc.anchors()[0].extent, Some((952_500, 190_500)));
        assert_eq!(doc.anchors()[1].chart_rid.as_deref(), Some("rId2"));
        // Pictures in a group are not pictures of the sheet.
        assert_eq!(doc.anchors()[2].embed_rid, None);
        assert_eq!(doc.anchors()[2].relationship_ids(), ["rId1"]);
        assert_eq!(doc.anchors()[4].extent, Some((3, 4)));
        // The fallback shape has the largest id.
        assert_eq!(doc.next_object_id().unwrap(), 22);
        assert_eq!(text(&doc), excel_drawing());
    }

    #[test]
    fn removes_one_anchor_and_keeps_the_rest() {
        let source = excel_drawing();
        let wrapped = wrapped_slicer();
        let mut doc = parse(&source);
        assert_eq!(doc.remove_anchor(5).slicer_name(), Some("A & B"));
        assert_eq!(text(&doc), source.replace(&wrapped, ""));
        assert_index_is_current(&doc);
        assert_eq!(doc.next_object_id().unwrap(), 13);

        // The group still uses the image of the removed picture.
        let removed = doc.remove_anchor(0);
        assert_eq!(removed.relationship_ids(), ["rId1"]);
        assert!(doc.rel_id_in_use("rId1"));
        assert_index_is_current(&doc);
        doc.remove_anchor(1);
        assert!(!doc.rel_id_in_use("rId1"));
        assert!(doc.rel_id_in_use("rId2"));

        while !doc.anchors().is_empty() {
            assert!(!doc.is_empty());
            doc.remove_anchor(0);
            assert_index_is_current(&doc);
        }
        assert!(doc.is_empty());
        assert_eq!(doc.next_object_id().unwrap(), 2);
    }

    #[test]
    fn a_choice_with_several_anchors_loses_only_the_removed_one() {
        let first = two_cell("", (0, 0), (1, 1), &shape(2));
        let second = two_cell("", (2, 2), (3, 3), &shape(3));
        let wrap = |content: &str| {
            drawing(&format!(
                "<mc:AlternateContent><mc:Choice Requires=\"a14\">{content}</mc:Choice><mc:Choice Requires=\"x\">{first}</mc:Choice></mc:AlternateContent>"
            ))
        };
        let mut doc = parse(&wrap(&format!("{first}{second}")));
        assert_eq!(doc.anchors().len(), 2);
        doc.remove_anchor(0);
        assert_eq!(text(&doc), wrap(&second));
        doc.remove_anchor(0);
        // The second choice still shows an anchor.
        assert!(!doc.is_empty());
    }

    #[test]
    fn unknown_children_of_the_root_keep_the_drawing() {
        let xml = drawing("<x:new xmlns:x=\"urn:x\" r:id=\"rId7\"><xdr:cNvPr id=\"40\"/></x:new>");
        let doc = parse(&xml);
        assert!(doc.anchors().is_empty());
        assert!(!doc.is_empty());
        assert!(doc.rel_id_in_use("rId7"));
        assert_eq!(doc.next_object_id().unwrap(), 41);
    }

    #[test]
    fn appends_to_every_form_of_root() {
        let added = two_cell("", (1, 2), (3, 4), &picture(7, "r:embed=\"rId9\""));
        let ns = |prefix: &str, uri: &str| format!(" xmlns:{prefix}=\"{uri}\"");
        let xdr = ns("xdr", DRAWING_ML_SPREADSHEET);
        let a = ns("a", DRAWING_ML);
        let r = ns("r", RELATIONSHIPS);
        let declaring = |declarations: &str| {
            added.replacen(
                "<xdr:twoCellAnchor",
                &format!("<xdr:twoCellAnchor{declarations}"),
                1,
            )
        };
        let d = ns("d", DRAWING_ML_SPREADSHEET);
        let foreign_a = ns("a", "urn:other");
        let default = format!(" xmlns=\"{DRAWING_ML_SPREADSHEET}\"");
        for (source, expected) in [
            (
                format!("<xdr:wsDr{xdr}{a}{r}><!-- c --></xdr:wsDr>\n"),
                format!("<xdr:wsDr{xdr}{a}{r}><!-- c -->{added}</xdr:wsDr>\n"),
            ),
            (
                format!("<xdr:wsDr{xdr}{a}/>"),
                format!("<xdr:wsDr{xdr}{a}>{}</xdr:wsDr>", declaring(&r)),
            ),
            (
                format!("\u{feff}<d:wsDr{d} />"),
                format!(
                    "\u{feff}<d:wsDr{d} >{}</d:wsDr>",
                    declaring(&format!("{xdr}{a}{r}"))
                ),
            ),
            (
                format!("<wsDr{default}{foreign_a}{r}></wsDr>"),
                format!(
                    "<wsDr{default}{foreign_a}{r}>{}</wsDr>",
                    declaring(&format!("{xdr}{a}"))
                ),
            ),
            // The root that SheetKit 1.0 wrote.
            (
                format!("<wsDr{xdr}{a}{r}></wsDr>"),
                format!("<wsDr{xdr}{a}{r}>{added}</wsDr>"),
            ),
        ] {
            let mut doc = parse(&source);
            doc.append_anchor(&added).unwrap();
            assert_eq!(text(&doc), expected);
            assert_index_is_current(&doc);
            let [anchor] = doc.anchors() else {
                panic!("{source}: {doc:?}");
            };
            assert_eq!(anchor.object, AnchorObject::Picture, "{source}");
            assert_eq!(anchor.embed_rid.as_deref(), Some("rId9"), "{source}");
            assert_eq!(anchor.from, Some((1, 2)));

            doc.append_anchor(&two_cell("", (5, 6), (7, 8), &shape(8)))
                .unwrap();
            assert_index_is_current(&doc);
            assert_eq!(doc.anchors().len(), 2);
            assert_eq!(doc.next_object_id().unwrap(), 9);
            doc.remove_anchor(0);
            doc.remove_anchor(0);
            assert_index_is_current(&doc);
        }
    }

    #[test]
    fn rejects_text_that_is_not_one_anchor() {
        let mut doc = DrawingDoc::empty();
        let anchor = two_cell("", (0, 0), (1, 1), "");
        for wrong in ["", "text", "<xdr:sp/>", &format!("{anchor}{anchor}")] {
            assert!(doc.append_anchor(wrong).is_err(), "{wrong}");
        }
        assert!(doc.is_empty());
        assert_index_is_current(&doc);
    }

    #[test]
    fn names_are_resolved_by_namespace() {
        let xml = format!(
            concat!(
                "<wsDr xmlns=\"{d}\" xmlns:xdr=\"urn:other\" xmlns:m=\"{a}\" xmlns:rel=\"{r}\">",
                "<oneCellAnchor><from><col> 3 </col><row>&#52;</row></from><ext cx=\"9525\" cy=\"19050\"/>",
                "<pic><nvPicPr><cNvPr id=\"2\"/></nvPicPr><blipFill><m:blip embed=\"no\" rel:embed=\"rId1\"/></blipFill></pic>",
                "</oneCellAnchor><xdr:oneCellAnchor/></wsDr>"
            ),
            d = DRAWING_ML_SPREADSHEET,
            a = DRAWING_ML,
            r = RELATIONSHIPS
        );
        let doc = parse(&xml);
        let [anchor] = doc.anchors() else {
            panic!("{doc:?}");
        };
        assert_eq!(anchor.object, AnchorObject::Picture);
        assert_eq!(anchor.from, Some((3, 4)));
        assert_eq!(anchor.embed_rid.as_deref(), Some("rId1"));
        assert_eq!(anchor.extent, Some((9525, 19050)));
        assert!(!doc.is_empty());
    }

    /// Markers after an edit that inserts or deletes rows or columns.
    fn moved(
        attributes: &str,
        from: (u32, u32),
        to: (u32, u32),
        map: fn(u32) -> u32,
    ) -> [(u32, u32); 2] {
        let mut results = Vec::new();
        for rows in [false, true] {
            let swap = |(a, b): (u32, u32)| if rows { (b, a) } else { (a, b) };
            let xml = drawing(&two_cell(attributes, swap(from), swap(to), &shape(2)));
            let mut doc = parse(&xml);
            let move_point = |col, row| {
                Ok(if rows {
                    (col, map(row))
                } else {
                    (map(col), row)
                })
            };
            doc.index().check_move(PATH, move_point).unwrap();
            assert_eq!(text(&doc), xml);
            let changed = doc.move_markers(PATH, move_point).unwrap();
            assert_eq!(changed, text(&doc) != xml);
            assert_index_is_current(&doc);
            let markers = &doc.index.markers[0];
            let position = |marker: &Option<Marker>| {
                let marker = marker.as_ref().unwrap();
                swap((marker.col.value, marker.row.value))
            };
            results.push([position(&markers.from), position(&markers.to)]);
        }
        assert_eq!(results[0], results[1], "columns and rows behave alike");
        results[0]
    }

    #[test]
    fn edit_as_decides_how_markers_move() {
        // The anchor covers 4 to 8 on the edited axis.
        let insert_before: fn(u32) -> u32 = |v| if v >= 2 { v + 3 } else { v };
        let insert_inside = |v| if v >= 6 { v + 3 } else { v };
        let insert_after = |v| if v >= 9 { v + 3 } else { v };
        let delete_before = |v| if v > 1 { v - 1 } else { v };
        let delete_inside = |v| if v > 5 { v - 1 } else { v };
        // Deletes 3 to 5, which holds the first marker.
        let delete_across = |v| match v {
            0..=3 => v,
            4..=5 => 3,
            _ => v - 3,
        };
        for (edit, two_cell, one_cell) in [
            (insert_before, (7, 11), (7, 11)),
            (insert_inside, (4, 11), (4, 8)),
            (insert_after, (4, 8), (4, 8)),
            (delete_before, (3, 7), (3, 7)),
            (delete_inside, (4, 7), (4, 8)),
            (delete_across, (3, 5), (3, 7)),
        ] {
            for (attributes, expected) in [
                ("", two_cell),
                (" editAs=\"twoCell\"", two_cell),
                (" editAs=\"oneCell\"", one_cell),
                (" editAs=\"absolute\"", (4, 8)),
            ] {
                let [from, to] = moved(attributes, (4, 1), (8, 3), edit);
                assert_eq!((from.0, to.0), expected, "{attributes}");
                assert_eq!((from.1, to.1), (1, 3));
            }
        }
    }

    #[test]
    fn markers_stay_on_the_grid() {
        let last = (MAX_COLUMNS - 1, MAX_ROWS - 1);
        let near = |distance| (last.0 - distance, last.1 - distance);
        let shift = |col, row| Ok((col + 10, row + 10));
        for (attributes, from, to, expected) in [
            ("", 20, 5, (near(10), last)),
            ("", 5, 2, (last, last)),
            (" editAs=\"oneCell\"", 20, 5, (near(10), last)),
            (" editAs=\"oneCell\"", 5, 2, (last, last)),
        ] {
            let object = shape(2);
            let mut doc = parse(&drawing(&two_cell(
                attributes,
                near(from),
                near(to),
                &object,
            )));
            doc.move_markers(PATH, shift).unwrap();
            let expected = two_cell(attributes, expected.0, expected.1, &object);
            assert_eq!(text(&doc), drawing(&expected));
        }
        // A marker that is off the grid already blocks no other edit.
        let xml = drawing(&two_cell("", (0, 0), (u32::MAX, u32::MAX), &shape(2)));
        let mut doc = parse(&xml);
        assert!(!doc.move_markers(PATH, |col, row| Ok((col, row))).unwrap());
    }

    #[test]
    fn copies_in_a_fallback_move_with_the_anchor() {
        let mut doc = parse(&drawing(&wrapped_slicer()));
        assert!(doc
            .move_markers(PATH, |col, row| Ok((col, row + 1)))
            .unwrap());
        assert_eq!(text(&doc).matches(&marker("from", 5, 6)).count(), 2);
        assert_eq!(text(&doc).matches(&marker("to", 7, 10)).count(), 2);
    }

    #[test]
    fn a_failing_move_changes_nothing() {
        let xml = drawing(
            &(two_cell("", (0, 0), (1, 1), &shape(2)) + &two_cell("", (5, 5), (6, 6), &shape(3))),
        );
        let mut doc = parse(&xml);
        let refuse = |col, row| {
            if row == 6 {
                Err(Error::InvalidRowNumber(row))
            } else {
                Ok((col, row + 1))
            }
        };
        assert!(matches!(
            doc.index().check_move(PATH, refuse),
            Err(Error::InvalidRowNumber(6))
        ));
        assert!(matches!(
            doc.move_markers(PATH, refuse),
            Err(Error::InvalidRowNumber(6))
        ));
        assert_eq!(text(&doc), xml);

        for broken in [
            xml.replace("<xdr:col>6</xdr:col>", "<xdr:col/>"),
            xml.replace(&marker("from", 5, 5), ""),
        ] {
            let mut doc = parse(&broken);
            for result in [
                doc.index().check_move(PATH, |col, row| Ok((col, row))),
                doc.move_markers(PATH, |col, row| Ok((col, row))).map(drop),
            ] {
                assert!(
                    matches!(&result, Err(Error::InvalidArgument(message)) if message.contains(PATH)),
                    "{result:?}"
                );
            }
            assert_eq!(text(&doc), broken);
        }
    }

    #[test]
    fn unreadable_parts_are_rejected() {
        let deep = "<a:x>".repeat(MAX_FRAGMENT_DEPTH) + &"</a:x>".repeat(MAX_FRAGMENT_DEPTH);
        for (case, bytes) in [
            ("empty", Vec::new()),
            ("not UTF-8", b"<xdr:wsDr \xff/>".to_vec()),
            ("another root", b"<a/>".to_vec()),
            ("another namespace", b"<wsDr xmlns=\"urn:x\"/>".to_vec()),
            ("mismatched tag", drawing("<a:b></a:c>").into_bytes()),
            (
                "open element",
                drawing("").replace("</xdr:wsDr>", "").into_bytes(),
            ),
            ("two roots", b"<wsDr/><wsDr/>".to_vec()),
            ("too deep", drawing(&deep).into_bytes()),
        ] {
            let error = DrawingDoc::parse(PATH, &bytes).unwrap_err();
            assert!(
                matches!(&error, Error::XmlDeserialize(message) if message.starts_with(PATH)),
                "{case}: {error:?}"
            );
        }
    }

    #[test]
    fn the_index_is_charged_to_the_element_budget() {
        let xml = drawing(&"<xdr:absoluteAnchor/>".repeat(1_000));
        let _scope = sheetkit_xml::element_budget::ElementBudgetScope::enter(100_000);
        let error = DrawingDoc::parse(PATH, xml.as_bytes()).unwrap_err();
        assert!(
            matches!(error, Error::ResourceLimitExceeded(_)),
            "{error:?}"
        );
    }
}
