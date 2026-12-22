//! Direct reader for `xl/sharedStrings.xml`.
//!
//! Builds the same [`Sst`] that quick-xml's serde deserializer builds (with
//! the exact-text restoration SheetKit applies when the part uses
//! `xml:space` or CDATA) in one pass over borrowed events. Any shape it does
//! not reproduce, and every error, makes it return `Ok(None)` without a
//! lasting effect; the caller then parses the same bytes with serde, which
//! yields the exact value or error.

use std::num::NonZeroUsize;

use quick_xml::de::Deserializer;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::NamespaceResolver;
use quick_xml::{DeError, Reader, XmlVersion};
use serde::Deserialize;

use crate::element_budget;
use crate::serde_emulation::{
    attr_value, attribute_key, contains, declared_version, is_xml_space, local_name,
    parse_simple_str, visit_attributes, Ns, SkipBuffer, TextRun,
};
use crate::shared_strings::{PhoneticProperties, PhoneticText, RPr, Si, Sst, R, T};

/// Options of [`read_shared_strings`].
pub struct SstReadOptions {
    /// Text is restored exactly as written, blank text included; the caller
    /// passes whether the part contains `:space` or CDATA.
    pub raw_text: bool,
    /// Most events serde may set aside while a list is open; `None` means
    /// no bound.
    pub event_buffer_limit: Option<NonZeroUsize>,
}

/// Read a shared string table from `bytes`.
///
/// Returns `Ok(Some(sst))` with the value serde would produce, or
/// `Ok(None)` for a shape or an error this reader leaves to serde; the
/// caller must then parse the same bytes with serde. Typed-element budget
/// charges made before returning `Ok(None)` are undone.
pub fn read_shared_strings(bytes: &[u8], options: &SstReadOptions) -> Result<Option<Sst>, DeError> {
    let checkpoint = element_budget::checkpoint();
    let mut parser = Parser {
        reader: Reader::from_reader(bytes),
        bytes,
        ns: Ns::new(),
        skip: SkipBuffer::new(options.event_buffer_limit),
        raw: options.raw_text,
        text: TextRun::default(),
        names: Vec::new(),
    };
    let sst = parser.document();
    if sst.is_none() {
        element_budget::rollback(checkpoint);
    }
    Ok(sst)
}

/// Which counter a set-aside subtree uses.
#[derive(Clone, Copy)]
enum Level {
    Sst,
    Si,
}

struct Parser<'a> {
    reader: Reader<&'a [u8]>,
    bytes: &'a [u8],
    ns: Ns,
    skip: SkipBuffer,
    raw: bool,
    text: TextRun,
    /// Open element local names (input spans) inside a subtree scanned in
    /// raw mode.
    names: Vec<(usize, usize)>,
}

/// Root attributes of the table.
#[derive(Default)]
struct RootAttributes {
    xmlns: Option<String>,
    count: Option<Option<u32>>,
    unique_count: Option<Option<u32>>,
}

/// Element names a derived visitor could take for an attribute or content
/// field; this reader leaves them to serde.
fn is_reserved_name(local: &str) -> bool {
    local.starts_with('@') || local.starts_with('$')
}

fn may_bind(start: &BytesStart<'_>) -> bool {
    contains(start.attributes_raw().as_bytes(), b"xmlns")
}

fn may_nil(start: &BytesStart<'_>) -> bool {
    contains(start.attributes_raw().as_bytes(), b"nil")
}

impl<'a> Parser<'a> {
    fn next(&mut self) -> Option<Event<'a>> {
        self.reader.read_event().ok()
    }

    fn document(&mut self) -> Option<Sst> {
        let mut first = true;
        loop {
            match self.next()? {
                Event::Decl(decl) if first => {
                    if declared_version(&decl).ok()? == XmlVersion::Explicit1_1 {
                        return None;
                    }
                }
                Event::Comment(_) | Event::PI(_) => {}
                Event::Text(text) if text.bytes().all(is_xml_space) => {}
                Event::Start(start) => {
                    let sst = self.root(&start, false)?;
                    return self.after_root().then_some(sst);
                }
                Event::Empty(start) => {
                    let sst = self.root(&start, true)?;
                    return self.after_root().then_some(sst);
                }
                _ => return None,
            }
            first = false;
        }
    }

    /// In raw mode the exact-text scan reads past the root; anything but
    /// white space there is left to serde.
    fn after_root(&mut self) -> bool {
        if !self.raw {
            return true;
        }
        loop {
            match self.next() {
                Some(Event::Eof) => return true,
                Some(Event::Text(text)) if text.bytes().all(is_xml_space) => {}
                _ => return false,
            }
        }
    }

    fn root(&mut self, start: &BytesStart<'a>, empty: bool) -> Option<Sst> {
        if may_nil(start) {
            return None;
        }
        self.ns.push(start, may_bind(start)).ok()?;
        let mut attributes = RootAttributes::default();
        visit_attributes(start, &mut attributes, |attributes, attribute| {
            let key = attribute.key.as_ref();
            let value = &attribute.value;
            match attribute_key(key) {
                "xmlns" => {
                    if attributes.xmlns.is_some() {
                        return Err(DeError::KeyNotRead);
                    }
                    attributes.xmlns =
                        Some(attr_value(key, value, XmlVersion::Implicit1_0)?.into_owned());
                }
                "count" => {
                    if attributes.count.is_some() {
                        return Err(DeError::KeyNotRead);
                    }
                    let value = attr_value(key, value, XmlVersion::Implicit1_0)?;
                    attributes.count = Some(parse_simple_str(&value)?);
                }
                "uniqueCount" => {
                    if attributes.unique_count.is_some() {
                        return Err(DeError::KeyNotRead);
                    }
                    let value = attr_value(key, value, XmlVersion::Implicit1_0)?;
                    attributes.unique_count = Some(parse_simple_str(&value)?);
                }
                _ => {}
            }
            Ok(())
        })
        .ok()?;
        let items = if empty { Vec::new() } else { self.items()? };
        self.ns.pop();
        Some(Sst {
            xmlns: attributes
                .xmlns
                .unwrap_or_else(crate::default_spreadsheet_ml_ns),
            count: attributes.count.flatten(),
            unique_count: attributes.unique_count.flatten(),
            items,
        })
    }

    fn items(&mut self) -> Option<Vec<Si>> {
        let mut items = Vec::new();
        let mut list: Option<(usize, usize)> = None;
        loop {
            let event = self.next()?;
            match event {
                Event::Start(ref start) | Event::Empty(ref start) => {
                    let empty = matches!(event, Event::Empty(_));
                    let name = start.name();
                    let local = local_name(name.as_ref());
                    if is_reserved_name(local) {
                        return None;
                    }
                    if local == "si" {
                        self.same_list(&mut list, name.as_ref())?;
                        let item = self.item(start, empty)?;
                        if !element_budget::charge(std::mem::size_of::<Si>() as u64) {
                            return None;
                        }
                        items.push(item);
                    } else if list.is_some() {
                        self.set_aside(start, empty, Level::Sst)?;
                    } else {
                        self.ignore(start, empty)?;
                    }
                }
                Event::Text(text) if text.bytes().all(is_xml_space) => {}
                Event::Comment(_) | Event::PI(_) => {}
                Event::End(_) => return Some(items),
                _ => return None,
            }
        }
    }

    fn item(&mut self, start: &BytesStart<'a>, empty: bool) -> Option<Si> {
        if may_nil(start) {
            return None;
        }
        self.ns.push(start, may_bind(start)).ok()?;
        visit_attributes(start, &mut (), |(), _| Ok(())).ok()?;
        let mut t: Option<T> = None;
        let mut runs = Vec::new();
        let mut item = Si::default();
        let mut list: Option<(usize, usize)> = None;
        if !empty {
            loop {
                let before = position(&self.reader)?;
                let event = self.next()?;
                match event {
                    Event::Start(ref child) | Event::Empty(ref child) => {
                        let child_empty = matches!(event, Event::Empty(_));
                        let name = child.name();
                        let local = local_name(name.as_ref());
                        if is_reserved_name(local) {
                            return None;
                        }
                        match local {
                            "t" => {
                                if t.is_some() {
                                    return None;
                                }
                                let value = self.text_element(child, child_empty)?;
                                if list.is_some() {
                                    // Set aside after the first run, then read
                                    // back as the item's text when it ends.
                                    let events = if child_empty || value.1 == 0 { 2 } else { 3 };
                                    for _ in 0..events {
                                        self.skip.push_inner().ok()?;
                                    }
                                }
                                t = Some(value.0);
                            }
                            "r" => {
                                self.same_list(&mut list, name.as_ref())?;
                                let run = self.run(child, child_empty)?;
                                if !element_budget::charge(std::mem::size_of::<R>() as u64) {
                                    return None;
                                }
                                runs.push(run);
                            }
                            "rPh" => {
                                let run: PhoneticText =
                                    self.phonetic(child, child_empty, list.is_some(), before)?;
                                if !item.push_phonetic_text(run) {
                                    return None;
                                }
                            }
                            "phoneticPr" if item.phonetic_pr.is_none() => {
                                let PhoneticProperties(properties) =
                                    self.phonetic(child, child_empty, list.is_some(), before)?;
                                if !item.set_phonetic_properties(properties) {
                                    return None;
                                }
                            }
                            _ if list.is_some() => self.set_aside(child, child_empty, Level::Si)?,
                            _ => self.ignore(child, child_empty)?,
                        }
                    }
                    Event::Text(text) if text.bytes().all(is_xml_space) => {}
                    Event::Comment(_) | Event::PI(_) => {}
                    Event::End(_) => break,
                    _ => return None,
                }
            }
        }
        self.skip.release_inner();
        self.ns.pop();
        item.t = t;
        item.r = runs;
        Some(item)
    }

    /// Read phonetic content of an item: pass over it as over any element
    /// next to the text and runs, then parse its exact bytes with serde.
    fn phonetic<P: Deserialize<'a>>(
        &mut self,
        start: &BytesStart<'a>,
        empty: bool,
        in_list: bool,
        from: usize,
    ) -> Option<P> {
        if may_nil(start) {
            return None;
        }
        let snapshot = self.ns.snapshot();
        if in_list {
            self.set_aside(start, empty, Level::Si)?;
        } else {
            self.ignore(start, empty)?;
        }
        self.parse_from(from, snapshot)
    }

    fn run(&mut self, start: &BytesStart<'a>, empty: bool) -> Option<R> {
        if may_nil(start) || empty {
            return None;
        }
        self.ns.push(start, may_bind(start)).ok()?;
        visit_attributes(start, &mut (), |(), _| Ok(())).ok()?;
        let mut t: Option<T> = None;
        let mut r_pr: Option<RPr> = None;
        loop {
            let before = position(&self.reader)?;
            let event = self.next()?;
            match event {
                Event::Start(ref child) | Event::Empty(ref child) => {
                    let child_empty = matches!(event, Event::Empty(_));
                    let local = local_name(child.name().into_inner());
                    if is_reserved_name(local) {
                        return None;
                    }
                    match local {
                        "t" => {
                            if t.is_some() {
                                return None;
                            }
                            t = Some(self.text_element(child, child_empty)?.0);
                        }
                        "rPr" => {
                            if r_pr.is_some() || may_nil(child) {
                                return None;
                            }
                            r_pr = Some(self.run_properties(child, child_empty, before)?);
                        }
                        _ => self.ignore(child, child_empty)?,
                    }
                }
                Event::Text(text) if text.bytes().all(is_xml_space) => {}
                Event::Comment(_) | Event::PI(_) => {}
                Event::End(_) => break,
                _ => return None,
            }
        }
        self.ns.pop();
        Some(R { r_pr, t: t? })
    }

    /// Parse `rPr` with serde from its exact bytes, in the namespace scope
    /// of the run.
    fn run_properties(&mut self, start: &BytesStart<'a>, empty: bool, from: usize) -> Option<RPr> {
        let snapshot = self.ns.snapshot();
        if !empty {
            if self.raw {
                self.scan_raw(start)?;
            } else {
                self.reader.read_to_end(start.name()).ok()?;
            }
        }
        self.parse_from(from, snapshot)
    }

    /// Parse the element between `from` and the current position with serde, in
    /// the namespace scope `snapshot`.
    fn parse_from<P: Deserialize<'a>>(
        &self,
        from: usize,
        snapshot: NamespaceResolver,
    ) -> Option<P> {
        let to = position(&self.reader)?;
        let xml = std::str::from_utf8(self.bytes.get(from..to)?).ok()?;
        let mut deserializer = Deserializer::from_str(xml);
        deserializer.event_buffer_size(self.skip.limit());
        *deserializer.resolver_mut() = snapshot;
        P::deserialize(&mut deserializer).ok()
    }

    /// A `t` element: its value and the number of text runs inside it.
    fn text_element(&mut self, start: &BytesStart<'a>, empty: bool) -> Option<(T, usize)> {
        if may_nil(start) {
            return None;
        }
        self.ns.push(start, may_bind(start)).ok()?;
        let mut xml_space: Option<String> = None;
        visit_attributes(start, &mut (), |(), attribute| {
            let key = attribute.key.as_ref();
            if matches!(attribute_key(key), "xml:space" | "space") {
                if xml_space.is_some() {
                    return Err(DeError::KeyNotRead);
                }
                xml_space =
                    Some(attr_value(key, &attribute.value, XmlVersion::Implicit1_0)?.into_owned());
            }
            Ok(())
        })
        .ok()?;
        self.text.clear();
        let mut runs = 0;
        if !empty {
            let mut in_run = false;
            loop {
                match self.next()? {
                    Event::Text(text) => {
                        runs += usize::from(!in_run);
                        in_run = true;
                        self.text.push_text(&text, XmlVersion::Implicit1_0);
                    }
                    Event::CData(cdata) => {
                        runs += usize::from(!in_run);
                        in_run = true;
                        self.text.push_cdata(&cdata, XmlVersion::Implicit1_0);
                    }
                    Event::GeneralRef(reference) => {
                        runs += usize::from(!in_run);
                        in_run = true;
                        self.text.push_ref(&reference).ok()?;
                    }
                    Event::Comment(_) | Event::PI(_) => {}
                    Event::End(_) => break,
                    _ => return None,
                }
            }
        }
        self.ns.pop();
        let value = if !self.raw && self.text.is_blank() {
            String::new()
        } else {
            crate::xstring::decode_owned(std::mem::take(&mut self.text.buf))
        };
        Some((T { xml_space, value }, runs))
    }

    /// An element serde ignores: its own scope is opened and closed, its
    /// content is skipped without forming events.
    fn ignore(&mut self, start: &BytesStart<'a>, empty: bool) -> Option<()> {
        self.ns.push(start, may_bind(start)).ok()?;
        if self.raw {
            self.check_raw_name(start, (0, 0))?;
            if !empty {
                self.scan_raw(start)?;
            }
        } else if !empty {
            self.reader.read_to_end(start.name()).ok()?;
        }
        self.ns.pop();
        Some(())
    }

    /// In raw mode the exact-text scan counts `si` anywhere and `t` under
    /// `si` or `r`; such elements outside their typed place are left to
    /// serde.
    fn check_raw_name(&self, start: &BytesStart<'_>, parent: (usize, usize)) -> Option<()> {
        let local = local_name(start.name().into_inner());
        let parent = &self.bytes[parent.0..parent.1];
        let counted = local == "si" || (local == "t" && matches!(parent, b"si" | b"r"));
        (!counted).then_some(())
    }

    /// Skip the content of `start` in raw mode, checking every element
    /// with [`Self::check_raw_name`].
    fn scan_raw(&mut self, start: &BytesStart<'a>) -> Option<()> {
        self.names.clear();
        self.names.push(self.local_span(start)?);
        loop {
            match self.next()? {
                Event::Start(child) => {
                    self.check_raw_name(&child, self.parent())?;
                    let span = self.local_span(&child)?;
                    self.names.push(span);
                }
                Event::Empty(child) => {
                    self.check_raw_name(&child, self.parent())?;
                }
                Event::End(_) => {
                    self.names.pop();
                    if self.names.is_empty() {
                        return Some(());
                    }
                }
                Event::Eof | Event::Decl(_) | Event::DocType(_) => return None,
                _ => {}
            }
        }
    }

    /// Set aside a subtree as serde does once a list is open: every event
    /// in it is formed (references resolved, scopes opened) and counted.
    fn set_aside(&mut self, start: &BytesStart<'a>, empty: bool, level: Level) -> Option<()> {
        if self.raw {
            self.check_raw_name(start, (0, 0))?;
        }
        self.ns.push(start, may_bind(start)).ok()?;
        self.count(level)?;
        if empty {
            self.ns.pop();
            return self.count(level);
        }
        let mut depth = 0usize;
        let mut in_run = false;
        self.names.clear();
        self.names.push(self.local_span(start)?);
        loop {
            match self.next()? {
                Event::Start(child) => {
                    if self.raw {
                        self.check_raw_name(&child, self.parent())?;
                        let span = self.local_span(&child)?;
                        self.names.push(span);
                    }
                    in_run = false;
                    self.ns.push(&child, may_bind(&child)).ok()?;
                    self.count(level)?;
                    depth += 1;
                }
                Event::Empty(child) => {
                    if self.raw {
                        self.check_raw_name(&child, self.parent())?;
                    }
                    in_run = false;
                    self.ns.push(&child, may_bind(&child)).ok()?;
                    self.count(level)?;
                    self.ns.pop();
                    self.count(level)?;
                }
                Event::End(_) => {
                    in_run = false;
                    self.names.pop();
                    self.ns.pop();
                    self.count(level)?;
                    if depth == 0 {
                        return Some(());
                    }
                    depth -= 1;
                }
                Event::Text(_) | Event::CData(_) => {
                    if !in_run {
                        self.count(level)?;
                    }
                    in_run = true;
                }
                Event::GeneralRef(reference) => {
                    let mut scratch = String::new();
                    crate::serde_emulation::push_reference(&mut scratch, &reference).ok()?;
                    if !in_run {
                        self.count(level)?;
                    }
                    in_run = true;
                }
                Event::Comment(_) | Event::PI(_) => {}
                _ => return None,
            }
        }
    }

    /// The input span of `text`, which borrows from the input.
    fn span(&self, text: &str) -> Option<(usize, usize)> {
        let from = (text.as_ptr() as usize).checked_sub(self.bytes.as_ptr() as usize)?;
        let to = from + text.len();
        (to <= self.bytes.len()).then_some((from, to))
    }

    fn local_span(&self, start: &BytesStart<'_>) -> Option<(usize, usize)> {
        let name = start.name();
        self.span(local_name(name.into_inner()))
    }

    fn parent(&self) -> (usize, usize) {
        self.names.last().copied().unwrap_or((0, 0))
    }

    /// Open a list at the item named `name` or check that `name` equals the
    /// first item's full name; serde sets differently prefixed items aside
    /// and then reports them as duplicates.
    fn same_list(&self, list: &mut Option<(usize, usize)>, name: &str) -> Option<()> {
        match *list {
            None => {
                *list = Some(self.span(name)?);
                Some(())
            }
            Some((from, to)) => (&self.bytes[from..to] == name.as_bytes()).then_some(()),
        }
    }

    fn count(&mut self, level: Level) -> Option<()> {
        match level {
            Level::Sst => self.skip.push_outer(),
            Level::Si => self.skip.push_inner(),
        }
        .ok()
    }
}

fn position(reader: &Reader<&[u8]>) -> Option<usize> {
    usize::try_from(reader.buffer_position()).ok()
}
