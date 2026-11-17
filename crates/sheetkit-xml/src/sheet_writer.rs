//! Direct writer for worksheet rows and cells.
//!
//! [`write_worksheet`] writes `sheetData` itself and hands every other worksheet
//! element to quick-xml's serializer, so under [`CharPolicy::Keep`] its output
//! equals `quick_xml::se::to_string` byte for byte. Each value is escaped, and
//! under [`CharPolicy::Drop`] cleared of characters XML 1.0 cannot carry, in
//! one pass.

use std::fmt::{self, Write as _};

use serde::ser::{self, Impossible, Serialize, SerializeStruct};

use crate::worksheet::{Cell, CellFormula, InlineString, Row, SheetData, WorksheetXml};

/// Direct output is handed to the sink once it reaches this many bytes,
/// checked after each row and after each cell.
const FLUSH_BYTES: usize = 64 * 1024;

/// What happens to characters that XML 1.0 cannot carry inside written values.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CharPolicy {
    /// Write them unchanged: the output equals quick-xml's serializer byte for byte.
    Keep,
    /// Remove them, as SheetKit's save filter does after the serializer.
    Drop,
}

/// Receives one worksheet in document order.
pub trait WorksheetSink {
    /// Markup produced by quick-xml's serializer (worksheet elements other
    /// than `sheetData`; cells written by serde).
    fn serialized(&mut self, xml: &str) -> fmt::Result;
    /// Markup produced by this writer, already following its [`CharPolicy`].
    fn direct(&mut self, xml: &str) -> fmt::Result;
}

/// Why a worksheet could not be written.
#[derive(Debug, thiserror::Error)]
pub enum SheetWriteError {
    /// The sink returned an error; the writer made no further sink calls.
    #[error("the worksheet output sink failed")]
    Sink,
    /// quick-xml's serializer failed on an element it was given.
    #[error("{0}")]
    Serialize(quick_xml::SeError),
    /// The worksheet had a shape this writer does not handle.
    #[error("{0}")]
    Custom(String),
}

impl ser::Error for SheetWriteError {
    fn custom<T: fmt::Display>(message: T) -> Self {
        Self::Custom(message.to_string())
    }
}

/// Writes the worksheet, without the XML declaration, to the sink.
///
/// Root attributes, rows and cells go to [`WorksheetSink::direct`] in pieces of
/// about 64 KiB; every other element, and a cell with rich or phonetic inline
/// text, goes to [`WorksheetSink::serialized`] as quick-xml writes it. The
/// first sink error stops the writer and returns [`SheetWriteError::Sink`].
pub fn write_worksheet<S: WorksheetSink>(
    worksheet: &WorksheetXml,
    policy: CharPolicy,
    sink: &mut S,
) -> Result<(), SheetWriteError> {
    let mut writer = Writer::new(sink, policy);
    worksheet.serialize(Splitter {
        writer: &mut writer,
        worksheet,
    })
}

/// The worksheet as one string under [`CharPolicy::Keep`]; equal to
/// `quick_xml::se::to_string(worksheet)`.
pub fn worksheet_to_string(worksheet: &WorksheetXml) -> Result<String, SheetWriteError> {
    struct StringSink(String);

    impl WorksheetSink for StringSink {
        fn serialized(&mut self, xml: &str) -> fmt::Result {
            self.0.push_str(xml);
            Ok(())
        }

        fn direct(&mut self, xml: &str) -> fmt::Result {
            self.0.push_str(xml);
            Ok(())
        }
    }

    let mut sink = StringSink(String::new());
    write_worksheet(worksheet, CharPolicy::Keep, &mut sink)?;
    Ok(sink.0)
}

/// Bytes that need work in a value: a table per context and policy.
type ByteTable = [bool; 256];

static TEXT_KEEP: ByteTable = byte_table(false, false);
static TEXT_DROP: ByteTable = byte_table(false, true);
static ATTRIBUTE_KEEP: ByteTable = byte_table(true, false);
static ATTRIBUTE_DROP: ByteTable = byte_table(true, true);

/// Marks the bytes quick-xml escapes with `QuoteLevel::Partial` (text: `&` `<`
/// `>` CR; double-quoted attributes also `"`, tab and LF), and under `drop` the
/// control bytes outside XML 1.0 `Char` and 0xEF, which starts U+FFFE and U+FFFF.
const fn byte_table(attribute: bool, drop: bool) -> ByteTable {
    let mut table = [false; 256];
    table[b'&' as usize] = true;
    table[b'<' as usize] = true;
    table[b'>' as usize] = true;
    table[b'\r' as usize] = true;
    if attribute {
        table[b'"' as usize] = true;
        table[b'\t' as usize] = true;
        table[b'\n' as usize] = true;
    }
    if drop {
        let mut byte = 0;
        while byte < 0x20 {
            if !matches!(byte, 0x09 | 0x0A | 0x0D) {
                table[byte] = true;
            }
            byte += 1;
        }
        table[0xEF] = true;
    }
    table
}

/// Appends `value` escaped by `table`: markup characters and white space become
/// references, and the characters the table marks for removal are left out.
fn push_escaped(out: &mut String, value: &str, table: &ByteTable) {
    let bytes = value.as_bytes();
    let mut copied = 0;
    let mut index = 0;
    while index < bytes.len() {
        let byte = bytes[index];
        if !table[usize::from(byte)] {
            index += 1;
            continue;
        }
        let (replacement, width) = match byte {
            b'&' => ("&amp;", 1),
            b'<' => ("&lt;", 1),
            b'>' => ("&gt;", 1),
            b'"' => ("&quot;", 1),
            b'\t' => ("&#9;", 1),
            b'\n' => ("&#10;", 1),
            b'\r' => ("&#13;", 1),
            // U+FFFE and U+FFFF are EF BF BE and EF BF BF in UTF-8.
            0xEF => {
                if bytes.get(index + 1) == Some(&0xBF)
                    && matches!(bytes.get(index + 2), Some(0xBE | 0xBF))
                {
                    ("", 3)
                } else {
                    index += 1;
                    continue;
                }
            }
            _ => ("", 1),
        };
        out.push_str(&value[copied..index]);
        out.push_str(replacement);
        index += width;
        copied = index;
    }
    out.push_str(&value[copied..]);
}

/// Appends the decimal digits of `value`, as `Display` writes them.
fn push_u32(out: &mut String, value: u32) {
    let mut digits = [0u8; 10];
    let mut start = digits.len();
    let mut rest = value;
    loop {
        start -= 1;
        digits[start] = b'0' + (rest % 10) as u8;
        rest /= 10;
        if rest == 0 {
            break;
        }
    }
    for &digit in &digits[start..] {
        out.push(char::from(digit));
    }
}

fn bool_text(value: bool) -> &'static str {
    if value {
        "true"
    } else {
        "false"
    }
}

/// Buffers direct output for a sink and escapes values under one policy.
pub(crate) struct Writer<'s, S: WorksheetSink> {
    sink: &'s mut S,
    text: &'static ByteTable,
    attribute: &'static ByteTable,
    pub(crate) buffer: String,
}

impl<'s, S: WorksheetSink> Writer<'s, S> {
    /// A writer with an empty buffer that escapes values under `policy`.
    pub(crate) fn new(sink: &'s mut S, policy: CharPolicy) -> Self {
        let (text, attribute) = match policy {
            CharPolicy::Keep => (&TEXT_KEEP, &ATTRIBUTE_KEEP),
            CharPolicy::Drop => (&TEXT_DROP, &ATTRIBUTE_DROP),
        };
        Self {
            sink,
            text,
            attribute,
            buffer: String::new(),
        }
    }

    pub(crate) fn flush(&mut self) -> Result<(), SheetWriteError> {
        if self.buffer.is_empty() {
            return Ok(());
        }
        let result = self.sink.direct(&self.buffer);
        self.buffer.clear();
        result.map_err(|_| SheetWriteError::Sink)
    }

    pub(crate) fn flush_when_full(&mut self) -> Result<(), SheetWriteError> {
        if self.buffer.len() >= FLUSH_BYTES {
            self.flush()
        } else {
            Ok(())
        }
    }

    /// Flushes direct output, then writes `value` as element `key` through
    /// quick-xml's serializer into the sink.
    pub(crate) fn serialize_element<T: ?Sized + Serialize>(
        &mut self,
        key: &'static str,
        value: &T,
    ) -> Result<(), SheetWriteError> {
        self.flush()?;
        let mut output = SerializedOutput {
            sink: &mut *self.sink,
            failed: false,
        };
        let result = quick_xml::se::Serializer::with_root(&mut output, Some(key))
            .and_then(|serializer| value.serialize(serializer));
        if output.failed {
            return Err(SheetWriteError::Sink);
        }
        result.map(|_| ()).map_err(SheetWriteError::Serialize)
    }

    pub(crate) fn push_attribute(&mut self, name: &str, value: &str) {
        self.buffer.push(' ');
        self.buffer.push_str(name);
        self.buffer.push_str("=\"");
        push_escaped(&mut self.buffer, value, self.attribute);
        self.buffer.push('"');
    }

    pub(crate) fn push_u32_attribute(&mut self, name: &str, value: u32) {
        self.buffer.push(' ');
        self.buffer.push_str(name);
        self.buffer.push_str("=\"");
        push_u32(&mut self.buffer, value);
        self.buffer.push('"');
    }

    /// Appends `value` to the buffer as escaped character data.
    pub(crate) fn push_text(&mut self, value: &str) {
        push_escaped(&mut self.buffer, value, self.text);
    }

    fn push_bool_attribute(&mut self, name: &str, value: bool) {
        self.buffer.push(' ');
        self.buffer.push_str(name);
        self.buffer.push_str("=\"");
        self.buffer.push_str(bool_text(value));
        self.buffer.push('"');
    }

    /// `<name/>` for an empty value, else `<name>value</name>` with text escaping.
    fn push_text_element(&mut self, name: &str, value: &str) {
        self.buffer.push('<');
        self.buffer.push_str(name);
        if value.is_empty() {
            self.buffer.push_str("/>");
            return;
        }
        self.buffer.push('>');
        push_escaped(&mut self.buffer, value, self.text);
        self.buffer.push_str("</");
        self.buffer.push_str(name);
        self.buffer.push('>');
    }

    fn write_sheet_data(&mut self, sheet_data: &SheetData) -> Result<(), SheetWriteError> {
        let SheetData { rows } = sheet_data;
        if rows.is_empty() {
            self.buffer.push_str("<sheetData/>");
            return Ok(());
        }
        self.buffer.push_str("<sheetData>");
        for row in rows {
            self.write_row(row)?;
            self.flush_when_full()?;
        }
        self.buffer.push_str("</sheetData>");
        Ok(())
    }

    fn write_row(&mut self, row: &Row) -> Result<(), SheetWriteError> {
        let Row {
            r,
            spans: _,
            s,
            custom_format,
            ht,
            hidden,
            custom_height,
            outline_level,
            cells,
        } = row;
        self.buffer.push_str("<row");
        self.push_u32_attribute("r", *r);
        if let Some(s) = s {
            self.push_u32_attribute("s", *s);
        }
        if let Some(custom_format) = custom_format {
            self.push_bool_attribute("customFormat", *custom_format);
        }
        if let Some(ht) = ht {
            // f64 Display, as quick-xml's serializer formats it.
            let _ = write!(self.buffer, " ht=\"{ht}\"");
        }
        if let Some(hidden) = hidden {
            self.push_bool_attribute("hidden", *hidden);
        }
        if let Some(custom_height) = custom_height {
            self.push_bool_attribute("customHeight", *custom_height);
        }
        if let Some(outline_level) = outline_level {
            self.push_u32_attribute("outlineLevel", u32::from(*outline_level));
        }
        if cells.is_empty() {
            self.buffer.push_str("/>");
            return Ok(());
        }
        self.buffer.push('>');
        for cell in cells {
            self.write_cell(cell)?;
            self.flush_when_full()?;
        }
        self.buffer.push_str("</row>");
        Ok(())
    }

    fn write_cell(&mut self, cell: &Cell) -> Result<(), SheetWriteError> {
        let Cell {
            r,
            col: _,
            s,
            t,
            f,
            v,
            is,
        } = cell;
        if is
            .as_deref()
            .is_some_and(|inline| !inline.r.is_empty() || !inline.r_ph.is_empty())
        {
            // Rich or phonetic inline text: quick-xml writes the whole cell.
            return self.serialize_element("c", cell);
        }
        // A CompactCellRef holds canonical ASCII letters and digits only.
        self.buffer.push_str("<c r=\"");
        self.buffer.push_str(r.as_str());
        self.buffer.push('"');
        if let Some(s) = s {
            self.push_u32_attribute("s", *s);
        }
        if let Some(tag) = t.as_str() {
            self.buffer.push_str(" t=\"");
            self.buffer.push_str(tag);
            self.buffer.push('"');
        }
        if f.is_none() && v.is_none() && is.is_none() {
            self.buffer.push_str("/>");
            return Ok(());
        }
        self.buffer.push('>');
        if let Some(formula) = f {
            self.write_formula(formula);
        }
        if let Some(value) = v {
            self.push_text_element("v", value);
        }
        if let Some(inline) = is {
            self.write_inline_string(inline);
        }
        self.buffer.push_str("</c>");
        Ok(())
    }

    fn write_formula(&mut self, formula: &CellFormula) {
        let CellFormula {
            t,
            reference,
            si,
            value,
        } = formula;
        self.buffer.push_str("<f");
        if let Some(t) = t {
            self.push_attribute("t", t);
        }
        if let Some(reference) = reference {
            self.push_attribute("ref", reference);
        }
        if let Some(si) = si {
            self.push_u32_attribute("si", *si);
        }
        match value.as_deref() {
            None | Some("") => self.buffer.push_str("/>"),
            Some(value) => {
                self.buffer.push('>');
                push_escaped(&mut self.buffer, value, self.text);
                self.buffer.push_str("</f>");
            }
        }
    }

    /// Plain inline text only; rich and phonetic runs take the serde path.
    fn write_inline_string(&mut self, inline: &InlineString) {
        let InlineString { t, r: _, r_ph: _ } = inline;
        match t {
            None => self.buffer.push_str("<is/>"),
            Some(t) => {
                self.buffer.push_str("<is>");
                let encoded = crate::xstring::encode(t);
                self.push_text_element("t", &encoded);
                self.buffer.push_str("</is>");
            }
        }
    }
}

/// Forwards quick-xml's output to [`WorksheetSink::serialized`] and remembers a
/// sink failure, after which it makes no further sink calls.
struct SerializedOutput<'a, S: WorksheetSink> {
    sink: &'a mut S,
    failed: bool,
}

impl<S: WorksheetSink> fmt::Write for SerializedOutput<'_, S> {
    fn write_str(&mut self, xml: &str) -> fmt::Result {
        if self.failed {
            return Err(fmt::Error);
        }
        if xml.is_empty() {
            return Ok(());
        }
        let result = self.sink.serialized(xml);
        self.failed = result.is_err();
        result
    }
}

fn not_a_struct() -> SheetWriteError {
    SheetWriteError::Custom("the worksheet writer expected a worksheet struct".to_string())
}

fn not_an_attribute() -> SheetWriteError {
    SheetWriteError::Custom("the worksheet writer expected a simple attribute value".to_string())
}

macro_rules! reject {
    ($error:ident; $($method:ident($($argument:ty),*);)*) => {
        $(
            fn $method(self, $(_: $argument),*) -> Result<Self::Ok, Self::Error> {
                Err($error())
            }
        )*
    };
}

/// Serializer for the worksheet root: receives the derived field sequence of
/// [`WorksheetXml`] and routes each field.
struct Splitter<'w, 's, S: WorksheetSink> {
    writer: &'w mut Writer<'s, S>,
    worksheet: &'w WorksheetXml,
}

impl<'w, 's, S: WorksheetSink> ser::Serializer for Splitter<'w, 's, S> {
    type Ok = ();
    type Error = SheetWriteError;
    type SerializeSeq = Impossible<(), SheetWriteError>;
    type SerializeTuple = Impossible<(), SheetWriteError>;
    type SerializeTupleStruct = Impossible<(), SheetWriteError>;
    type SerializeTupleVariant = Impossible<(), SheetWriteError>;
    type SerializeMap = Impossible<(), SheetWriteError>;
    type SerializeStruct = SplitStruct<'w, 's, S>;
    type SerializeStructVariant = Impossible<(), SheetWriteError>;

    reject! { not_a_struct;
        serialize_bool(bool);
        serialize_i8(i8);
        serialize_i16(i16);
        serialize_i32(i32);
        serialize_i64(i64);
        serialize_u8(u8);
        serialize_u16(u16);
        serialize_u32(u32);
        serialize_u64(u64);
        serialize_f32(f32);
        serialize_f64(f64);
        serialize_char(char);
        serialize_str(&str);
        serialize_bytes(&[u8]);
        serialize_none();
        serialize_unit();
        serialize_unit_struct(&'static str);
        serialize_unit_variant(&'static str, u32, &'static str);
    }

    fn serialize_some<T: ?Sized + Serialize>(self, _: &T) -> Result<(), SheetWriteError> {
        Err(not_a_struct())
    }

    fn serialize_newtype_struct<T: ?Sized + Serialize>(
        self,
        _: &'static str,
        _: &T,
    ) -> Result<(), SheetWriteError> {
        Err(not_a_struct())
    }

    fn serialize_newtype_variant<T: ?Sized + Serialize>(
        self,
        _: &'static str,
        _: u32,
        _: &'static str,
        _: &T,
    ) -> Result<(), SheetWriteError> {
        Err(not_a_struct())
    }

    fn serialize_seq(self, _: Option<usize>) -> Result<Self::SerializeSeq, SheetWriteError> {
        Err(not_a_struct())
    }

    fn serialize_tuple(self, _: usize) -> Result<Self::SerializeTuple, SheetWriteError> {
        Err(not_a_struct())
    }

    fn serialize_tuple_struct(
        self,
        _: &'static str,
        _: usize,
    ) -> Result<Self::SerializeTupleStruct, SheetWriteError> {
        Err(not_a_struct())
    }

    fn serialize_tuple_variant(
        self,
        _: &'static str,
        _: u32,
        _: &'static str,
        _: usize,
    ) -> Result<Self::SerializeTupleVariant, SheetWriteError> {
        Err(not_a_struct())
    }

    fn serialize_map(self, _: Option<usize>) -> Result<Self::SerializeMap, SheetWriteError> {
        Err(not_a_struct())
    }

    fn serialize_struct(
        self,
        name: &'static str,
        _: usize,
    ) -> Result<Self::SerializeStruct, SheetWriteError> {
        self.writer.buffer.push('<');
        self.writer.buffer.push_str(name);
        Ok(SplitStruct {
            writer: self.writer,
            worksheet: self.worksheet,
            name,
            has_elements: false,
        })
    }

    fn serialize_struct_variant(
        self,
        _: &'static str,
        _: u32,
        _: &'static str,
        _: usize,
    ) -> Result<Self::SerializeStructVariant, SheetWriteError> {
        Err(not_a_struct())
    }
}

/// Field router for the worksheet root: attributes in place, `sheetData` written
/// directly, every other element through quick-xml.
struct SplitStruct<'w, 's, S: WorksheetSink> {
    writer: &'w mut Writer<'s, S>,
    worksheet: &'w WorksheetXml,
    name: &'static str,
    has_elements: bool,
}

impl<S: WorksheetSink> SerializeStruct for SplitStruct<'_, '_, S> {
    type Ok = ();
    type Error = SheetWriteError;

    fn serialize_field<T: ?Sized + Serialize>(
        &mut self,
        key: &'static str,
        value: &T,
    ) -> Result<(), SheetWriteError> {
        if let Some(attribute) = key.strip_prefix('@') {
            if self.has_elements {
                return Err(SheetWriteError::Custom(format!(
                    "worksheet attribute {attribute} follows an element"
                )));
            }
            let buffer = &mut self.writer.buffer;
            buffer.push(' ');
            buffer.push_str(attribute);
            buffer.push_str("=\"");
            value.serialize(AttrValue {
                out: buffer,
                table: self.writer.attribute,
            })?;
            self.writer.buffer.push('"');
            return Ok(());
        }
        if !self.has_elements {
            self.writer.buffer.push('>');
            self.has_elements = true;
        }
        if key == "sheetData" {
            self.writer.write_sheet_data(&self.worksheet.sheet_data)
        } else {
            self.writer.serialize_element(key, value)
        }
    }

    fn skip_field(&mut self, _: &'static str) -> Result<(), SheetWriteError> {
        Ok(())
    }

    fn end(self) -> Result<(), SheetWriteError> {
        if self.has_elements {
            self.writer.buffer.push_str("</");
            self.writer.buffer.push_str(self.name);
            self.writer.buffer.push('>');
        } else {
            self.writer.buffer.push_str("/>");
        }
        self.writer.flush()
    }
}

/// Serializer for one root attribute value, escaped by `table`.
struct AttrValue<'a> {
    out: &'a mut String,
    table: &'static ByteTable,
}

impl AttrValue<'_> {
    fn display(self, value: impl fmt::Display) -> Result<(), SheetWriteError> {
        let _ = write!(self.out, "{value}");
        Ok(())
    }
}

impl ser::Serializer for AttrValue<'_> {
    type Ok = ();
    type Error = SheetWriteError;
    type SerializeSeq = Impossible<(), SheetWriteError>;
    type SerializeTuple = Impossible<(), SheetWriteError>;
    type SerializeTupleStruct = Impossible<(), SheetWriteError>;
    type SerializeTupleVariant = Impossible<(), SheetWriteError>;
    type SerializeMap = Impossible<(), SheetWriteError>;
    type SerializeStruct = Impossible<(), SheetWriteError>;
    type SerializeStructVariant = Impossible<(), SheetWriteError>;

    fn serialize_bool(self, value: bool) -> Result<(), SheetWriteError> {
        self.out.push_str(bool_text(value));
        Ok(())
    }

    fn serialize_i8(self, value: i8) -> Result<(), SheetWriteError> {
        self.display(value)
    }

    fn serialize_i16(self, value: i16) -> Result<(), SheetWriteError> {
        self.display(value)
    }

    fn serialize_i32(self, value: i32) -> Result<(), SheetWriteError> {
        self.display(value)
    }

    fn serialize_i64(self, value: i64) -> Result<(), SheetWriteError> {
        self.display(value)
    }

    fn serialize_u8(self, value: u8) -> Result<(), SheetWriteError> {
        self.display(value)
    }

    fn serialize_u16(self, value: u16) -> Result<(), SheetWriteError> {
        self.display(value)
    }

    fn serialize_u32(self, value: u32) -> Result<(), SheetWriteError> {
        self.display(value)
    }

    fn serialize_u64(self, value: u64) -> Result<(), SheetWriteError> {
        self.display(value)
    }

    fn serialize_f32(self, value: f32) -> Result<(), SheetWriteError> {
        self.display(value)
    }

    fn serialize_f64(self, value: f64) -> Result<(), SheetWriteError> {
        self.display(value)
    }

    fn serialize_char(self, value: char) -> Result<(), SheetWriteError> {
        self.serialize_str(value.encode_utf8(&mut [0u8; 4]))
    }

    fn serialize_str(self, value: &str) -> Result<(), SheetWriteError> {
        push_escaped(self.out, value, self.table);
        Ok(())
    }

    fn serialize_none(self) -> Result<(), SheetWriteError> {
        Ok(())
    }

    fn serialize_some<T: ?Sized + Serialize>(self, value: &T) -> Result<(), SheetWriteError> {
        value.serialize(self)
    }

    fn serialize_unit_variant(
        self,
        _: &'static str,
        _: u32,
        variant: &'static str,
    ) -> Result<(), SheetWriteError> {
        self.serialize_str(variant)
    }

    fn serialize_newtype_struct<T: ?Sized + Serialize>(
        self,
        _: &'static str,
        value: &T,
    ) -> Result<(), SheetWriteError> {
        value.serialize(self)
    }

    reject! { not_an_attribute;
        serialize_bytes(&[u8]);
        serialize_unit();
        serialize_unit_struct(&'static str);
    }

    fn serialize_newtype_variant<T: ?Sized + Serialize>(
        self,
        _: &'static str,
        _: u32,
        _: &'static str,
        _: &T,
    ) -> Result<(), SheetWriteError> {
        Err(not_an_attribute())
    }

    fn serialize_seq(self, _: Option<usize>) -> Result<Self::SerializeSeq, SheetWriteError> {
        Err(not_an_attribute())
    }

    fn serialize_tuple(self, _: usize) -> Result<Self::SerializeTuple, SheetWriteError> {
        Err(not_an_attribute())
    }

    fn serialize_tuple_struct(
        self,
        _: &'static str,
        _: usize,
    ) -> Result<Self::SerializeTupleStruct, SheetWriteError> {
        Err(not_an_attribute())
    }

    fn serialize_tuple_variant(
        self,
        _: &'static str,
        _: u32,
        _: &'static str,
        _: usize,
    ) -> Result<Self::SerializeTupleVariant, SheetWriteError> {
        Err(not_an_attribute())
    }

    fn serialize_map(self, _: Option<usize>) -> Result<Self::SerializeMap, SheetWriteError> {
        Err(not_an_attribute())
    }

    fn serialize_struct(
        self,
        _: &'static str,
        _: usize,
    ) -> Result<Self::SerializeStruct, SheetWriteError> {
        Err(not_an_attribute())
    }

    fn serialize_struct_variant(
        self,
        _: &'static str,
        _: u32,
        _: &'static str,
        _: usize,
    ) -> Result<Self::SerializeStructVariant, SheetWriteError> {
        Err(not_an_attribute())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::namespaces::{RELATIONSHIPS, SPREADSHEET_ML};
    use crate::shared_strings::{BoolVal, RPr, R, T};
    use crate::worksheet::{CellTypeTag, CompactCellRef, PhoneticRun};

    fn wrap(sheet_data: &str) -> String {
        format!("<worksheet xmlns=\"{SPREADSHEET_ML}\" xmlns:r=\"{RELATIONSHIPS}\">{sheet_data}</worksheet>")
    }

    fn sheet(rows: Vec<Row>) -> WorksheetXml {
        WorksheetXml {
            sheet_data: SheetData { rows },
            ..WorksheetXml::default()
        }
    }

    fn row(r: u32, cells: Vec<Cell>) -> Row {
        Row {
            r,
            spans: None,
            s: None,
            custom_format: None,
            ht: None,
            hidden: None,
            custom_height: None,
            outline_level: None,
            cells,
        }
    }

    fn cell(reference: &str) -> Cell {
        Cell {
            r: CompactCellRef::new(reference).unwrap(),
            col: 1,
            s: None,
            t: CellTypeTag::None,
            f: None,
            v: None,
            is: None,
        }
    }

    fn one_cell(cell: Cell) -> WorksheetXml {
        sheet(vec![row(1, vec![cell])])
    }

    fn formula(
        t: Option<&str>,
        reference: Option<&str>,
        si: Option<u32>,
        value: Option<&str>,
    ) -> Box<CellFormula> {
        Box::new(CellFormula {
            t: t.map(str::to_string),
            reference: reference.map(str::to_string),
            si,
            value: value.map(str::to_string),
        })
    }

    fn inline(t: Option<&str>) -> Box<InlineString> {
        Box::new(InlineString {
            t: t.map(str::to_string),
            r: vec![],
            r_ph: vec![],
        })
    }

    /// Both quick-xml and the writer produce `expected` for `worksheet`.
    fn assert_pin(worksheet: &WorksheetXml, expected: &str) {
        assert_eq!(
            quick_xml::se::to_string(worksheet).unwrap(),
            expected,
            "quick-xml"
        );
        assert_eq!(worksheet_to_string(worksheet).unwrap(), expected, "writer");
    }

    fn assert_cell_pin(cell: Cell, expected_cell: &str) {
        assert_pin(
            &one_cell(cell),
            &wrap(&format!(
                "<sheetData><row r=\"1\">{expected_cell}</row></sheetData>"
            )),
        );
    }

    #[test]
    fn pin_w1_empty_sheet_data() {
        assert_pin(&sheet(vec![]), &wrap("<sheetData/>"));
    }

    #[test]
    fn pin_w2_row_without_cells() {
        assert_pin(
            &sheet(vec![row(1, vec![])]),
            &wrap("<sheetData><row r=\"1\"/></sheetData>"),
        );
    }

    #[test]
    fn pin_w3_cell_without_children() {
        assert_cell_pin(cell("A1"), "<c r=\"A1\"/>");
        let mut styled = cell("A1");
        styled.s = Some(2);
        assert_cell_pin(styled, "<c r=\"A1\" s=\"2\"/>");
    }

    #[test]
    fn pin_w4_empty_value() {
        let mut value = cell("A1");
        value.v = Some(String::new());
        assert_cell_pin(value, "<c r=\"A1\"><v/></c>");
    }

    #[test]
    fn pin_w5_formula_forms() {
        for (f, expected) in [
            (formula(None, None, None, None), "<f/>"),
            (formula(None, None, None, Some("")), "<f/>"),
            (
                formula(Some("shared"), None, Some(0), None),
                "<f t=\"shared\" si=\"0\"/>",
            ),
            (
                formula(Some("shared"), Some("A1:A2"), Some(0), Some("A1")),
                "<f t=\"shared\" ref=\"A1:A2\" si=\"0\">A1</f>",
            ),
            (formula(None, None, None, Some("A1")), "<f>A1</f>"),
        ] {
            let mut with_formula = cell("A1");
            with_formula.f = Some(f);
            assert_cell_pin(with_formula, &format!("<c r=\"A1\">{expected}</c>"));
        }
    }

    #[test]
    fn pin_w6_inline_string_forms() {
        for (is, expected) in [
            (inline(None), "<is/>"),
            (inline(Some("")), "<is><t/></is>"),
            (inline(Some("a")), "<is><t>a</t></is>"),
        ] {
            let mut with_inline = cell("A1");
            with_inline.t = CellTypeTag::InlineString;
            with_inline.is = Some(is);
            assert_cell_pin(
                with_inline,
                &format!("<c r=\"A1\" t=\"inlineStr\">{expected}</c>"),
            );
        }
    }

    #[test]
    fn pin_w7_row_attributes() {
        let mut full = row(3, vec![]);
        full.spans = Some("1:2".to_string());
        full.s = Some(4);
        full.custom_format = Some(true);
        full.ht = Some(15.75);
        full.hidden = Some(false);
        full.custom_height = Some(true);
        full.outline_level = Some(2);
        assert_pin(
            &sheet(vec![full]),
            &wrap("<sheetData><row r=\"3\" s=\"4\" customFormat=\"true\" ht=\"15.75\" hidden=\"false\" customHeight=\"true\" outlineLevel=\"2\"/></sheetData>"),
        );
        for (ht, text) in [
            (15.0, "15"),
            (15.75, "15.75"),
            (0.1, "0.1"),
            (1e-7, "0.0000001"),
            (1e21, "1000000000000000000000"),
            (-0.0, "-0"),
        ] {
            let mut sized = row(1, vec![]);
            sized.ht = Some(ht);
            assert_pin(
                &sheet(vec![sized]),
                &wrap(&format!(
                    "<sheetData><row r=\"1\" ht=\"{text}\"/></sheetData>"
                )),
            );
        }
    }

    #[test]
    fn pin_w8_cell_attribute_and_child_order() {
        let mut full = cell("B2");
        full.s = Some(1);
        full.t = CellTypeTag::FormulaString;
        full.f = Some(formula(None, None, None, Some("A1")));
        full.v = Some("x".to_string());
        full.is = Some(inline(Some("y")));
        assert_pin(
            &sheet(vec![row(2, vec![full])]),
            &wrap("<sheetData><row r=\"2\"><c r=\"B2\" s=\"1\" t=\"str\"><f>A1</f><v>x</v><is><t>y</t></is></c></row></sheetData>"),
        );
    }

    #[test]
    fn pin_w9_text_escaping() {
        let mut value = cell("A1");
        value.v = Some("&<>\r\t\n\"'".to_string());
        assert_cell_pin(value, "<c r=\"A1\"><v>&amp;&lt;&gt;&#13;\t\n\"'</v></c>");
        let mut with_formula = cell("A1");
        with_formula.f = Some(formula(None, None, None, Some("&<>\r\t\n\"'")));
        assert_cell_pin(
            with_formula,
            "<c r=\"A1\"><f>&amp;&lt;&gt;&#13;\t\n\"'</f></c>",
        );
        let mut with_inline = cell("A1");
        with_inline.is = Some(inline(Some("&<>\r\t\n\"'")));
        assert_cell_pin(
            with_inline,
            "<c r=\"A1\"><is><t>&amp;&lt;&gt;&#13;\t\n\"'</t></is></c>",
        );
    }

    #[test]
    fn pin_w10_attribute_escaping() {
        let raw = "&<>\"\t\n\r'";
        let escaped = "&amp;&lt;&gt;&quot;&#9;&#10;&#13;'";
        let mut with_formula = cell("A1");
        with_formula.f = Some(formula(Some(raw), Some(raw), None, None));
        assert_cell_pin(
            with_formula,
            &format!("<c r=\"A1\"><f t=\"{escaped}\" ref=\"{escaped}\"/></c>"),
        );
        let mut namespaces = sheet(vec![]);
        namespaces.xmlns = raw.to_string();
        namespaces.xmlns_r = raw.to_string();
        assert_pin(
            &namespaces,
            &format!(
                "<worksheet xmlns=\"{escaped}\" xmlns:r=\"{escaped}\"><sheetData/></worksheet>"
            ),
        );
    }

    #[test]
    fn pin_w11_xstring_only_in_inline_text() {
        let mut with_inline = cell("A1");
        with_inline.is = Some(inline(Some("_x0041_\u{1}")));
        assert_cell_pin(
            with_inline,
            "<c r=\"A1\"><is><t>_x005F_x0041__x0001_</t></is></c>",
        );
        let mut value = cell("A1");
        value.v = Some("_x0041_\u{1}".to_string());
        assert_cell_pin(value, "<c r=\"A1\"><v>_x0041_\u{1}</v></c>");
    }

    #[test]
    fn pin_w12_rich_inline_cell_takes_the_serde_path() {
        let mut rich = cell("A1");
        rich.t = CellTypeTag::InlineString;
        rich.is = Some(Box::new(InlineString {
            t: None,
            r: vec![
                R {
                    r_pr: Some(RPr {
                        r_font: None,
                        family: None,
                        b: Some(BoolVal { val: Some(true) }),
                        i: None,
                        strike: None,
                        color: None,
                        sz: None,
                        u: None,
                        vert_align: None,
                        scheme: None,
                    }),
                    t: T {
                        xml_space: Some("preserve".to_string()),
                        value: " bold \u{1}".to_string(),
                    },
                },
                R {
                    r_pr: None,
                    t: T {
                        xml_space: None,
                        value: "plain".to_string(),
                    },
                },
            ],
            r_ph: vec![PhoneticRun {
                sb: Some(0),
                eb: Some(1),
                value: "x".to_string(),
            }],
        }));
        assert_cell_pin(
            rich,
            "<c r=\"A1\" t=\"inlineStr\"><is><r><rPr><b val=\"true\"/></rPr><t xml:space=\"preserve\"> bold _x0001_</t></r><r><t>plain</t></r><rPh sb=\"0\" eb=\"1\">x</rPh></is></c>",
        );
    }

    #[test]
    fn push_u32_matches_display() {
        let mut values = vec![0, 1, 9, 10, 99, 100, u32::MAX];
        let mut power = 1u32;
        for _ in 0..9 {
            power *= 10;
            values.extend([power - 1, power, power + 1]);
        }
        let mut state = 0x9E37_79B9_7F4A_7C15_u64;
        for _ in 0..10_000 {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            values.push((state >> 32) as u32 >> (state % 32));
        }
        for value in values {
            let mut out = String::new();
            push_u32(&mut out, value);
            assert_eq!(out, value.to_string());
        }
    }

    /// A worksheet with every optional head and tail field present.
    fn full_worksheet() -> WorksheetXml {
        let xml = format!(
            "<worksheet xmlns=\"{SPREADSHEET_ML}\" xmlns:r=\"{RELATIONSHIPS}\">\
             <sheetPr codeName=\"Sheet1\" filterMode=\"false\"><tabColor rgb=\"FFFF0000\"/><outlinePr summaryBelow=\"true\" summaryRight=\"false\"/></sheetPr>\
             <dimension ref=\"A1:C3\"/>\
             <sheetViews><sheetView tabSelected=\"true\" workbookViewId=\"0\"><pane xSplit=\"1\" ySplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\" activeCell=\"B2\" sqref=\"B2\"/></sheetView></sheetViews>\
             <sheetFormatPr defaultRowHeight=\"15\" defaultColWidth=\"9.5\" customHeight=\"true\" outlineLevelRow=\"1\" outlineLevelCol=\"1\"/>\
             <cols><col min=\"1\" max=\"2\" width=\"12.5\" style=\"1\" hidden=\"false\" customWidth=\"true\" outlineLevel=\"1\"/></cols>\
             <sheetData><row r=\"1\" ht=\"20\" customHeight=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\" t=\"inlineStr\"><is><r><t>rich</t></r></is></c></row></sheetData>\
             <sheetProtection password=\"ABCD\" sheet=\"true\"/>\
             <autoFilter ref=\"A1:C3\"/>\
             <mergeCells count=\"1\"><mergeCell ref=\"A1:B1\"/></mergeCells>\
             <conditionalFormatting sqref=\"A1:A3\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>5</formula></cfRule></conditionalFormatting>\
             <conditionalFormatting sqref=\"B1:B3\"><cfRule type=\"expression\" priority=\"2\"><formula>B1&gt;0</formula></cfRule></conditionalFormatting>\
             <dataValidations count=\"1\"><dataValidation type=\"list\" allowBlank=\"true\" sqref=\"C1\"><formula1>\"a,b\"</formula1></dataValidation></dataValidations>\
             <hyperlinks><hyperlink ref=\"A1\" r:id=\"rId1\" display=\"x &amp; y\"/></hyperlinks>\
             <printOptions gridLines=\"true\"/>\
             <pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>\
             <pageSetup paperSize=\"9\" orientation=\"landscape\"/>\
             <headerFooter><oddHeader>&amp;CTitle</oddHeader><oddFooter>Page &amp;P</oddFooter></headerFooter>\
             <rowBreaks count=\"1\" manualBreakCount=\"1\"><brk id=\"5\" max=\"16383\" man=\"true\"/></rowBreaks>\
             <colBreaks count=\"1\"><brk id=\"3\" max=\"1048575\" man=\"true\"/></colBreaks>\
             <drawing r:id=\"rId2\"/>\
             <legacyDrawing r:id=\"rId3\"/>\
             <controls><control shapeId=\"1025\" r:id=\"rId5\" name=\"Button 1\"/></controls>\
             <tableParts count=\"1\"><tablePart r:id=\"rId4\"/></tableParts>\
             </worksheet>"
        );
        quick_xml::de::from_str(&xml).unwrap()
    }

    #[test]
    fn head_and_tail_fields_match_in_context_serialization() {
        let worksheet = full_worksheet();
        let WorksheetXml {
            xmlns: _,
            xmlns_r: _,
            sheet_pr,
            dimension,
            sheet_views,
            sheet_format_pr,
            cols,
            sheet_data,
            sheet_protection,
            auto_filter,
            merge_cells,
            conditional_formatting,
            data_validations,
            hyperlinks,
            print_options,
            page_margins,
            page_setup,
            header_footer,
            row_breaks,
            col_breaks,
            drawing,
            legacy_drawing,
            controls,
            table_parts,
        } = &worksheet;
        assert!(sheet_pr.is_some() && dimension.is_some() && sheet_views.is_some());
        assert!(sheet_format_pr.is_some() && cols.is_some() && sheet_protection.is_some());
        assert!(auto_filter.is_some() && merge_cells.is_some() && data_validations.is_some());
        assert!(hyperlinks.is_some() && print_options.is_some() && page_margins.is_some());
        assert!(page_setup.is_some() && header_footer.is_some() && row_breaks.is_some());
        assert!(col_breaks.is_some() && drawing.is_some() && legacy_drawing.is_some());
        assert!(controls.is_some() && table_parts.is_some());
        assert_eq!(conditional_formatting.len(), 2);
        assert_eq!(sheet_data.rows.len(), 1);
        let expected = quick_xml::se::to_string(&worksheet).unwrap();
        assert_eq!(worksheet_to_string(&worksheet).unwrap(), expected);
    }

    #[test]
    fn worksheet_attribute_fields_are_the_two_namespaces() {
        // quick-xml writes every attribute field of the root into its start
        // tag; with every optional field present, that tag lists them all.
        let xml = quick_xml::se::to_string(&full_worksheet()).unwrap();
        let mut reader = quick_xml::Reader::from_str(&xml);
        let quick_xml::events::Event::Start(root) = reader.read_event().unwrap() else {
            panic!("the worksheet must start with its root element");
        };
        let names: Vec<String> = root
            .attributes()
            .map(|attribute| attribute.unwrap().key.as_ref().to_string())
            .collect();
        assert_eq!(names, ["xmlns", "xmlns:r"]);
    }

    /// Fails on its `fail_at`-th call and counts every call it receives.
    struct FailingSink {
        calls: usize,
        fail_at: usize,
        direct_calls: usize,
        fail_at_direct: usize,
    }

    impl FailingSink {
        fn record(&mut self, direct: bool) -> fmt::Result {
            self.calls += 1;
            if direct {
                self.direct_calls += 1;
                if self.direct_calls == self.fail_at_direct {
                    return Err(fmt::Error);
                }
            }
            if self.calls == self.fail_at {
                return Err(fmt::Error);
            }
            Ok(())
        }
    }

    impl WorksheetSink for FailingSink {
        fn serialized(&mut self, _: &str) -> fmt::Result {
            self.record(false)
        }

        fn direct(&mut self, _: &str) -> fmt::Result {
            self.record(true)
        }
    }

    #[test]
    fn write_worksheet_stops_after_sink_error() {
        let mut worksheet = full_worksheet();
        let mut rows = Vec::new();
        for r in 1..=2_000u32 {
            let mut value = cell(&format!("A{r}"));
            value.v = Some("v".repeat(100));
            rows.push(row(r, vec![value]));
        }
        worksheet.sheet_data.rows = rows;
        let mut total = FailingSink {
            calls: 0,
            fail_at: usize::MAX,
            direct_calls: 0,
            fail_at_direct: usize::MAX,
        };
        write_worksheet(&worksheet, CharPolicy::Drop, &mut total).unwrap();
        assert!(
            total.direct_calls >= 4,
            "sheetData must span several direct calls"
        );
        for fail_at in 1..=6 {
            let mut sink = FailingSink {
                calls: 0,
                fail_at,
                direct_calls: 0,
                fail_at_direct: usize::MAX,
            };
            let result = write_worksheet(&worksheet, CharPolicy::Drop, &mut sink);
            assert!(
                matches!(result, Err(SheetWriteError::Sink)),
                "call {fail_at}: {result:?}"
            );
            assert_eq!(sink.calls, fail_at, "no sink call after the failing one");
        }
        // The first direct call writes the root start tag; the third is inside sheetData.
        let mut sink = FailingSink {
            calls: 0,
            fail_at: usize::MAX,
            direct_calls: 0,
            fail_at_direct: 3,
        };
        let result = write_worksheet(&worksheet, CharPolicy::Drop, &mut sink);
        assert!(matches!(result, Err(SheetWriteError::Sink)), "{result:?}");
        assert_eq!(sink.direct_calls, 3);
        assert!(sink.calls < total.calls);
    }
}
