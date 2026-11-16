//! Utility modules for cell-reference conversion and Excel constants.

pub mod cell_ref;
pub mod constants;

pub(crate) fn is_xml_char(ch: char) -> bool {
    matches!(ch, '\t' | '\n' | '\r')
        || matches!(ch as u32, 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF)
}

/// Append the replacement text of an entity or character reference event to
/// `out`.
///
/// Resolves character references and the five predefined XML entities, the
/// same set that `quick_xml::escape::unescape` accepts. Any other entity
/// name and any invalid character reference is an error.
pub(crate) fn push_general_ref(
    out: &mut String,
    reference: &quick_xml::events::BytesRef<'_>,
) -> Result<(), quick_xml::Error> {
    if let Some(ch) = reference.resolve_char_ref()? {
        out.push(ch);
        return Ok(());
    }
    let name: &str = reference;
    match quick_xml::escape::resolve_predefined_entity(name) {
        Some(value) => {
            out.push_str(value);
            Ok(())
        }
        None => Err(quick_xml::escape::EscapeError::UnrecognizedEntity(
            0..name.len(),
            name.to_string(),
        )
        .into()),
    }
}
