//! Utility modules for cell-reference conversion and Excel constants.

pub mod cell_ref;
pub mod constants;
pub(crate) mod decimal;
pub(crate) mod text_limits;
pub(crate) mod xml_output;

pub(crate) fn is_xml_char(ch: char) -> bool {
    matches!(ch, '\t' | '\n' | '\r')
        || matches!(ch as u32, 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF)
}

/// Whether the `t` element holding `text` needs `xml:space="preserve"`: it
/// starts or ends with a space, holds two spaces in a row, or holds a tab or
/// line break.
pub(crate) fn needs_space_preserve(text: &str) -> bool {
    let bytes = text.as_bytes();
    if bytes.first() == Some(&b' ') || bytes.last() == Some(&b' ') {
        return true;
    }
    let mut after_space = false;
    for &byte in bytes {
        match byte {
            b'\n' | b'\r' | b'\t' => return true,
            b' ' if after_space => return true,
            b' ' => after_space = true,
            _ => after_space = false,
        }
    }
    false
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

/// Reject an error cell value that is not one of Excel's error tokens
/// (`#N/A`, `#DIV/0!`, ...). [`stored_error_code`] is what a file gets for it.
pub(crate) fn validate_error_cell_value(value: &str) -> crate::error::Result<()> {
    if crate::output::is_excel_error_token(value) {
        Ok(())
    } else {
        Err(crate::error::Error::InvalidArgument(
            "error cell value must be an Excel error token such as #N/A or #DIV/0!".to_string(),
        ))
    }
}

/// The error code that a file stores for the error value `code`. Excel 16.118 does not
/// open a file with a cell that holds another code, such as `#CALC!` or `#SPILL!`, and
/// stores `#VALUE!` for them itself.
pub(crate) fn stored_error_code(code: &str) -> &str {
    match code {
        "#NULL!" | "#DIV/0!" | "#VALUE!" | "#REF!" | "#NAME?" | "#NUM!" | "#N/A"
        | "#GETTING_DATA" | "#BUSY!" => code,
        _ => "#VALUE!",
    }
}
