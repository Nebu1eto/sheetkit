//! Colour values written to OOXML `rgb` attributes.

use crate::error::{Echo, Error, Result};

/// Parse a colour given as `RRGGBB` or `AARRGGBB` hex digits.
///
/// One leading `#` is accepted and case does not matter. Returns the eight
/// upper-case digits an `rgb` attribute holds, with alpha `FF` when `input`
/// has none. Anything else is `Error::InvalidArgument`.
pub fn parse_argb(input: &str) -> Result<String> {
    let digits = input.strip_prefix('#').unwrap_or(input);
    let alpha = match digits.len() {
        6 => "FF",
        8 => "",
        _ => return Err(invalid(input)),
    };
    if !digits.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        return Err(invalid(input));
    }
    Ok(format!("{alpha}{}", digits.to_ascii_uppercase()))
}

fn invalid(input: &str) -> Error {
    Error::InvalidArgument(format!(
        "invalid colour '{}': expected RRGGBB or AARRGGBB hex",
        Echo(input)
    ))
}
