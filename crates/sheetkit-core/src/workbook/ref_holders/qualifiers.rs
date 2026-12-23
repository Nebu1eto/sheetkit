//! Sheet names inside formula text.
//!
//! [`SheetNameEdit`] rewrites them when a sheet is renamed, deleted or copied.
//! String literals, structured references and references to other workbooks are
//! copied as they are.

use std::borrow::Cow;
use std::ops::Range;

use crate::sheet::{needs_quotes_in_formula, sheet_names_equal};
use crate::utils::cell_ref::{cell_name_to_coordinates, is_unquoted_sheet_name_char};

/// The error literals of formulas that contain characters outside names.
const ERROR_LITERALS: [&str; 7] = [
    "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!", "#N/A",
];

/// How deep brackets nest at most. Structured references use two levels.
const MAX_BRACKET_DEPTH: usize = 8;

/// How many brackets without an end are looked up before all further ones count
/// as plain characters, which bounds the scan of text that is not a formula.
const MAX_UNCLOSED_BRACKETS: usize = 16;

/// The sheet name in front of a reference, or the two of a 3-D reference.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Qualifier<'t> {
    /// The names with their quotes and the exclamation mark.
    range: Range<usize>,
    first: Cow<'t, str>,
    /// The second name of a 3-D reference.
    last: Option<Cow<'t, str>>,
    /// Whether the name is quoted behind a colon, as Excel writes the sheet of
    /// the second operand of a range: `Rate:'Data'!B2`. Without the quotes the
    /// two words would name the sheets of a 3-D reference.
    keeps_quotes: bool,
}

/// What starts at a quote or a name character.
enum Token<'t> {
    Qualifier(Qualifier<'t>),
    /// Something else that ends at this byte.
    Other(usize),
    /// A quoted name without an end; no reference follows.
    Unclosed,
}

/// A quoted or unquoted name.
struct Name<'t> {
    text: Cow<'t, str>,
    end: usize,
    is_quoted: bool,
}

/// The end of the run of characters at `at` that names consist of.
fn name_end(text: &str, at: usize) -> usize {
    text.len()
        - text[at..]
            .trim_start_matches(is_unquoted_sheet_name_char)
            .len()
}

/// The name that starts at `at`; `Err` for a quoted one without an end.
fn name_at(text: &str, at: usize) -> Result<Option<Name<'_>>, ()> {
    let bytes = text.as_bytes();
    if bytes.get(at) != Some(&b'\'') {
        let end = name_end(text, at);
        return Ok((end > at).then(|| Name {
            text: Cow::Borrowed(&text[at..end]),
            end,
            is_quoted: false,
        }));
    }
    let start = at + 1;
    let mut close = start;
    let mut is_escaped = false;
    loop {
        close += text[close..].find('\'').ok_or(())?;
        if bytes.get(close + 1) != Some(&b'\'') {
            break;
        }
        is_escaped = true;
        close += 2;
    }
    let content = &text[start..close];
    Ok(Some(Name {
        text: if is_escaped {
            Cow::Owned(content.replace("''", "'"))
        } else {
            Cow::Borrowed(content)
        },
        end: close + 1,
        is_quoted: true,
    }))
}

/// Read the quoted name or the run of name characters at `at`. `follows_dollar`
/// tells that a `$` precedes it, which no sheet name has.
fn token_at(text: &str, at: usize, follows_dollar: bool) -> Token<'_> {
    let bytes = text.as_bytes();
    let name = match name_at(text, at) {
        Ok(Some(name)) => name,
        Ok(None) => return Token::Other(at + 1),
        Err(()) => return Token::Unclosed,
    };
    match bytes.get(name.end) {
        Some(b'!') => {
            let range = at..name.end + 1;
            if !name.is_quoted {
                return Token::Qualifier(Qualifier {
                    range,
                    first: name.text,
                    last: None,
                    keeps_quotes: false,
                });
            }
            // `'[Book.xlsx]Sheet1'!` and `'C:\Book.xlsx'!Name` name other
            // workbooks. No sheet name contains these characters.
            if name.text.contains(['[', ']', '\\', '/']) {
                return Token::Other(range.end);
            }
            let (first, last) = match name.text.split_once(':') {
                Some((first, last)) => (
                    Cow::Owned(first.to_string()),
                    Some(Cow::Owned(last.to_string())),
                ),
                None => (name.text, None),
            };
            Token::Qualifier(Qualifier {
                range,
                first,
                last,
                keeps_quotes: at > 0 && bytes[at - 1] == b':',
            })
        }
        Some(b':') => {
            // Excel quotes a sheet name that reads like a cell or starts with a
            // digit, so `A1:Data!B2` is a range whose second cell is qualified.
            let is_cell = !name.is_quoted
                && (follows_dollar
                    || name.text.starts_with(|c: char| c.is_ascii_digit())
                    || cell_name_to_coordinates(&name.text).is_ok());
            if is_cell {
                return Token::Other(name.end);
            }
            match name_at(text, name.end + 1) {
                Ok(Some(last)) if !last.is_quoted && bytes.get(last.end) == Some(&b'!') => {
                    Token::Qualifier(Qualifier {
                        range: at..last.end + 1,
                        first: name.text,
                        last: Some(last.text),
                        keeps_quotes: false,
                    })
                }
                _ => Token::Other(name.end),
            }
        }
        _ => Token::Other(name.end),
    }
}

/// The end of the string literal that starts at `at`.
fn string_end(text: &str, at: usize) -> usize {
    // A doubled quote reads as the start of a second literal.
    text[at + 1..]
        .find('"')
        .map_or(text.len(), |length| at + length + 2)
}

/// The end of the bracket at `at`, `None` when it does not close.
fn bracket_end(text: &str, at: usize) -> Option<usize> {
    let mut depth = 0usize;
    let mut chars = text[at..].char_indices();
    while let Some((offset, ch)) = chars.next() {
        match ch {
            // An apostrophe escapes the next character of a column name.
            '\'' => {
                chars.next();
            }
            '[' => {
                depth += 1;
                if depth > MAX_BRACKET_DEPTH {
                    return None;
                }
            }
            ']' => {
                depth -= 1;
                if depth == 0 {
                    return Some(at + offset + 1);
                }
            }
            _ => {}
        }
    }
    None
}

/// The length of the error literal at the start of `text`, 0 for none.
fn error_length(text: &str) -> usize {
    let mut literals = ERROR_LITERALS.iter();
    let literal = literals.find(|literal| {
        text.get(..literal.len())
            .is_some_and(|start| start.eq_ignore_ascii_case(literal))
    });
    literal.map_or(0, |literal| literal.len())
}

/// Every place in `text` that names a sheet of this workbook.
fn qualifiers(text: &str) -> Vec<Qualifier<'_>> {
    let bytes = text.as_bytes();
    let mut found = Vec::new();
    let mut unclosed = 0;
    let mut at = 0;
    while let Some(&byte) = bytes.get(at) {
        at = match byte {
            b'"' => string_end(text, at),
            b'[' if unclosed < MAX_UNCLOSED_BRACKETS => match bracket_end(text, at) {
                // A name directly behind the bracket belongs to the workbook
                // that the bracket holds.
                Some(end) => match text[end..].chars().next() {
                    Some(next) if is_unquoted_sheet_name_char(next) => {
                        match token_at(text, end, false) {
                            Token::Qualifier(external) => operand_end(text, external.range.end),
                            Token::Other(end) => end,
                            Token::Unclosed => break,
                        }
                    }
                    _ => end,
                },
                None => {
                    unclosed += 1;
                    at + 1
                }
            },
            b'#' => at + error_length(&text[at..]).max(1),
            _ => {
                let next = text[at..].chars().next().unwrap_or(' ');
                if next == '\'' || is_unquoted_sheet_name_char(next) {
                    let follows_dollar = at > 0 && bytes[at - 1] == b'$';
                    match token_at(text, at, follows_dollar) {
                        Token::Qualifier(qualifier) => {
                            // What follows is a reference, not another sheet.
                            let end = operand_end(text, qualifier.range.end);
                            found.push(qualifier);
                            end
                        }
                        Token::Other(end) => end,
                        Token::Unclosed => break,
                    }
                } else {
                    at + next.len_utf8()
                }
            }
        };
    }
    found
}

/// The end of the cell, row, column, name, structured reference or error
/// literal at `at`.
fn operand_end(text: &str, at: usize) -> usize {
    let error = error_length(&text[at..]);
    if error > 0 {
        return at + error;
    }
    let is_operand = |c: char| c == '$' || is_unquoted_sheet_name_char(c);
    let end = text.len() - text[at..].trim_start_matches(is_operand).len();
    if end > at && text[end..].starts_with('[') {
        return bracket_end(text, end).unwrap_or(end);
    }
    end
}

/// The text that puts one sheet, or a range of them, in front of a reference,
/// in quotes if `is_quoted` or the names need them.
fn qualifier_text(first: &str, last: Option<&str>, is_quoted: bool) -> String {
    let names = match last {
        Some(last) => format!("{first}:{last}"),
        None => first.to_string(),
    };
    if is_quoted || needs_quotes_in_formula(first) || last.is_some_and(needs_quotes_in_formula) {
        format!("'{}'!", names.replace('\'', "''"))
    } else {
        format!("{names}!")
    }
}

/// What to do with one [`Qualifier`].
enum Change {
    Keep,
    /// Name these sheets instead.
    Name(String),
    /// Put `#REF!` in the place of the whole reference.
    Invalidate,
}

/// A change of the sheet names in formulas. Names match in any letter case.
#[derive(Debug, Clone)]
pub(crate) enum SheetNameEdit {
    /// The sheet `old` is called `new` now.
    Rename { old: String, new: String },
    /// The sheet `name` goes. `sheets` lists all sheets in order, with it.
    Delete { name: String, sheets: Vec<String> },
    /// The text goes to the copy `new` of the sheet `old`. A 3-D reference
    /// keeps its sheets.
    Copy { old: String, new: String },
}

impl SheetNameEdit {
    fn change(&self, qualifier: &Qualifier<'_>) -> Change {
        let first = qualifier.first.as_ref();
        let last = qualifier.last.as_deref();
        match self {
            Self::Rename { old, new } => {
                let is_first = sheet_names_equal(first, old);
                let is_last = last.is_some_and(|last| sheet_names_equal(last, old));
                if !is_first && !is_last {
                    return Change::Keep;
                }
                let first = if is_first { new } else { first };
                let last = if is_last { Some(new.as_str()) } else { last };
                Change::Name(qualifier_text(first, last, qualifier.keeps_quotes))
            }
            Self::Copy { old, new } => match last {
                None if sheet_names_equal(first, old) => {
                    Change::Name(qualifier_text(new, None, qualifier.keeps_quotes))
                }
                _ => Change::Keep,
            },
            Self::Delete { name, sheets } => match last {
                None if sheet_names_equal(first, name) => Change::Invalidate,
                None => Change::Keep,
                Some(last) => without_sheet(name, sheets, first, last),
            },
        }
    }

    /// The formula `text` after the edit, `None` when it stays as it is.
    pub(crate) fn apply(&self, text: &str) -> Option<String> {
        let found = qualifiers(text);
        let mut edited = String::new();
        let mut copied = 0;
        for (index, qualifier) in found.iter().enumerate() {
            // The end of a range that already became `#REF!`.
            if qualifier.range.start < copied {
                continue;
            }
            let (new, end) = match self.change(qualifier) {
                Change::Keep => continue,
                Change::Name(new) => (new, qualifier.range.end),
                Change::Invalidate => {
                    let end = self.reference_end(text, qualifier.range.end, &found[index + 1..]);
                    if text[end..].starts_with('(') {
                        // A macro function; an error cannot be called.
                        continue;
                    }
                    ("#REF!".to_string(), end)
                }
            };
            edited.push_str(&text[copied..qualifier.range.start]);
            edited.push_str(&new);
            copied = end;
        }
        if copied == 0 {
            return None;
        }
        edited.push_str(&text[copied..]);
        (edited != text).then_some(edited)
    }

    /// The end of the reference whose first operand is at `at`: the operand, the
    /// second cell of a range on the same sheet, and a spill operator.
    /// `later` holds the qualifiers behind `at`.
    fn reference_end(&self, text: &str, at: usize, later: &[Qualifier<'_>]) -> usize {
        let mut end = operand_end(text, at);
        if text[end..].starts_with(':') {
            let mut second = end + 1;
            if let Some(next) = later.first().filter(|next| next.range.start == second) {
                if !matches!(self.change(next), Change::Invalidate) {
                    return end;
                }
                second = next.range.end;
            }
            let second_end = operand_end(text, second);
            if second_end > second && !text[second_end..].starts_with('(') {
                end = second_end;
            }
        }
        let is_spill = text[end..].starts_with('#')
            && !text[end + 1..].starts_with(|c: char| c.is_ascii_alphabetic());
        end + usize::from(is_spill)
    }

    /// Whether `name` is the sheet that this edit is about.
    pub(crate) fn concerns(&self, name: &str) -> bool {
        let (Self::Rename { old: subject, .. }
        | Self::Copy { old: subject, .. }
        | Self::Delete { name: subject, .. }) = self;
        sheet_names_equal(name, subject)
    }
}

/// The change to a 3-D reference from `first` to `last` when the sheet `name`
/// goes: as in Excel, a missing end moves to the next sheet in between.
fn without_sheet(name: &str, sheets: &[String], first: &str, last: &str) -> Change {
    let is_first = sheet_names_equal(first, name);
    let is_last = sheet_names_equal(last, name);
    if !is_first && !is_last {
        return Change::Keep;
    }
    let position = |wanted: &str| {
        let mut names = sheets.iter();
        names.position(|sheet| sheet_names_equal(sheet, wanted))
    };
    let (Some(from), Some(to)) = (position(first), position(last)) else {
        return Change::Invalidate;
    };
    if from == to {
        return Change::Invalidate;
    }
    let toward = |index: usize, other: usize| if index < other { index + 1 } else { index - 1 };
    let from_left = if is_first { toward(from, to) } else { from };
    let to_left = if is_last { toward(to, from) } else { to };
    let last = (from_left != to_left).then(|| sheets[to_left].as_str());
    Change::Name(qualifier_text(&sheets[from_left], last, false))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn renamed(text: &str, old: &str, new: &str) -> String {
        let edit = SheetNameEdit::Rename {
            old: old.into(),
            new: new.into(),
        };
        edit.apply(text).unwrap_or_else(|| text.to_string())
    }

    fn without_data(text: &str) -> String {
        let edit = SheetNameEdit::Delete {
            name: "Data".into(),
            sheets: ["First", "Data", "My Sheet", "Last"]
                .map(String::from)
                .into(),
        };
        edit.apply(text).unwrap_or_else(|| text.to_string())
    }

    #[test]
    fn a_rename_changes_every_reference_to_the_sheet() {
        for (text, expected) in [
            ("Data!A1*2", "Sales!A1*2"),
            (
                "SUM('data'!$A$1:$B$2,DATA!C:C)",
                "SUM(Sales!$A$1:$B$2,Sales!C:C)",
            ),
            ("Data!A1:Data!B2", "Sales!A1:Sales!B2"),
            ("A1:Data!B2", "A1:Sales!B2"),
            ("$A$1:Data!$B$2", "$A$1:Sales!$B$2"),
            ("Data!Rate+Data!#REF!", "Sales!Rate+Sales!#REF!"),
            ("SUM(Data:Last!A1)", "SUM(Sales:Last!A1)"),
            ("SUM(First:Data!A1)", "SUM(First:Sales!A1)"),
            ("SUM('My Sheet:Data'!A1)", "SUM('My Sheet:Sales'!A1)"),
            ("Table1[Amount]:Data!B1", "Table1[Amount]:Sales!B1"),
            ("\"a\"\"b\"&Data!A1", "\"a\"\"b\"&Sales!A1"),
        ] {
            assert_eq!(renamed(text, "Data", "Sales"), expected);
        }
    }

    #[test]
    fn a_rename_keeps_everything_else() {
        for text in [
            "Data2!A1+MyData!A1+'Data 2'!A1+Data.x!A1",
            "INDIRECT(\"Data!A1\")&\"x\"\"Data!A1\"",
            "[1]Data!A1+[Book.xlsx]Data!A1+'[Book.xlsx]Data'!A1",
            "[1]Data:Last!A1+'C:\\dir\\[Book.xlsx]Data'!A1",
            "'Data:\\Book.xlsx'!Rate",
            "Table1[Data!A1]+Table1[[#Data],[Data!x]]+Table1['[Data!A1]",
            "Data+Data(1)+Other!Data",
            "'Data!A1",
            "[Data",
        ] {
            assert_eq!(renamed(text, "Data", "Sales"), text);
        }
        // An error literal ends like a sheet name.
        assert_eq!(renamed("#REF!A1+#NULL!", "REF", "Sales"), "#REF!A1+#NULL!");
        assert_eq!(renamed("Q1:Q1!A1", "Q1", "Sales"), "Q1:Sales!A1");
    }

    #[test]
    fn new_names_are_quoted_when_the_grammar_needs_it() {
        for (new, expected) in [
            ("My Sheet", "'My Sheet'!A1"),
            ("O'Brien", "'O''Brien'!A1"),
            ("2024", "'2024'!A1"),
            ("AB12", "'AB12'!A1"),
            ("R1C1", "'R1C1'!A1"),
            ("rc", "'rc'!A1"),
            ("TRUE", "'TRUE'!A1"),
            ("A-B", "'A-B'!A1"),
            ("Q1.x_2", "Q1.x_2!A1"),
            ("Donn\u{e9}es", "Donn\u{e9}es!A1"),
        ] {
            assert_eq!(renamed("Data!A1", "Data", new), expected);
        }
        assert_eq!(renamed("'O''Brien'!A1", "o'brien", "Data"), "Data!A1");
        assert_eq!(
            renamed("SUM(Data:Last!A1)", "Data", "A B"),
            "SUM('A B:Last'!A1)"
        );
    }

    /// Excel stores the sheet behind a range operator in quotes. The word before
    /// the colon is then a defined name and no sheet.
    #[test]
    fn a_quoted_sheet_behind_a_colon_stands_alone() {
        for (new, expected) in [
            ("Sales", "SUM(Rate:'Sales'!B3)"),
            ("New Name", "SUM(Rate:'New Name'!B3)"),
            ("O'Brien", "SUM(Rate:'O''Brien'!B3)"),
        ] {
            assert_eq!(renamed("SUM(Rate:'Data'!B3)", "Data", new), expected);
        }
        for (text, expected) in [
            ("A1:'Data'!B3", "A1:'Sales'!B3"),
            ("Data!A1:'Data'!B3", "Sales!A1:'Sales'!B3"),
            ("F(Data!A1):'Data'!B3", "F(Sales!A1):'Sales'!B3"),
            ("'Data':'Data'!A1", "'Data':'Sales'!A1"),
            // These name the sheets of a 3-D reference.
            ("Rate:Data!A1", "Rate:Sales!A1"),
            ("'Rate':Data!A1", "Rate:Sales!A1"),
            ("'Rate:Data'!A1", "Rate:Sales!A1"),
        ] {
            assert_eq!(renamed(text, "Data", "Sales"), expected);
        }
        // Rate is a defined name and a sheet.
        for (text, expected) in [
            ("Rate:'Data'!B3+Rate!A1", "Rate:'Data'!B3+Speed!A1"),
            ("Rate:Data!B3", "Speed:Data!B3"),
            ("'Rate:Data'!B3", "Speed:Data!B3"),
        ] {
            assert_eq!(renamed(text, "Rate", "Speed"), expected);
        }
    }

    #[test]
    fn a_deletion_replaces_whole_references() {
        for (text, expected) in [
            ("Data!A1*2", "#REF!*2"),
            (
                "SUM(Data!$A$1:$B$2,Data!C:C,'Data'!3:4)",
                "SUM(#REF!,#REF!,#REF!)",
            ),
            ("Data!A1:Data!B2+1", "#REF!+1"),
            ("Data!A1:Last!B2", "#REF!:Last!B2"),
            ("Last!A1:Data!B2", "Last!A1:#REF!"),
            ("Rate:'Data'!B2", "Rate:#REF!"),
            ("Data!A1:'Data'!B2", "#REF!"),
            ("Data!A1:'Last'!B2", "#REF!:'Last'!B2"),
            ("Data!A1:INDEX(B:B,2)", "#REF!:INDEX(B:B,2)"),
            ("SUM(Data!A1#)", "SUM(#REF!)"),
            ("Data!#REF!+Data!Rate", "#REF!+#REF!"),
            ("SUM(Data!Table1[[#All],[x]])", "SUM(#REF!)"),
            ("Data!A1 Data!B1", "#REF! #REF!"),
            ("Data!", "#REF!"),
            ("Data!Macro(1)+Data!A1", "Data!Macro(1)+#REF!"),
            (
                "\"Data!A1\"&[1]Data!A1&Data2!A1",
                "\"Data!A1\"&[1]Data!A1&Data2!A1",
            ),
        ] {
            assert_eq!(without_data(text), expected);
        }
    }

    #[test]
    fn a_deletion_moves_the_ends_of_sheet_ranges() {
        for (text, expected) in [
            ("SUM(Data:Last!A1)", "SUM('My Sheet:Last'!A1)"),
            ("SUM(Last:Data!A1)", "SUM('Last:My Sheet'!A1)"),
            ("SUM(First:Data!A1)", "SUM(First!A1)"),
            ("SUM(First:Last!A1)", "SUM(First:Last!A1)"),
            ("SUM('Data:Data'!A1:B2)", "SUM(#REF!)"),
            ("SUM(Data:Gone!A1)", "SUM(#REF!)"),
        ] {
            assert_eq!(without_data(text), expected);
        }
    }

    #[test]
    fn a_copy_takes_only_the_references_to_its_original() {
        let edit = SheetNameEdit::Copy {
            old: "Data".into(),
            new: "Data (2)".into(),
        };
        let text = "SUM(data!$A:$A,Data:Last!A1,Last!A1,Rate:'Data'!A1)";
        let expected = "SUM('Data (2)'!$A:$A,Data:Last!A1,Last!A1,Rate:'Data (2)'!A1)";
        assert_eq!(edit.apply(text).unwrap(), expected);
        assert_eq!(edit.apply("Last!A1"), None);
    }

    /// Text that forms no reference must not be scanned again from every
    /// character.
    #[test]
    fn the_scan_is_linear() {
        let seconds = |text: &str| {
            let start = std::time::Instant::now();
            assert_eq!(renamed(text, "Data", "Sales"), text);
            start.elapsed().as_secs_f64()
        };
        for unit in ["[", "[]", "[[", "a:", "'a':", "''", "\"", "#", "'[", "A1:"] {
            let text = unit.repeat(400_000 / unit.len());
            assert!(seconds(&text) < 2.0, "{unit}");
        }
    }
}
