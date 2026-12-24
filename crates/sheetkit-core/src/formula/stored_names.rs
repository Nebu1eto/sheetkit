//! Names that a formula has in a file. Excel stores a function that is newer
//! than Excel 2007 with a prefix, such as `_xlfn.IFS`, and shows `#NAME?` for
//! the plain name. It stores the operators `@` and `#` as calls of such functions,
//! and refuses a file with a plain `#`.
//!
//! [`stored_formula`] gives the text of a caller that form when it is written
//! to a workbook. Formulas that come from a file are not changed.

use std::collections::HashMap;

use super::functions::resolve_function;
use crate::utils::cell_ref::column_name_to_number;

/// Functions that Excel stores with a prefix, in byte order.
///
/// Taken from the function table of Excel 16.118 and measured there one by
/// one: Excel rejects the plain name in a file and keeps the prefixed one.
/// COPILOT, ENCODEURL, FILTERXML and WEBSERVICE are not available in the
/// measured version and have their documented prefix. NETWORKDAYS.INTL,
/// WORKDAY.INTL, ISO.CEILING and ECMA.CEILING are as new but have no prefix. PY
/// is missing because Excel refuses a prefixed PY without its Python part.
#[rustfmt::skip]
const PREFIXED_FUNCTIONS: [&str; 167] = [
    "ACOT", "ACOTH", "AGGREGATE", "ANCHORARRAY", "ARABIC", "ARRAYTOTEXT",
    "BASE", "BETA.DIST", "BETA.INV", "BINOM.DIST", "BINOM.DIST.RANGE",
    "BINOM.INV", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR", "BYCOL",
    "BYROW", "CEILING.MATH", "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT",
    "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST", "CHOOSECOLS", "CHOOSEROWS",
    "COMBINA", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T", "COPILOT", "COT",
    "COTH", "COVARIANCE.P", "COVARIANCE.S", "CSC", "CSCH", "DAYS", "DECIMAL",
    "DETECTLANGUAGE", "DROP", "ENCODEURL", "ERF.PRECISE", "ERFC.PRECISE",
    "EXPAND", "EXPON.DIST", "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT",
    "F.TEST", "FIELDVALUE", "FILTER", "FILTERXML", "FLOOR.MATH",
    "FLOOR.PRECISE", "FORECAST.ETS", "FORECAST.ETS.CONFINT",
    "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "FORECAST.LINEAR",
    "FORMULATEXT", "GAMMA", "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE",
    "GAUSS", "GROUPBY", "HSTACK", "HYPGEOM.DIST", "IFNA", "IFS", "IMAGE",
    "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH", "IMSINH", "IMTAN",
    "ISFORMULA", "ISOMITTED", "ISOWEEKNUM", "LAMBDA", "LET", "LOGNORM.DIST",
    "LOGNORM.INV", "MAKEARRAY", "MAP", "MAXIFS", "MINIFS", "MODE.MULT",
    "MODE.SNGL", "MUNIT", "NEGBINOM.DIST", "NORM.DIST", "NORM.INV",
    "NORM.S.DIST", "NORM.S.INV", "NUMBERVALUE", "PDURATION", "PERCENTILE.EXC",
    "PERCENTILE.INC", "PERCENTOF", "PERCENTRANK.EXC", "PERCENTRANK.INC",
    "PERMUTATIONA", "PHI", "PIVOTBY", "POISSON.DIST", "QUARTILE.EXC",
    "QUARTILE.INC", "RANDARRAY", "RANK.AVG", "RANK.EQ", "REDUCE",
    "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST", "RRI", "SCAN", "SEC", "SECH",
    "SEQUENCE", "SHEET", "SHEETS", "SINGLE", "SKEW.P", "SORT", "SORTBY",
    "STDEV.P", "STDEV.S", "STOCKHISTORY", "SWITCH", "T.DIST", "T.DIST.2T",
    "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "TAKE", "TEXTAFTER",
    "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL", "TOROW", "TRANSLATE",
    "TRIMRANGE", "UNICHAR", "UNICODE", "UNIQUE", "VALUETOTEXT", "VAR.P",
    "VAR.S", "VSTACK", "WEBSERVICE", "WEIBULL.DIST", "WRAPCOLS", "WRAPROWS",
    "XLOOKUP", "XMATCH", "XOR", "Z.TEST",
];

/// Functions of Excel without a prefix that SheetKit does not calculate.
const OTHER_FUNCTIONS: [&str; 28] = [
    "ASC",
    "CALL",
    "CUBEKPIMEMBER",
    "CUBEMEMBER",
    "CUBEMEMBERPROPERTY",
    "CUBERANKEDMEMBER",
    "CUBESET",
    "CUBESETCOUNT",
    "CUBEVALUE",
    "DBCS",
    "DOLLAR",
    "EUROCONVERT",
    "FINDB",
    "GETPIVOTDATA",
    "INFO",
    "JIS",
    "LEFTB",
    "LENB",
    "MIDB",
    "PHONETIC",
    "PY",
    "REGISTER.ID",
    "REPLACEB",
    "RIGHTB",
    "RTD",
    "SEARCHB",
    "USDOLLAR",
    "YEN",
];

/// Longest name in [`PREFIXED_FUNCTIONS`].
const MAX_NAME_LEN: usize = 24;

/// Bits of [`name_hash`] that a function of [`PREFIXED_FUNCTIONS`] has. Most
/// other names miss it, which keeps ordinary formulas cheap to check.
const NAME_FILTER: [u64; 32] = {
    let mut filter = [0; 32];
    let mut index = 0;
    while index < PREFIXED_FUNCTIONS.len() {
        let hash = name_hash(PREFIXED_FUNCTIONS[index].as_bytes());
        filter[hash / 64] |= 1 << (hash % 64);
        index += 1;
    }
    filter
};

/// A number below 2,048 from the length and three characters of a name with at
/// least two bytes. Letter case does not matter. With these factors, no common
/// older function shares its number with a newer one.
const fn name_hash(name: &[u8]) -> usize {
    /// Clears the bit that tells lower-case letters from upper-case ones.
    const fn fold(byte: u8) -> usize {
        (byte & 0xdf) as usize
    }
    let ends = fold(name[0]) * 547 + fold(name[name.len() - 1]) * 1473;
    (ends + fold(name[1]) * 1651 + name.len() * 341) % 2048
}

/// The prefix that a function has in a file, or `None` if Excel stores the
/// name as it is. Any letter case is accepted.
#[inline]
pub(crate) fn function_prefix(name: &str) -> Option<&'static str> {
    if !(2..=MAX_NAME_LEN).contains(&name.len()) {
        return None;
    }
    let hash = name_hash(name.as_bytes());
    if NAME_FILTER[hash / 64] >> (hash % 64) & 1 == 0 {
        return None;
    }
    find_prefix(name)
}

/// [`function_prefix`] by a search in the list.
#[inline(never)]
fn find_prefix(name: &str) -> Option<&'static str> {
    let mut buffer = [0; MAX_NAME_LEN];
    let upper = buffer.get_mut(..name.len())?;
    upper.copy_from_slice(name.as_bytes());
    upper.make_ascii_uppercase();
    PREFIXED_FUNCTIONS
        .binary_search_by(|function| function.as_bytes().cmp(upper))
        .ok()?;
    Some(match &*upper {
        b"FILTER" | b"SORT" => "_xlfn._xlws.",
        _ => "_xlfn.",
    })
}

/// The text that a file holds for the formula `formula` of a caller, or `None`
/// if that is `formula` itself.
///
/// Newer functions get their prefix, and so do the parameters of LET and
/// LAMBDA (`_xlpm.x`), without which Excel refuses the file, and functions
/// passed by name (`_xleta.SUM`). Strings, sheet names, defined names,
/// structured references and names with a prefix stay as they are.
///
/// The white space between the name of a function and its parenthesis goes, as in
/// `SUM (A1:A2)`: Excel removes it when such a formula is typed, but in a file it
/// reads `SUM` there as a name whose cells the parentheses intersect, and may refuse
/// the whole file. It also goes after a parameter that LET gives a LAMBDA, and after
/// any other name when what the parentheses hold cannot be a reference, as in `f (1)`.
/// Between references it stays: `A1:B2 (B1:C3)`, `Prices (A1:A9)`.
///
/// `@x` becomes `_xlfn.SINGLE(x)`, where `x` goes on over `:` and the space between
/// references, and `x#` becomes `_xlfn.ANCHORARRAY(x)`, where `x` can be a range such
/// as `A1:C1`, but only the second part of `Sheet1!A1:Sheet1!C1`. `Sales[@Qty]` becomes
/// `Sales[[#This Row],[Qty]]`: Excel puts `#REF!` in the place of the short form.
#[inline]
pub(crate) fn stored_formula(formula: &str) -> Option<String> {
    may_change(formula).then(|| rewrite(formula, None))?
}

/// [`stored_formula`] of a formula in a cell of the table `table`, whose name goes
/// before the references without one, such as `[@Qty]`.
pub(crate) fn with_table_name(formula: &str, table: &str) -> Option<String> {
    rewrite(formula, Some(table))
}

/// Whether `formula` seems to have a structured reference without the name of a table.
pub(crate) fn has_nameless_reference(formula: &str) -> bool {
    if !formula.contains('[') {
        return false;
    }
    let mut position = 0;
    while let Some(found) = formula[position..].find(['[', '"', '\'']) {
        let (before, rest) = formula.split_at(position + found);
        let len = match quoted_len(rest) {
            Some(len) => len,
            None => {
                let len = bracketed_len(rest);
                if !before.ends_with(is_word_char) && !is_workbook(&rest[len..]) {
                    return true;
                }
                len
            }
        };
        position = before.len() + len;
    }
    false
}

/// Length of the text or the name of a sheet in quotes that `text` starts with, or
/// `None` if it starts with something else. A doubled quote inside reads as the start
/// of another text.
fn quoted_len(text: &str) -> Option<usize> {
    let quote = text.chars().next().filter(|ch| matches!(ch, '"' | '\''))?;
    let end = text[1..].find(quote);
    Some(end.map_or(text.len(), |end| end + 2))
}

/// Whether brackets before `after` hold a workbook, as in `[1]Sheet1!A1` or, for a
/// deleted sheet, `[1]#REF!A1`.
fn is_workbook(after: &str) -> bool {
    after.starts_with(|ch| is_word_char(ch) || ch == '!') || after.starts_with("#REF!")
}

/// Whether a byte can be a part of a function name.
const IS_NAME_BYTE: [bool; 256] = {
    let mut table = [false; 256];
    let mut byte = 0;
    while byte < 256 {
        let ch = byte as u8;
        table[byte] = ch.is_ascii_alphanumeric() || ch == b'_' || ch == b'.';
        byte += 1;
    }
    table
};

/// Whether the name of a newer function comes before a parenthesis in `formula`, or
/// white space after a name, or `@` or `#` where it can be an operator, be it in the
/// formula or in a string. Every formula of a caller goes through here, so this looks
/// for the three characters in eight bytes at a time.
fn may_change(formula: &str) -> bool {
    const ONES: u64 = u64::MAX / 0xff;
    /// The high bit of each byte of `word` that is `byte`. A byte after one can have
    /// it by mistake.
    const fn find(word: u64, byte: u8) -> u64 {
        let other = word ^ (ONES * byte as u64);
        other.wrapping_sub(ONES) & !other & (ONES << 7)
    }
    const fn find_any(word: u64) -> u64 {
        find(word, b'(') | find(word, b'@') | find(word, b'#')
    }

    let bytes = formula.as_bytes();
    let has_name_before = |end: usize| {
        let mut start = end;
        while start > 0 && IS_NAME_BYTE[usize::from(bytes[start - 1])] {
            start -= 1;
        }
        function_prefix(&formula[start..end]).is_some()
    };
    let changes_at = |index: usize| {
        let before = match index {
            0 => b' ',
            _ => bytes[index - 1],
        };
        match bytes[index] {
            b'(' if !is_space_char(char::from(before)) => has_name_before(index),
            b'(' => {
                let rest = bytes[..index].trim_ascii_end();
                let last = rest.last();
                last.is_some_and(|last| IS_NAME_BYTE[usize::from(*last)] || !last.is_ascii())
            }
            // Not in a number format.
            b'@' => before != b'"',
            b'#' => {
                IS_NAME_BYTE[usize::from(before)]
                    || !before.is_ascii()
                    || matches!(before, b')' | b']' | b'?' | b'\\')
            }
            _ => false,
        }
    };
    let changes_in = |mut found: u64, start: usize| {
        while found != 0 {
            if changes_at(start + found.trailing_zeros() as usize / 8) {
                return true;
            }
            found &= found - 1;
        }
        false
    };
    let (words, rest) = bytes.as_chunks::<8>();
    for (index, word) in words.iter().enumerate() {
        if changes_in(find_any(u64::from_le_bytes(*word)), index * 8) {
            return true;
        }
    }
    if rest.is_empty() {
        return false;
    }
    if let Some(word) = bytes.last_chunk::<8>() {
        // The bytes that the last word of the loop did not have.
        let is_new = u64::MAX << (64 - 8 * rest.len());
        let found = find_any(u64::from_le_bytes(*word)) & is_new;
        return changes_in(found, bytes.len() - 8);
    }
    (0..bytes.len()).any(changes_at)
}

/// [`stored_formula`] of a formula that [`may_change`].
#[inline(never)]
fn rewrite(formula: &str, table: Option<&str>) -> Option<String> {
    let stored = Writer::new(formula, table, true).write();
    // An operator of a broken formula stays as it is.
    let stored = stored.or_else(|| Writer::new(formula, table, false).write())?;
    (stored != formula).then_some(stored)
}

/// What the arguments between two parentheses belong to.
#[derive(Clone, Copy)]
enum Call {
    Let,
    Lambda,
    /// Takes a function as the argument with this index.
    TakesFunction(usize),
    /// Takes a function as the last argument.
    Map,
    Other,
}

impl Call {
    /// The call of the function `name`, in any letter case and with or without
    /// a prefix.
    fn of(name: &str) -> Self {
        let name = name.to_ascii_uppercase();
        match name.strip_prefix("_XLFN.").unwrap_or(&name) {
            "LET" => Call::Let,
            "LAMBDA" => Call::Lambda,
            "BYCOL" | "BYROW" => Call::TakesFunction(1),
            "GROUPBY" | "MAKEARRAY" | "REDUCE" | "SCAN" => Call::TakesFunction(2),
            "PIVOTBY" => Call::TakesFunction(3),
            "MAP" => Call::Map,
            _ => Call::Other,
        }
    }
}

/// An open parenthesis or brace.
struct Frame<'f> {
    call: Call,
    /// Index of the current argument.
    argument: usize,
    /// Whether only white space of the current argument was read.
    at_start: bool,
    /// The name whose value LET reads now. It is in scope after the value.
    pending: Option<&'f str>,
    /// Whether that value begins with a call of LAMBDA.
    is_lambda: bool,
    /// Number of parameters in scope outside of the parentheses.
    outer_parameters: usize,
    /// Where the operand starts that the parentheses and the name before them are.
    start: usize,
    /// The values of [`Writer::singles`] and [`Writer::signed_singles`] outside of the
    /// parentheses.
    outer_singles: (usize, usize),
}

/// What a word is as a corner of a range such as `A1:C1`, `A:C`, or `1:3`.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Corner {
    Cell,
    Column,
    Row,
}

impl Corner {
    fn of(word: &str) -> Option<Self> {
        let word = word.strip_prefix('$').unwrap_or(word);
        let letters = word.bytes().take_while(u8::is_ascii_alphabetic).count();
        let (column, row) = word.split_at(letters);
        let digits = match column.is_empty() {
            true => row,
            false => row.strip_prefix('$').unwrap_or(row),
        };
        let is_row = !digits.is_empty() && digits.bytes().all(|byte| byte.is_ascii_digit());
        match (letters, row.is_empty(), is_row) {
            (1..=3, true, _) if column_name_to_number(column).is_ok() => Some(Corner::Column),
            (1..=3, _, true) => Some(Corner::Cell),
            (0, _, true) => Some(Corner::Row),
            _ => None,
        }
    }
}

/// The text before the next operator that can be the operand of `#`.
#[derive(Clone, Copy)]
struct Operand {
    /// Its first byte in [`Writer::stored`].
    start: usize,
    corner: Option<Corner>,
    /// Whether it is one word, which can be the first sheet of `Jan:Mar!A1`.
    is_word: bool,
    /// Whether it can be a reference: not a text, a number, or an array.
    is_reference: bool,
    /// Whether it ends with a `#`, which no second one can follow.
    is_spill: bool,
}

struct Writer<'f> {
    formula: &'f str,
    /// The table of references without a name.
    table: Option<&'f str>,
    /// Start of the text that is not written yet.
    position: usize,
    stored: String,
    frames: Vec<Frame<'f>>,
    /// Lower-case names of the parameters in scope, innermost last.
    parameters: Vec<String>,
    /// For each of these names, the innermost last, whether LET gives it a LAMBDA.
    in_scope: HashMap<String, Vec<bool>>,
    /// Whether `@` and `#` are written as functions.
    has_operators: bool,
    /// The operand that was read last, unless an operator or a separator follows it.
    operand: Option<Operand>,
    /// The operand before a colon whose second one comes next.
    range: Option<Operand>,
    /// Number of `@` between the innermost parentheses whose operand is not complete.
    singles: usize,
    /// How many of them come before a sign, which a `%` binds tighter than.
    signed_singles: usize,
    /// Where the name for a `#` goes in `stored`.
    spills: Vec<usize>,
    /// Whether an operator has no operand.
    is_broken: bool,
    /// Whether an operator was written as a function.
    writes_operator: bool,
}

impl<'f> Writer<'f> {
    fn new(formula: &'f str, table: Option<&'f str>, has_operators: bool) -> Self {
        Writer {
            formula,
            table,
            position: 0,
            stored: String::with_capacity(formula.len() + 32),
            frames: Vec::new(),
            parameters: Vec::new(),
            in_scope: HashMap::new(),
            has_operators,
            operand: None,
            range: None,
            singles: 0,
            signed_singles: 0,
            spills: Vec::new(),
            is_broken: false,
            writes_operator: false,
        }
    }

    /// The text for the file, or `None` if an operator was written that is not where
    /// one can be.
    fn write(mut self) -> Option<String> {
        while let Some(ch) = self.rest().chars().next() {
            if ch.is_whitespace() {
                self.space();
                continue;
            }
            let frame = self.frames.last_mut();
            let at_start = frame.is_some_and(|frame| std::mem::replace(&mut frame.at_start, false));
            match ch {
                '"' | '\'' => {
                    let start = self.operand_start();
                    self.copy(quoted_len(self.rest()).unwrap_or(1));
                    self.end_operand(start, false);
                }
                '[' if at_start && self.optional_parameter() => {}
                '[' => self.brackets(),
                '@' if self.has_operators && self.operand.is_none() => {
                    self.stored.push_str("_xlfn.SINGLE(");
                    self.position += 1;
                    self.singles += 1;
                    self.writes_operator = true;
                    self.range = None;
                }
                '#' => self.hash(),
                '(' | '{' => {
                    let start = self.operand_start();
                    self.open(Call::Other, start);
                }
                ')' | '}' => self.close(ch == ')'),
                ',' => {
                    self.end_expression();
                    self.next_argument();
                }
                ':' => {
                    self.range = self.operand.take();
                    self.copy(1);
                }
                // A sign belongs to the operand of the `@` before it.
                '+' | '-' if self.operand.is_none() => {
                    self.signed_singles = self.singles;
                    self.copy(1);
                }
                '%' => self.percent(),
                '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | ';' => {
                    self.end_expression();
                    self.copy(1);
                }
                _ if is_word_char(ch) => self.word(at_start),
                _ => self.copy(ch.len_utf8()),
            }
        }
        self.end_expression();
        if self.writes_operator && (self.is_broken || !self.frames.is_empty()) {
            return None;
        }
        if self.spills.is_empty() {
            return Some(self.stored);
        }
        const FUNCTION: &str = "_xlfn.ANCHORARRAY(";
        self.spills.sort_unstable();
        let len = self.stored.len() + self.spills.len() * FUNCTION.len();
        let mut stored = String::with_capacity(len);
        let mut written = 0;
        for start in self.spills {
            stored.push_str(&self.stored[written..start]);
            stored.push_str(FUNCTION);
            written = start;
        }
        stored.push_str(&self.stored[written..]);
        Some(stored)
    }

    /// Writes the space before the next character, which between two references is an
    /// operator.
    fn space(&mut self) {
        let after = self.rest().trim_start();
        let len = self.rest().len() - after.len();
        self.range = None;
        match after.chars().next() {
            Some(':' | '%') => {}
            Some('#') if error_len(after) == 1 => {}
            Some('#' | '\'' | '"' | '(' | '{' | '[' | '@') => self.operand = None,
            Some(ch) if is_word_char(ch) => self.operand = None,
            _ if self.operand.is_some() => self.end_expression(),
            _ => {}
        }
        self.copy(len);
    }

    /// Writes a structured reference after the name of its table, if it has one, or the
    /// name of a workbook.
    fn brackets(&mut self) {
        let has_name = self.operand.is_some();
        let start = self.operand_start();
        let (text, after) = self.rest().split_at(bracketed_len(self.rest()));
        let table = match self.table {
            _ if has_name => Some(""),
            table => table.filter(|_| !is_workbook(after)),
        };
        match table {
            Some(table) => {
                self.stored.push_str(table);
                self.push_columns(text);
                self.position += text.len();
            }
            None => self.copy(text.len()),
        }
        self.end_operand(start, true);
    }

    /// Writes the brackets `text` with `[#This Row]` in the place of `@`.
    fn push_columns(&mut self, text: &str) {
        let inner = text
            .strip_prefix('[')
            .and_then(|text| text.strip_suffix(']'));
        let inner = inner.and_then(|inner| {
            let (space, columns) = inner.split_once('@')?;
            space.trim().is_empty().then_some((space, columns))
        });
        let Some((before, columns)) = inner else {
            return self.stored.push_str(text);
        };
        let name = columns.trim_end();
        let after = &columns[name.len()..];
        let (first, last) = match name.trim_start() {
            "" => ("#This Row", ""),
            name if name.starts_with('[') => ("[#This Row],", ""),
            _ => ("[#This Row],[", "]"),
        };
        for part in ["[", before, first, name, last, after, "]"] {
            self.stored.push_str(part);
        }
    }

    /// Writes a `#`: the operator after a reference, or the start of an error value.
    fn hash(&mut self) {
        // `[1]#REF!A1` is on a deleted sheet of another workbook.
        let is_on_sheet = self.formula[..self.position].ends_with('!')
            || self.formula[..self.position].ends_with(']') && self.rest().starts_with("#REF!");
        match &mut self.operand {
            Some(operand) if self.has_operators && operand.is_reference && !is_on_sheet => {
                self.is_broken |= operand.is_spill;
                operand.is_spill = true;
                operand.corner = None;
                operand.is_word = false;
                self.spills.push(operand.start);
                self.stored.push(')');
                self.position += 1;
                self.writes_operator = true;
            }
            _ => {
                let start = self.operand_start();
                self.copy(error_len(self.rest()));
                self.end_operand(start, true);
            }
        }
    }

    /// Where the operand starts that the next text begins or goes on with.
    fn operand_start(&mut self) -> usize {
        self.range = None;
        self.operand
            .map_or(self.stored.len(), |operand| operand.start)
    }

    fn end_operand(&mut self, start: usize, is_reference: bool) {
        self.operand = Some(Operand {
            start,
            corner: None,
            is_word: false,
            is_reference,
            is_spill: false,
        });
    }

    /// Ends the operand of every open `@` where an operator or a separator comes that
    /// is not one between references.
    fn end_expression(&mut self) {
        self.range = None;
        self.end_singles(0);
        self.operand = None;
        self.signed_singles = 0;
    }

    /// Writes a `%`, which ends the operand of the `@` after the last sign.
    fn percent(&mut self) {
        self.end_singles(self.signed_singles);
        self.copy(1);
        if let Some(operand) = &mut self.operand {
            operand.is_reference = false;
            operand.corner = None;
            operand.is_word = false;
        }
    }

    /// Ends the operands of the open `@` but for the first `kept` ones.
    fn end_singles(&mut self, kept: usize) {
        self.is_broken |= self.singles > kept && self.operand.is_none();
        for _ in kept..self.singles {
            self.stored.push(')');
        }
        self.singles = self.singles.min(kept);
    }

    fn rest(&self) -> &'f str {
        &self.formula[self.position..]
    }

    /// Writes the next `len` bytes as they are.
    fn copy(&mut self, len: usize) {
        self.stored.push_str(&self.rest()[..len]);
        self.position += len;
    }

    /// Writes an opening parenthesis or brace of the operand that begins at `start`.
    fn open(&mut self, call: Call, start: usize) {
        self.copy(1);
        self.operand = None;
        self.frames.push(Frame {
            call,
            argument: 0,
            at_start: true,
            pending: None,
            is_lambda: false,
            outer_parameters: self.parameters.len(),
            start,
            outer_singles: (
                std::mem::take(&mut self.singles),
                std::mem::take(&mut self.signed_singles),
            ),
        });
    }

    /// Writes a closing parenthesis or brace. `is_reference` tells whether a `#` can
    /// follow.
    fn close(&mut self, is_reference: bool) {
        self.end_expression();
        self.copy(1);
        let Some(frame) = self.frames.pop() else {
            self.is_broken = true;
            return;
        };
        (self.singles, self.signed_singles) = frame.outer_singles;
        self.end_operand(frame.start, is_reference);
        for parameter in self.parameters.drain(frame.outer_parameters..) {
            if let Some(scopes) = self.in_scope.get_mut(&parameter) {
                scopes.pop();
            }
        }
    }

    fn next_argument(&mut self) {
        self.copy(1);
        if let Some(frame) = self.frames.last_mut() {
            frame.argument += 1;
            frame.at_start = true;
            // The names of LET alternate with their values.
            if frame.argument % 2 == 0 {
                if let Some(name) = frame.pending.take() {
                    let is_lambda = std::mem::take(&mut frame.is_lambda);
                    self.declare(name, is_lambda);
                }
            }
        }
    }

    fn declare(&mut self, name: &str, is_lambda: bool) {
        let name = name.to_lowercase();
        let scopes = self.in_scope.entry(name.clone()).or_default();
        scopes.push(is_lambda);
        self.parameters.push(name);
    }

    /// Writes an optional parameter of LAMBDA, `[x]`, if the text starts with
    /// one.
    fn optional_parameter(&mut self) -> bool {
        let is_lambda =
            matches!(self.frames.last(), Some(frame) if matches!(frame.call, Call::Lambda));
        let Some((name, after)) = self.rest()[1..].split_once(']') else {
            return false;
        };
        let name = name.trim();
        if !is_lambda || !is_parameter_name(name) || !after.trim_start().starts_with(',') {
            return false;
        }
        self.stored.push_str("_xlop.");
        self.stored.push_str(name);
        self.position = self.formula.len() - after.len();
        self.declare(name, false);
        true
    }

    /// Writes a name, a cell reference or a number. `at_start` tells whether it
    /// is the first text of its argument.
    fn word(&mut self, at_start: bool) {
        let rest = self.rest();
        let len = rest.find(|ch| !is_word_char(ch)).unwrap_or(rest.len());
        let (word, after) = rest.split_at(len);
        let next = after.chars().next();
        let mut corner = Corner::of(word).filter(|_| !matches!(next, Some('!' | '[' | '(')));
        // Part of a reference to another sheet, or the name of a table.
        let is_qualified = self.formula[..self.position].ends_with('!');
        let is_qualified = is_qualified || after.starts_with(['!', '[']);
        let arguments = after.trim_start_matches(is_space_char);
        let is_call = arguments.starts_with('(')
            && !is_qualified
            && (after.starts_with('(') || self.calls_after_space(word, corner, arguments));
        if is_call {
            corner = None;
        }
        let is_parameter = !is_qualified && self.is_parameter(word);
        let is_column =
            is_parameter && corner == Some(Corner::Column) && self.is_column(word, after);
        if is_parameter && !is_column {
            corner = None;
        }
        let is_number = word.starts_with(|ch: char| ch.is_ascii_digit());
        let mut is_word = self.operand.is_none();
        let range = self.range.take().filter(|first| match next {
            Some('!') => first.is_word && !matches!(first.corner, Some(Corner::Cell | Corner::Row)),
            _ => corner.is_some() && corner == first.corner,
        });
        let start = match range {
            Some(first) => {
                (corner, is_word) = (None, false);
                first.start
            }
            None => self.operand_start(),
        };
        self.operand = Some(Operand {
            start,
            corner,
            is_word,
            is_reference: range.is_some() || !is_number,
            is_spill: false,
        });
        if is_qualified {
            return self.copy(len);
        }
        if is_call {
            // Excel calls its own function, also when a parameter has the name.
            let call = if is_parameter && !is_own_function(word) {
                self.stored.push_str("_xlpm.");
                Call::Other
            } else {
                self.stored
                    .push_str(function_prefix(word).unwrap_or_default());
                Call::of(word)
            };
            self.copy(len);
            self.position += after.len() - arguments.len();
            if let (true, Call::Lambda, Some(frame)) = (at_start, call, self.frames.last_mut()) {
                frame.is_lambda = frame.pending.is_some();
            }
            return self.open(call, start);
        }
        let next = after.trim_start().chars().next();
        let is_declaration =
            at_start && next == Some(',') && is_parameter_name(word) && self.is_declaration(word);
        if is_declaration || is_parameter && !is_column {
            self.stored.push_str("_xlpm.");
        } else if at_start && self.expects_function(next) && is_function(word) {
            self.stored.push_str("_xleta.");
        }
        self.copy(len);
    }

    fn is_parameter(&self, word: &str) -> bool {
        self.parameter(word).is_some()
    }

    /// Whether the parameter `word` before `after` is a column here, as in `A:A`, `A:C`
    /// or `Sheet1!A:A`. Between two parameters, as in `x:y`, a colon joins their cells.
    fn is_column(&self, word: &str, after: &str) -> bool {
        if let Some(first) = self.range {
            return first.corner == Some(Corner::Column);
        }
        let Some(after) = after.strip_prefix(':') else {
            return false;
        };
        let len = after.find(|ch| !is_word_char(ch)).unwrap_or(after.len());
        let (last, after) = after.split_at(len);
        Corner::of(last) == Some(Corner::Column)
            && !after.starts_with(['!', '[', '('])
            && (last.eq_ignore_ascii_case(word) || !self.is_parameter(last))
    }

    /// Whether LET gives the parameter `word` a LAMBDA, or `None` if there is no such
    /// parameter.
    fn parameter(&self, word: &str) -> Option<bool> {
        if self.parameters.is_empty() {
            return None;
        }
        self.in_scope.get(&word.to_lowercase())?.last().copied()
    }

    /// Whether `word`, which would be `corner` in a range, is what the parentheses
    /// `arguments` behind it and a space call, and not a reference that they intersect.
    fn calls_after_space(&self, word: &str, corner: Option<Corner>, arguments: &str) -> bool {
        let is_name = word.starts_with(|ch: char| ch.is_alphabetic() || matches!(ch, '_' | '\\'));
        // The end of `A:N (A1:C3)`.
        let range = self.range.and_then(|first| first.corner);
        if !is_name || (range.is_some() && range == corner) {
            return false;
        }
        let is_cell = corner == Some(Corner::Cell);
        if is_own_function(word) {
            // Only LOG10 is a cell too.
            return !is_cell || !may_hold_reference(arguments);
        }
        match self.parameter(word) {
            Some(is_lambda) => is_lambda || !may_hold_reference(arguments),
            None => !is_cell && !may_hold_reference(arguments),
        }
    }

    /// Whether the current argument, which is just `name`, declares a parameter
    /// of LET or LAMBDA. If so, puts it in scope.
    fn is_declaration(&mut self, name: &'f str) -> bool {
        match self.frames.last_mut() {
            Some(frame) if matches!(frame.call, Call::Let) && frame.argument % 2 == 0 => {
                frame.pending = Some(name);
                frame.is_lambda = false;
                true
            }
            Some(frame) if matches!(frame.call, Call::Lambda) => {
                self.declare(name, false);
                true
            }
            _ => false,
        }
    }

    /// Whether the current argument must be a function. `next` follows its first
    /// word.
    fn expects_function(&self, next: Option<char>) -> bool {
        self.frames.last().is_some_and(|frame| match frame.call {
            Call::TakesFunction(argument) => {
                frame.argument == argument && matches!(next, Some(',' | ')'))
            }
            Call::Map => frame.argument > 0 && next == Some(')'),
            _ => false,
        })
    }
}

/// Whether `ch` belongs to a name, a cell reference or a number.
fn is_word_char(ch: char) -> bool {
    ch.is_alphanumeric() || matches!(ch, '_' | '.' | '$' | '\\' | '?')
}

/// Whether `ch` is white space between the parts of a formula, as the parser reads them.
fn is_space_char(ch: char) -> bool {
    matches!(ch, ' ' | '\t' | '\r' | '\n')
}

/// Whether the parentheses at the start of `text` may hold a reference, told by what
/// comes first in them.
fn may_hold_reference(text: &str) -> bool {
    let inner = text[1..].trim_start_matches(is_space_char);
    let after_digits = inner.trim_start_matches(|ch: char| ch.is_ascii_digit());
    if after_digits.len() < inner.len() {
        return after_digits.starts_with(':');
    }
    !inner.is_empty() && !inner.starts_with([')', '"', '{', '-', '+', '.', ','])
}

/// Whether `name` can be declared by LET or LAMBDA and has no prefix yet.
fn is_parameter_name(name: &str) -> bool {
    name.starts_with(|ch: char| ch.is_alphabetic() || matches!(ch, '_' | '\\'))
        && name.chars().all(|ch| is_word_char(ch) && ch != '$')
        && !["_xlpm.", "_xlop."].iter().any(|prefix| {
            let start = name.get(..prefix.len());
            start.is_some_and(|start| start.eq_ignore_ascii_case(prefix))
        })
}

fn is_function(name: &str) -> bool {
    function_prefix(name).is_some() || resolve_function(name).is_some()
}

/// Whether Excel has a function `name`.
fn is_own_function(name: &str) -> bool {
    let mut others = OTHER_FUNCTIONS.iter();
    is_function(name) || others.any(|other| other.eq_ignore_ascii_case(name))
}

/// Length of the structured reference or workbook index in brackets that
/// `text` starts with. In it, `'` escapes the next character.
fn bracketed_len(text: &str) -> usize {
    let mut depth = 0;
    let mut is_escaped = false;
    for (index, ch) in text.char_indices() {
        match ch {
            _ if is_escaped => is_escaped = false,
            '\'' => is_escaped = true,
            '[' => depth += 1,
            ']' => {
                depth -= 1;
                if depth == 0 {
                    return index + 1;
                }
            }
            _ => {}
        }
    }
    text.len()
}

/// Length of the error value that `text` starts with, or else of the `#`.
fn error_len(text: &str) -> usize {
    const ERRORS: [&str; 14] = [
        "#N/A",
        "#DIV/0!",
        "#REF!",
        "#NAME?",
        "#NULL!",
        "#NUM!",
        "#VALUE!",
        "#SPILL!",
        "#CALC!",
        "#FIELD!",
        "#BLOCKED!",
        "#CONNECT!",
        "#UNKNOWN!",
        "#GETTING_DATA",
    ];
    let error = ERRORS.into_iter().find(|error| {
        let start = text.get(..error.len());
        start.is_some_and(|start| start.eq_ignore_ascii_case(error))
    });
    error.map_or(1, str::len)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::parser::parse_formula;

    #[test]
    fn names_are_sorted_and_fit_the_buffer() {
        assert!(PREFIXED_FUNCTIONS.is_sorted());
        let longest = PREFIXED_FUNCTIONS.iter().map(|name| name.len()).max();
        assert_eq!(longest, Some(MAX_NAME_LEN));
        for name in PREFIXED_FUNCTIONS {
            let stored = stored_formula(&format!("{name}(1)")).unwrap();
            assert!(stored.starts_with("_xlfn."), "{stored}");
            assert!(stored.ends_with(&format!("{name}(1)")), "{stored}");
        }
    }

    /// Every stored form here was opened and calculated by Excel 16.118.
    #[test]
    fn formulas_get_the_names_that_excel_stores() {
        for (formula, stored) in [
            ("IFS(TRUE,1)", "_xlfn.IFS(TRUE,1)"),
            ("ifs(TRUE,1)", "_xlfn.ifs(TRUE,1)"),
            ("SORT(D!A1:A5)", "_xlfn._xlws.SORT(D!A1:A5)"),
            (
                "SUM(IFS(TRUE,1),FILTER(D!A1:A5,D!A1:A5>4))",
                "SUM(_xlfn.IFS(TRUE,1),_xlfn._xlws.FILTER(D!A1:A5,D!A1:A5>4))",
            ),
            (
                "IF(TRUE,IFNA(#N/A,XLOOKUP(2,D!A1:A5,D!B1:B5)),1)",
                "IF(TRUE,_xlfn.IFNA(#N/A,_xlfn.XLOOKUP(2,D!A1:A5,D!B1:B5)),1)",
            ),
            ("LET(x,1,x+1)", "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)"),
            (
                "LET( x , 1 , x + 1 )",
                "_xlfn.LET( _xlpm.x , 1 , _xlpm.x + 1 )",
            ),
            ("LET(X,1,x+1)", "_xlfn.LET(_xlpm.X,1,_xlpm.x+1)"),
            ("LET(a.b,2,a.b*2)", "_xlfn.LET(_xlpm.a.b,2,_xlpm.a.b*2)"),
            ("LET(x,1,\"x\"&x)", "_xlfn.LET(_xlpm.x,1,\"x\"&_xlpm.x)"),
            (
                "LET(gr\u{f6}\u{df}e,2,gr\u{f6}\u{df}e*2)",
                "_xlfn.LET(_xlpm.gr\u{f6}\u{df}e,2,_xlpm.gr\u{f6}\u{df}e*2)",
            ),
            (
                "LET(x,1,y,x+1,x*y)",
                "_xlfn.LET(_xlpm.x,1,_xlpm.y,_xlpm.x+1,_xlpm.x*_xlpm.y)",
            ),
            // The value of a name does not see the name itself.
            ("LET(nm,nm+1,nm)", "_xlfn.LET(_xlpm.nm,nm+1,_xlpm.nm)"),
            (
                "LET(x,1,LET(x,x+1,x))",
                "_xlfn.LET(_xlpm.x,1,_xlfn.LET(_xlpm.x,_xlpm.x+1,_xlpm.x))",
            ),
            (
                "LET(f,LAMBDA(a,a+1),f(2))",
                "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.a,_xlpm.a+1),_xlpm.f(2))",
            ),
            (
                "MAKEARRAY(2,2,LAMBDA(r,c,r+c))",
                "_xlfn.MAKEARRAY(2,2,_xlfn.LAMBDA(_xlpm.r,_xlpm.c,_xlpm.r+_xlpm.c))",
            ),
            (
                "LAMBDA(a,[b],IF(ISOMITTED(b),a,b))(3)",
                "_xlfn.LAMBDA(_xlpm.a,_xlop.b,IF(_xlfn.ISOMITTED(_xlpm.b),_xlpm.a,_xlpm.b))(3)",
            ),
            ("BYROW(D!A1:A5,SUM)", "_xlfn.BYROW(D!A1:A5,_xleta.SUM)"),
            (
                "REDUCE(0,D!A1:A5,SUM)",
                "_xlfn.REDUCE(0,D!A1:A5,_xleta.SUM)",
            ),
            ("MAP(D!A1:A5,ABS)", "_xlfn.MAP(D!A1:A5,_xleta.ABS)"),
            (
                "GROUPBY(D!A1:A5,D!B1:B5,CONCAT)",
                "_xlfn.GROUPBY(D!A1:A5,D!B1:B5,_xleta.CONCAT)",
            ),
        ] {
            assert_eq!(
                stored_formula(formula).as_deref(),
                Some(stored),
                "{formula}"
            );
            assert_eq!(stored_formula(stored), None, "{stored}");
        }
    }

    #[test]
    fn everything_else_stays_as_it_is() {
        for formula in [
            "",
            "A1+B2*3",
            "SUM(A1:A9)",
            "NETWORKDAYS.INTL(1,2)+ISO.CEILING(1)",
            "UNKNOWN(1)+MY.IFS(1)+IFSX(1)+\u{e9}IFS(1)+_IFS(1)",
            "_xlfn.IFS(TRUE,1)+_XLFN.XOR(1)+_xlfn._xlws.SORT(A1)",
            "_xludf.IFS(TRUE,1)",
            "\"IFS(\"&\"a\"\"IFS(1)\"",
            "'IFS(1)'!A1+'it''s IFS('!B2",
            "Sheet1!IFS(1)",
            "Table1[IFS(1)]+Table1[[#All],['[IFS(]]",
            "IFS+SORT",
            "PY(\"1\",0)",
        ] {
            assert_eq!(stored_formula(formula), None, "{formula}");
        }
    }

    /// Excel 16.118 stores these forms when the formulas are typed, but for spaces and
    /// the second name of a sheet in a range.
    #[test]
    fn operators_get_the_functions_that_excel_stores() {
        for (formula, stored) in [
            ("@A1:A3", "_xlfn.SINGLE(A1:A3)"),
            ("SUM(@ P!A1:A3)", "SUM(_xlfn.SINGLE( P!A1:A3))"),
            ("SUM(@Rng )", "SUM(_xlfn.SINGLE(Rng) )"),
            ("-@Rng%+@Rng^2", "-_xlfn.SINGLE(Rng)%+_xlfn.SINGLE(Rng)^2"),
            ("@-Rng*2", "_xlfn.SINGLE(-Rng)*2"),
            ("@-@Rng%", "_xlfn.SINGLE(-_xlfn.SINGLE(Rng)%)"),
            ("@@Rng", "_xlfn.SINGLE(_xlfn.SINGLE(Rng))"),
            ("@(Rng*2)", "_xlfn.SINGLE((Rng*2))"),
            ("@{1;2}", "_xlfn.SINGLE({1;2})"),
            ("@SORT(Rng)", "_xlfn.SINGLE(_xlfn._xlws.SORT(Rng))"),
            (
                "SUM(@INDEX(P!A1:A3,1):P!A3)",
                "SUM(_xlfn.SINGLE(INDEX(P!A1:A3,1):P!A3))",
            ),
            (
                "SUM(@P!A1:A3 P!A1:C3)",
                "SUM(_xlfn.SINGLE(P!A1:A3 P!A1:C3))",
            ),
            ("SUM((@Rng,P!C1))", "SUM((_xlfn.SINGLE(Rng),P!C1))"),
            ("SUM(P!C1:@Rng)", "SUM(P!C1:_xlfn.SINGLE(Rng))"),
            ("SUM(@Sales[Qty]*1)", "SUM(_xlfn.SINGLE(Sales[Qty])*1)"),
            ("@P!A1#", "_xlfn.SINGLE(_xlfn.ANCHORARRAY(P!A1))"),
            ("SUM(Rng#)", "SUM(_xlfn.ANCHORARRAY(Rng))"),
            ("'My Sheet'!$A$1#", "_xlfn.ANCHORARRAY('My Sheet'!$A$1)"),
            ("SUM(P!B1:C1#)", "SUM(_xlfn.ANCHORARRAY(P!B1:C1))"),
            ("SUM(P!A:A#)", "SUM(_xlfn.ANCHORARRAY(P!A:A))"),
            ("SUM(P!A1:P!C1#)", "SUM(P!A1:_xlfn.ANCHORARRAY(P!C1))"),
            (
                "SUM(Jan:Mar!A1:B2#)",
                "SUM(_xlfn.ANCHORARRAY(Jan:Mar!A1:B2))",
            ),
            ("SUM(P!A1#:C1)", "SUM(_xlfn.ANCHORARRAY(P!A1):C1)"),
            ("SUM((P!A1:C1)#)", "SUM(_xlfn.ANCHORARRAY((P!A1:C1)))"),
            (
                "SUM(INDEX(P!A1:A3,1):C1#)",
                "SUM(INDEX(P!A1:A3,1):_xlfn.ANCHORARRAY(C1))",
            ),
            (
                "SUM(OFFSET(P!A1,0,0)#)",
                "SUM(_xlfn.ANCHORARRAY(OFFSET(P!A1,0,0)))",
            ),
            ("SUM(P!C1# P!A1:C1)", "SUM(_xlfn.ANCHORARRAY(P!C1) P!A1:C1)"),
            (
                "LET(x,P!A1#,SUM(@x*2))",
                "_xlfn.LET(_xlpm.x,_xlfn.ANCHORARRAY(P!A1),SUM(_xlfn.SINGLE(_xlpm.x)*2))",
            ),
        ] {
            let result = stored_formula(formula);
            assert_eq!(result.as_deref(), Some(stored), "{formula}");
            assert_eq!(stored_formula(stored), None, "{stored}");
        }
        for formula in [
            "\"a@b.c\"&\"A1#\"&'x@y A1#'!A1&'A1#'!B2",
            "TEXT(A1,\"#,##0\")&TEXT(A1,\"@\")&TEXT(A1,\"0#\")",
            "[@Qty]+Sales[[#This Row],[Qty]]+Sales[#Totals]+Sales[a'#]",
            "IFERROR(#REF!+#N/A+P!#REF!,#NAME?)+P!#REF!*#DIV/0!",
            "[1]Sheet1!A1+[Book.xlsx]Sheet1!A1+'[Book.xlsx]Sheet 1'!A1+[1]!Rate",
            "TEXT(A1,\"[h]:mm\")",
            // Deleted sheets of another workbook.
            "SUM([1]#REF!$A$1:$B$2)+[Book.xlsx]#REF!A1+[1]#REF!Rate",
            // Broken formulas stay as they are.
            "@",
            "SUM(@)",
            "@*2",
            "A1@",
            "#",
            "\"a\"#",
            "SUM(A1#",
            "@A1)",
            "SUM(P!A1##)",
            "A1:B1# #",
        ] {
            assert_eq!(stored_formula(formula), None, "{formula}");
        }
        let stored = stored_formula("SUM(@,IFS(1,2))").unwrap();
        assert_eq!(stored, "SUM(@,_xlfn.IFS(1,2))");
    }

    /// Excel 16.118 stores these forms when the formulas are typed in the table Wide.
    #[test]
    fn references_to_tables_get_the_form_that_excel_stores() {
        for (formula, stored) in [
            ("Sales[@Qty]", "Sales[[#This Row],[Qty]]"),
            ("SUM(Sales[@])", "SUM(Sales[#This Row])"),
            ("Sales[@[Unit Price]]", "Sales[[#This Row],[Unit Price]]"),
            ("Sales[@Unit Price]", "Sales[[#This Row],[Unit Price]]"),
            ("Sales[@[Qty]:[Price]]", "Sales[[#This Row],[Qty]:[Price]]"),
            ("Sales[ @Qty ]", "Sales[ [#This Row],[Qty] ]"),
            ("Sales[ @[Qty] ]", "Sales[ [#This Row],[Qty] ]"),
            (
                "Odd[@[a'#b]]+Odd[@[b']c]]",
                "Odd[[#This Row],[a'#b]]+Odd[[#This Row],[b']c]]",
            ),
            (
                "SUM(Sales[@Qty]:Sales[@Price])",
                "SUM(Sales[[#This Row],[Qty]]:Sales[[#This Row],[Price]])",
            ),
        ] {
            let result = stored_formula(formula);
            assert_eq!(result.as_deref(), Some(stored), "{formula}");
            assert_eq!(stored_formula(stored), None, "{stored}");
            assert!(!has_nameless_reference(formula), "{formula}");
        }
        for (formula, stored) in [
            ("[@Qty]", "Wide[[#This Row],[Qty]]"),
            ("SUM([@])", "SUM(Wide[#This Row])"),
            ("[@[Unit Price]]", "Wide[[#This Row],[Unit Price]]"),
            ("SUM([Qty])", "SUM(Wide[Qty])"),
            ("SUM([#Totals])", "SUM(Wide[#Totals])"),
            ("[[#Headers],[Qty]]", "Wide[[#Headers],[Qty]]"),
            ("SUM([[Qty]:[Price]])", "SUM(Wide[[Qty]:[Price]])"),
            ("SUM([])", "SUM(Wide[])"),
            (
                "SUM([@Qty]:[@Price])",
                "SUM(Wide[[#This Row],[Qty]]:Wide[[#This Row],[Price]])",
            ),
            (
                "[1]Sheet1!A1*[@Qty]",
                "[1]Sheet1!A1*Wide[[#This Row],[Qty]]",
            ),
            // Brackets in a text and in the name of a sheet are no reference.
            ("\"[\"&[@Qty]&\"]\"", "\"[\"&Wide[[#This Row],[Qty]]&\"]\""),
            (
                "'[1]It''s ['!A1*[Qty]&\"\"\"[\"",
                "'[1]It''s ['!A1*Wide[Qty]&\"\"\"[\"",
            ),
        ] {
            assert_eq!(stored_formula(formula), None, "{formula}");
            assert!(has_nameless_reference(formula), "{formula}");
            let result = with_table_name(formula, "Wide");
            assert_eq!(result.as_deref(), Some(stored), "{formula}");
            assert_eq!(with_table_name(stored, "Wide"), None, "{stored}");
        }
        for formula in [
            "[1]Sheet1!A1+[Book.xlsx]Sheet1!A1+'[Book.xlsx]Sheet 1'!A1+[1]!Rate",
            "TEXT(A1,\"[h]:mm\")",
            "SUM([1]#REF!$A$1:$B$2)+[Book.xlsx]#REF!A1",
            "\"a[b]\"&\"]\"&'[2]a['!A1&\"[",
            "[",
            "A1+B2",
        ] {
            let is_open = formula == "[";
            assert_eq!(has_nameless_reference(formula), is_open, "{formula}");
            if !is_open {
                assert_eq!(with_table_name(formula, "Wide"), None, "{formula}");
            }
        }
    }

    /// Excel 16.118 reads a name and an intersection where white space stands before a
    /// parenthesis: `SUM (A1:A2)` in a file is #NAME?, `Prices (A1:A9)` the cells of both,
    /// and a file with `Inc (1)` or `SUBTOTAL (9,A1:A2)` does not open.
    #[test]
    fn white_space_between_a_function_and_its_parenthesis_goes() {
        for (formula, stored) in [
            ("SUM (A1:A2)", "SUM(A1:A2)"),
            ("subtotal \r\n\t(9, A1:A2)*2", "subtotal(9, A1:A2)*2"),
            ("SUM (SUM  (A1) , A2 (A1:B2))", "SUM(SUM(A1) , A2 (A1:B2))"),
            ("LOG10 (A1)+LOG10 (1)+PI ()", "LOG10 (A1)+LOG10(1)+PI()"),
            ("getpivotdata (A1,B2)", "getpivotdata(A1,B2)"),
            ("LET (x,5,x+1)", "_xlfn.LET(_xlpm.x,5,_xlpm.x+1)"),
            ("SORT ({3;1;2})", "_xlfn._xlws.SORT({3;1;2})"),
            ("_xlfn.IFS (TRUE,1)", "_xlfn.IFS(TRUE,1)"),
            ("A1:INDEX (A:A,2)", "A1:INDEX(A:A,2)"),
            ("@INDEX (A:A,2)", "_xlfn.SINGLE(INDEX(A:A,2))"),
            // What the parentheses hold is no reference, so the name is called.
            ("Inc (1)+nofunc ( \"a\")", "Inc(1)+nofunc( \"a\")"),
            (
                "LET(f,LAMBDA(a,a+1),f (A1)+f (1))",
                "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.a,_xlpm.a+1),_xlpm.f(A1)+_xlpm.f(1))",
            ),
            (
                "LAMBDA(f,f (1))(ABS)",
                "_xlfn.LAMBDA(_xlpm.f,_xlpm.f(1))(ABS)",
            ),
            // A parameter that stands for cells is intersected.
            (
                "LET(x,A1:A3,SUM(x (A2:A3)))",
                "_xlfn.LET(_xlpm.x,A1:A3,SUM(_xlpm.x (A2:A3)))",
            ),
        ] {
            let result = stored_formula(formula);
            assert_eq!(result.as_deref(), Some(stored), "{formula}");
            assert_eq!(stored_formula(stored), None, "{stored}");
        }
        for formula in [
            "A1 (B2)",
            "A1 (1)",
            "SUM(A1:A3 (A2:A3))",
            "SUM(A:N (A1:C3),1:2 (A1:C3))",
            "SUM(Sales[Qty] (A1:C3),(A1:B2) (B1:C3))",
            "Prices (A1:A9)+Prices (1:3)+nofunc (A1)",
            "Sheet1!Prices (A1:A9)",
            "\"SUM (A1)\"&'SUM (A'!A1",
        ] {
            assert_eq!(stored_formula(formula), None, "{formula}");
        }
    }

    /// The stored text means what the parser reads in the formula.
    #[test]
    fn operators_keep_the_meaning_of_the_formula() {
        const TEXTS: [&str; 35] = [
            "@", "@", "@", "#", "#", "#", "A1", "$B$2", "P!C3", "'a b'!D4", "Q!", "A:A", "1:2",
            "Rng", "Rng", ":", ":", " ", " ", ",", "+", "-", "*", "%", "^", "&", "<>", "(", "(",
            ")", ")", "SUM(", "SORT(", "{1;2}", "\"a#\"",
        ];
        let mut state = 1_u64;
        let mut checked = 0;
        for _ in 0..200_000 {
            let mut formula = String::new();
            let mut open = 0_u32;
            for _ in 0..12 {
                state = state
                    .wrapping_mul(6_364_136_223_846_793_005)
                    .wrapping_add(1);
                let text = TEXTS[(state >> 33) as usize % TEXTS.len()];
                match text {
                    ")" if open == 0 => continue,
                    ")" => open -= 1,
                    _ if text.ends_with('(') => open += 1,
                    _ => {}
                }
                formula.push_str(text);
                if (state >> 60) < 3 {
                    break;
                }
            }
            formula.push_str(&")".repeat(open as usize));
            let (Some(stored), Ok(meaning)) = (stored_formula(&formula), parse_formula(&formula))
            else {
                continue;
            };
            let result = parse_formula(&stored);
            let result = result.unwrap_or_else(|error| panic!("{formula} -> {stored}: {error}"));
            let plain = |text: String| text.replace("_XLFN._XLWS.", "").replace("_XLFN.", "");
            let (result, meaning) = (format!("{result:?}"), format!("{meaning:?}"));
            assert_eq!(plain(result), plain(meaning), "{formula} -> {stored}");
            assert_eq!(stored_formula(&stored), None, "{formula} -> {stored}");
            checked += 1;
        }
        assert!(checked > 1_000, "{checked}");
    }

    #[test]
    fn parameters_do_not_change_what_only_looks_like_them() {
        for (formula, stored) in [
            // Error values, references, sheets, tables, columns, functions.
            (
                "LET(a,1,n,2,IFNA(#N/A,a)+$A$1+a!A1+a[a]+Sheet1!n+N(n))",
                "_xlfn.LET(_xlpm.a,1,_xlpm.n,2,\
                 _xlfn.IFNA(#N/A,_xlpm.a)+$A$1+a!A1+a[a]+Sheet1!n+N(_xlpm.n))",
            ),
            // Out of scope after the call.
            ("LET(x,1,x)+x", "_xlfn.LET(_xlpm.x,1,_xlpm.x)+x"),
            // Commas in an array constant and in brackets do not count.
            (
                "LET(x,{1,2},y,T[a,b],x+y)",
                "_xlfn.LET(_xlpm.x,{1,2},_xlpm.y,T[a,b],_xlpm.x+_xlpm.y)",
            ),
            // A name in front of the function is a range, not a function.
            (
                "MAP(days,days,LAMBDA(a,b,a))",
                "_xlfn.MAP(days,days,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a))",
            ),
            ("LET(_xlpm.x,1,_xlpm.x)", "_xlfn.LET(_xlpm.x,1,_xlpm.x)"),
            // Whole columns, but the cells from one parameter to another.
            (
                "LET(a,5,SUM(A:A,D!A:A,$A:a,A:C,B:A)*a)",
                "_xlfn.LET(_xlpm.a,5,SUM(A:A,D!A:A,$A:a,A:C,B:A)*_xlpm.a)",
            ),
            (
                "LET(a,A1,b,B5,SUM(a:b,a:B2,a:Zed,Zed:b,a:INDEX(B:B,2)))",
                "_xlfn.LET(_xlpm.a,A1,_xlpm.b,B5,\
                 SUM(_xlpm.a:_xlpm.b,_xlpm.a:B2,_xlpm.a:Zed,Zed:_xlpm.b,\
                 _xlpm.a:INDEX(B:B,2)))",
            ),
            (
                "LET(a,5,SUM(A:N (A1:C3))+a (1))",
                "_xlfn.LET(_xlpm.a,5,SUM(A:N (A1:C3))+_xlpm.a(1))",
            ),
        ] {
            assert_eq!(
                stored_formula(formula).as_deref(),
                Some(stored),
                "{formula}"
            );
        }
    }

    /// Unbalanced and cut formulas neither panic nor lose text.
    #[test]
    fn broken_formulas_keep_their_text() {
        let formula =
            "LET(x,\"a\"\"b\",[y],LAMBDA([z],IFS('it''s'!A1,{1,x})))+T[['[a]]+#N/A,\u{e9}";
        for (end, _) in formula.char_indices() {
            for start in [0, 4, 11, 20] {
                let Some(part) = formula.get(start..end) else {
                    continue;
                };
                let stored = stored_formula(part).unwrap_or_else(|| part.to_string());
                let mut plain = stored;
                for prefix in ["_xlfn.", "_xlpm."] {
                    plain = plain.replace(prefix, "");
                }
                let plain = plain.replace("_xlop.z", "[z]").replace("_xlop.y", "[y]");
                assert_eq!(plain, part);
            }
        }
        let deep = "LET(".repeat(20_000);
        assert_eq!(stored_formula(&deep).unwrap().len(), 10 * 20_000);
        let count = 200_000;
        let nested = format!("{}A1{}", "(".repeat(count), ")#".repeat(count));
        let len = nested.len() + "_xlfn.ANCHORARRAY()".len() * count - count;
        assert_eq!(stored_formula(&nested).unwrap().len(), len);
    }
}
