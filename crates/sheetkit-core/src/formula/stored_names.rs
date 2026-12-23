//! Names that a formula has in a file. Excel stores a function that is newer
//! than Excel 2007 with a prefix, such as `_xlfn.IFS`, and shows `#NAME?` for
//! the plain name.
//!
//! [`stored_formula`] gives the text of a caller that form when it is written
//! to a workbook. Formulas that come from a file are not changed.

use std::collections::HashMap;

use super::functions::resolve_function;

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
#[inline]
pub(crate) fn stored_formula(formula: &str) -> Option<String> {
    calls_newer_function(formula).then(|| rewrite(formula))?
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

/// Whether the name of a newer function comes before a parenthesis in
/// `formula`, be it a call or a part of a string. Every formula of a caller goes
/// through here, so this looks for parentheses in eight bytes at a time.
fn calls_newer_function(formula: &str) -> bool {
    const ONES: u64 = u64::MAX / 0xff;
    const PARENTHESES: u64 = ONES * b'(' as u64;

    let bytes = formula.as_bytes();
    let has_name_before = |end: usize| {
        let mut start = end;
        while start > 0 && IS_NAME_BYTE[usize::from(bytes[start - 1])] {
            start -= 1;
        }
        function_prefix(&formula[start..end]).is_some()
    };
    let (words, rest) = bytes.as_chunks::<8>();
    for (index, word) in words.iter().enumerate() {
        // The high bit of each byte that is a parenthesis. A byte after one can
        // have it by mistake, which costs a look at the text before it.
        let other = u64::from_le_bytes(*word) ^ PARENTHESES;
        let mut found = other.wrapping_sub(ONES) & !other & (ONES << 7);
        while found != 0 {
            if has_name_before(index * 8 + found.trailing_zeros() as usize / 8) {
                return true;
            }
            found &= found - 1;
        }
    }
    let start = words.len() * 8;
    let mut rest = rest.iter().enumerate();
    rest.any(|(index, byte)| *byte == b'(' && has_name_before(start + index))
}

/// [`stored_formula`] of a formula that seems to call a newer function.
#[inline(never)]
fn rewrite(formula: &str) -> Option<String> {
    let stored = Writer::new(formula).write();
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
    /// Number of parameters in scope outside of the parentheses.
    outer_parameters: usize,
}

struct Writer<'f> {
    formula: &'f str,
    /// Start of the text that is not written yet.
    position: usize,
    stored: String,
    frames: Vec<Frame<'f>>,
    /// Lower-case names of the parameters in scope, innermost last.
    parameters: Vec<String>,
    /// How often each name is in `parameters`.
    in_scope: HashMap<String, usize>,
}

impl<'f> Writer<'f> {
    fn new(formula: &'f str) -> Self {
        Writer {
            formula,
            position: 0,
            stored: String::with_capacity(formula.len() + 32),
            frames: Vec::new(),
            parameters: Vec::new(),
            in_scope: HashMap::new(),
        }
    }

    fn write(mut self) -> String {
        while let Some(ch) = self.rest().chars().next() {
            if ch.is_whitespace() {
                self.copy(ch.len_utf8());
                continue;
            }
            let frame = self.frames.last_mut();
            let at_start = frame.is_some_and(|frame| std::mem::replace(&mut frame.at_start, false));
            match ch {
                // A doubled quote inside reads as the start of another text.
                '"' | '\'' => {
                    let end = self.rest()[1..].find(ch);
                    self.copy(end.map_or(self.rest().len(), |end| end + 2));
                }
                '[' if at_start && self.optional_parameter() => {}
                '[' => self.copy(bracketed_len(self.rest())),
                '#' => self.copy(error_len(self.rest())),
                '(' | '{' => self.open(Call::Other),
                ')' | '}' => self.close(),
                ',' => self.next_argument(),
                _ if is_word_char(ch) => self.word(at_start),
                _ => self.copy(ch.len_utf8()),
            }
        }
        self.stored
    }

    fn rest(&self) -> &'f str {
        &self.formula[self.position..]
    }

    /// Writes the next `len` bytes as they are.
    fn copy(&mut self, len: usize) {
        self.stored.push_str(&self.rest()[..len]);
        self.position += len;
    }

    /// Writes an opening parenthesis or brace.
    fn open(&mut self, call: Call) {
        self.copy(1);
        self.frames.push(Frame {
            call,
            argument: 0,
            at_start: true,
            pending: None,
            outer_parameters: self.parameters.len(),
        });
    }

    fn close(&mut self) {
        self.copy(1);
        let Some(frame) = self.frames.pop() else {
            return;
        };
        for parameter in self.parameters.drain(frame.outer_parameters..) {
            if let Some(count) = self.in_scope.get_mut(&parameter) {
                *count -= 1;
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
                    self.declare(name);
                }
            }
        }
    }

    fn declare(&mut self, name: &str) {
        let name = name.to_lowercase();
        *self.in_scope.entry(name.clone()).or_default() += 1;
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
        self.declare(name);
        true
    }

    /// Writes a name, a cell reference or a number. `at_start` tells whether it
    /// is the first text of its argument.
    fn word(&mut self, at_start: bool) {
        let rest = self.rest();
        let len = rest.find(|ch| !is_word_char(ch)).unwrap_or(rest.len());
        let (word, after) = rest.split_at(len);
        // Part of a reference to another sheet, or the name of a table.
        let is_qualified = self.formula[..self.position].ends_with('!');
        if is_qualified || after.starts_with(['!', '[']) {
            return self.copy(len);
        }
        if after.starts_with('(') {
            let call = if self.is_parameter(word) {
                self.stored.push_str("_xlpm.");
                Call::Other
            } else {
                self.stored
                    .push_str(function_prefix(word).unwrap_or_default());
                Call::of(word)
            };
            self.copy(len);
            return self.open(call);
        }
        let next = after.trim_start().chars().next();
        let is_declaration =
            at_start && next == Some(',') && is_parameter_name(word) && self.is_declaration(word);
        if is_declaration || self.is_parameter(word) {
            self.stored.push_str("_xlpm.");
        } else if at_start && self.expects_function(next) && is_function(word) {
            self.stored.push_str("_xleta.");
        }
        self.copy(len);
    }

    fn is_parameter(&self, word: &str) -> bool {
        !self.parameters.is_empty()
            && self
                .in_scope
                .get(&word.to_lowercase())
                .is_some_and(|count| *count > 0)
    }

    /// Whether the current argument, which is just `name`, declares a parameter
    /// of LET or LAMBDA. If so, puts it in scope.
    fn is_declaration(&mut self, name: &'f str) -> bool {
        match self.frames.last_mut() {
            Some(frame) if matches!(frame.call, Call::Let) && frame.argument % 2 == 0 => {
                frame.pending = Some(name);
                true
            }
            Some(frame) if matches!(frame.call, Call::Lambda) => {
                self.declare(name);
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

/// Length of the error value that `text` starts with if it has a separator in
/// it, or else of the `#`.
fn error_len(text: &str) -> usize {
    let error = ["#N/A", "#DIV/0!"].into_iter().find(|error| {
        let start = text.get(..error.len());
        start.is_some_and(|start| start.eq_ignore_ascii_case(error))
    });
    error.map_or(1, str::len)
}

#[cfg(test)]
mod tests {
    use super::*;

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

    #[test]
    fn parameters_do_not_change_what_only_looks_like_them() {
        for (formula, stored) in [
            // Error values, references, sheets, tables, columns, functions.
            (
                "LET(a,1,n,2,IFNA(#N/A,a)+$A$1+a!A1+a[a]+Sheet1!n+N(n))",
                "_xlfn.LET(_xlpm.a,1,_xlpm.n,2,\
                 _xlfn.IFNA(#N/A,_xlpm.a)+$A$1+a!A1+a[a]+Sheet1!n+_xlpm.N(_xlpm.n))",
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
        let formula = "LET(x,\"a\"\"b\",[y],LAMBDA([z],IFS('it''s'!A1,{1,x})))+T[['[a]]#N/A,\u{e9}";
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
    }
}
