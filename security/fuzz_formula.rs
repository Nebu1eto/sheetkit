//! Random formulas for the fuzz drivers and for the tests in
//! "crates/sheetkit-core/tests": the grammar of formulas with array constants,
//! reference operators, names, tables, references to several sheets, LET, LAMBDA,
//! and calls of every function in SheetKit's function tables.
//!
//! The formulas refer to the sheets "D", "Jan", "Feb", and "Y", which holds dynamic
//! arrays, the names "One", "Block", "Twice", "Loop", and "Spill", and the table "Sales"
//! with the columns "Item" and "Qty". Without them they are formulas with unknown names
//! and sheets.

use std::sync::OnceLock;

/// The sources of the function tables, which name every function.
const TABLES: [&str; TABLE_COUNT] = [
    include_str!("../crates/sheetkit-core/src/formula/functions/table.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/aggregate.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/database.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/date_ext.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/dynamic_array.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/engineering_ext.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/financial_ext.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/lambda.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/math_trig.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/matrix.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/reference.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/reference_info.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/stat_basic.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/stat_dist.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/stat_regression.rs"),
    include_str!("../crates/sheetkit-core/src/formula/functions/text_ext.rs"),
];

/// How many files list functions.
pub const TABLE_COUNT: usize = 16;

/// What a parameter takes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Kind {
    /// Only a reference; Excel refuses a file with anything else.
    Reference,
    /// Any value.
    Value,
}

/// A function and its parameters.
#[derive(Debug)]
pub struct Function {
    /// The name without a prefix.
    pub name: &'static str,
    first: Vec<Kind>,
    /// Parameters that repeat after the first ones.
    rest: Vec<Kind>,
}

/// Every function that the tables list.
pub fn functions() -> &'static [Function] {
    static FUNCTIONS: OnceLock<Vec<Function>> = OnceLock::new();
    FUNCTIONS.get_or_init(|| TABLES.into_iter().flat_map(listed_functions).collect())
}

/// The functions in the source `text` of one table.
fn listed_functions(text: &'static str) -> Vec<Function> {
    let start = ["fn builtin(", "fn lookup("]
        .into_iter()
        .find_map(|head| text.find(head));
    let body = &text[start.expect("a table has a lookup function")..];
    let body = body.split("\n}").next().unwrap_or_default();
    let mut entries: Vec<(&str, String)> = Vec::new();
    for line in body.lines() {
        let entry = line
            .trim_start()
            .strip_prefix('"')
            .and_then(|line| line.split_once("\" =>"));
        match (entry, entries.last_mut()) {
            (Some((name, rest)), _) => entries.push((name, rest.to_string())),
            (None, Some((_, entry))) => entry.push_str(line),
            (None, None) => {}
        }
    }
    entries
        .into_iter()
        .map(|(name, entry)| {
            let mut lists = entry.split("&[").skip(1).map(|list| {
                let list = list.split(']').next().unwrap_or_default();
                let names = list.split(',').map(str::trim);
                names.filter(|name| !name.is_empty()).map(kind).collect()
            });
            let mut first: Vec<Kind> = lists.next().unwrap_or_default();
            let rest: Vec<Kind> = lists.next().unwrap_or_default();
            if first.is_empty() && rest.is_empty() {
                // The parameters are in a constant such as REFERENCE.
                first.push(kind(&entry));
            }
            Function { name, first, rest }
        })
        .collect()
}

fn kind(parameter: &str) -> Kind {
    let takes_cells = ["Reference", "Position", "REFERENCE"];
    if takes_cells
        .iter()
        .any(|name| parameter.contains(name) && !parameter.contains("NoReference"))
    {
        Kind::Reference
    } else {
        Kind::Value
    }
}

/// Numbers, texts, logical values, and errors at the edges of what functions take.
const LITERALS: [&str; 74] = [
    "1",
    "0",
    "2",
    "3",
    "-1",
    "0.5",
    "10",
    "-0",
    "255",
    "256",
    "32767",
    "32768",
    "65536",
    "1048576",
    "1048577",
    "16384",
    "16385",
    "2147483647",
    "2147483648",
    "-2147483648",
    "4294967296",
    "9007199254740993",
    "9223372036854775807",
    "18446744073709551616",
    "1E15",
    "1E100",
    "1.7976931348623157E308",
    "-1.7976931348623157E308",
    "4.9E-324",
    "1E-300",
    "0.1",
    "0.30000000000000004",
    "45000",
    "60",
    "61",
    "2958465",
    "2958466",
    "-45000.75",
    "TRUE",
    "FALSE",
    "#N/A",
    "#DIV/0!",
    "#NUM!",
    "#REF!",
    "\"\"",
    "\"a\"",
    "\"NaN\"",
    "\"inf\"",
    "\"-Infinity\"",
    "\"1E999\"",
    "\"0x10\"",
    "\"5\"",
    "\" 7 \"",
    "\"1,234.5\"",
    "\"50%\"",
    "\"2024-02-29\"",
    "\"24:00:01\"",
    "\"3+4i\"",
    "\"1E308+1E308j\"",
    "\"FFFFFFFFFF\"",
    "\"*\"",
    "\"~\"",
    "\"~*?*\"",
    "\">=\"",
    "\"<>a*\"",
    "\"yyyy-mm-dd\"",
    "\"[h]:mm:ss.000\"",
    "\"D!A1\"",
    "\"D!R[1]C[-1]\"",
    "\"D!A:XFD\"",
    "\"\u{1F600}a\u{1F468}\u{200D}\u{1F469}\"",
    "\"e\u{301}\u{302}\u{DF}\u{130}\"",
    "\"\u{D55C}\u{AE00}\u{30AB}\u{3099}\u{FF76}\u{FF9E}\"",
    "\"\u{7}\u{FFFD}\u{10FFFF}\"",
];

/// Numbers where a loop or a comparison can fail to end: near zero, near the largest
/// number, and where adding 1 changes nothing.
const EXTREMES: [&str; 34] = [
    "0",
    "-0",
    "5E-324",
    "-5E-324",
    "1E-310",
    "-1E-310",
    "1E-308",
    "-1E-308",
    "2.3E-308",
    "-2.3E-308",
    "1E-307",
    "-1E-307",
    "1E-300",
    "-1E-300",
    "1E-16",
    "-1E-16",
    "0.5",
    "-0.5",
    "1",
    "-1",
    "2",
    "-2",
    "2147483647",
    "-2147483647",
    "2147483648",
    "-2147483648",
    "9007199254740992",
    "-9007199254740992",
    "1E15",
    "-1E15",
    "1E300",
    "-1E300",
    "1.79E308",
    "-1.79E308",
];

/// References, names, and structured references.
const REFERENCES: [&str; 69] = [
    "D!A1",
    "D!A1:A3",
    "D!A1:C3",
    "D!B2",
    "D!A1:H1",
    "D!E1:E12",
    "D!A1:H30",
    "D!K1:K60",
    "D!K1:M60",
    "D!$F$1:$F$9",
    "D!G5",
    "D!Z99",
    "D!Z90:AB99",
    "D!XFD1048576",
    "D!A:A",
    "D!K:M",
    "D!1:1",
    "D!A:XFD",
    "D!1:1048576",
    "D!A1048570:B1048576",
    "D!C3:A1",
    "D!A1:XFD1",
    "D!J1:J5",
    "D!B1:B30",
    "Jan!A1",
    "Jan:Feb!A1",
    "Jan:Feb!A1:B2",
    "Feb:Jan!A1",
    "Jan:Gone!A1",
    "Gone!A1",
    "One",
    "Block",
    "Twice",
    "Loop",
    "NoSuchName",
    "Sales[Qty]",
    "Sales[#All]",
    "Sales[[#Headers],[Item]:[Qty]]",
    "Sales[#Totals]",
    "Sales[@Qty]",
    "Sales[Gone]",
    "INDEX(D!A1:C9,2,2)",
    "OFFSET(D!A1,1,1,3,2)",
    "INDIRECT(\"D!A1:C3\")",
    "Sales",
    "Sales[@Item]",
    "Sales[@[Item]:[Qty]]",
    "Sales[[#This Row],[Qty]]",
    "Sales[@Gone]",
    "[@Qty]",
    "[Qty]",
    "[@Gone]",
    "[[#Totals],[Qty]]",
    "Y!A1#",
    "Y!C1#",
    "Y!E1#",
    "Y!J1#",
    "Y!L1#",
    "Y!A2#",
    "Y!A1",
    "Y!A3",
    "Y!A1:A9",
    "Y!E1:F9",
    "D!A1#",
    "D!J1#",
    "Gone!A1#",
    "Spill",
    "INDIRECT(\"Y!A1#\")",
    "INDIRECT(\"A1#\")",
];

/// References without a sheet, which mean the sheet of the formula.
const LOCAL_REFERENCES: [&str; 9] = [
    "A1#",
    "B2",
    "B2:C9",
    "$C$3",
    "A:A",
    "3:4",
    "B2#",
    "XFD1048576",
    "A1",
];

const ARRAYS: [&str; 14] = [
    "{1,2,3}",
    "{1;2;3}",
    "{1,2;3,4}",
    "{1}",
    "{TRUE,\"a\";#N/A,-1E300}",
    "{\"\",0}",
    "{1E308,1E308,-1E308}",
    "{0,0;0,0}",
    "{45000;45031;44000}",
    "{#REF!}",
    "{\"b\",\"B\",\"\u{E9}\",\"e\"}",
    "{0.1,0.2,0.30000000000000004}",
    "{2,1;4,2}",
    "{-1;0;4.9E-324}",
];

/// Calls whose result is large, or as large as their arguments say.
const LARGE: [&str; 14] = [
    "SEQUENCE(1000,3)",
    "SEQUENCE(1048576,16384)",
    "SEQUENCE(300,300,1E308,1E308)",
    "MUNIT(64)",
    "MUNIT(1E9)",
    "REPT(\"\u{E9}\",32767)",
    "REPT(\"ab\",1E9)",
    "SEQUENCE(0)",
    "SEQUENCE(-1,2)",
    "FILTER(D!A1:A3,D!A1:A3>99)",
    "EXPAND({1},900,900,0)",
    "MAKEARRAY(200,200,LAMBDA(r,c,r*c))",
    "ROW(D!A1:A1048576)",
    "TOCOL(D!A1:H30)",
];

/// Arrays whose last rows are the same, of which SheetKit stores one.
const REPEATED: [&str; 14] = [
    "EXPAND(1,900,2,0)",
    "EXPAND({1,2},60)",
    "EXPAND({9;6},30,2,9)",
    "EXPAND(6,{3;3},{2,2},6)",
    "(D!A:A*2)",
    "(D!A:C&\"\")",
    "IF(D!A:A>5,D!A:A,0)",
    "IF(D!K:K=\"\",1,D!K:K)",
    "TAKE(D!A:B*1,-9)",
    "DROP(D!A:A*1,28)",
    "VSTACK(D!A:A*0,1)",
    "HSTACK(D!A:A*1,{1;2})",
    "CHOOSEROWS(D!K:L&\"a\",1048576,1,-1)",
    "TRANSPOSE(TRANSPOSE(D!A1:A1048576*1))",
];

/// Functions that calculate an argument again, for each element or area.
const REPEATERS: [&str; 7] = [
    "AGGREGATE",
    "SUBTOTAL",
    "INDEX",
    "IF",
    "CHOOSE",
    "IFERROR",
    "XLOOKUP",
];

/// Functions that call a function, with the number of its parameters.
const CALLERS: [(&str, usize); 6] = [
    ("BYCOL", 1),
    ("BYROW", 1),
    ("MAKEARRAY", 2),
    ("MAP", 1),
    ("REDUCE", 2),
    ("SCAN", 2),
];

const OPERATORS: [&str; 13] = [
    "+", "-", "*", "/", "^", "&", "=", "<>", "<", "<=", ">", ">=", "%+",
];

/// Local names of LET and LAMBDA.
const LOCALS: [&str; 4] = ["x", "y", "acc", "\u{E9}t\u{E9}"];

/// Writes random formulas. `below(n)` chooses a number under `n`; a source that gives
/// only zeros writes the first literal.
pub struct Formulas<'r> {
    below: &'r mut dyn FnMut(usize) -> usize,
    /// Parts that may still be written, which bounds the length.
    parts: usize,
    /// Local names that the place can use.
    locals: usize,
    /// Whether references without a sheet may occur.
    is_local: bool,
}

impl<'r> Formulas<'r> {
    /// Formulas of at most about `parts` parts; `is_local` adds references without a
    /// sheet.
    pub fn new(below: &'r mut dyn FnMut(usize) -> usize, parts: usize, is_local: bool) -> Self {
        Self {
            below,
            parts,
            locals: 0,
            is_local,
        }
    }

    fn pick(&mut self, choices: &[&str]) -> String {
        choices[(self.below)(choices.len())].to_string()
    }

    /// An expression with at most `depth` levels inside each other.
    pub fn expression(&mut self, depth: usize) -> String {
        self.parts = self.parts.saturating_sub(1);
        let choices = if depth == 0 || self.parts == 0 { 9 } else { 34 };
        match (self.below)(choices) {
            0..=2 => self.pick(&LITERALS),
            3 | 4 => self.reference(depth),
            5 => self.pick(&ARRAYS),
            6 if self.locals > 0 => LOCALS[(self.below)(self.locals)].to_string(),
            6 => self.pick(&LITERALS),
            7 => self.pick(&LARGE),
            8 => self.pick(&REPEATED),
            26..=28 => self.repeated_call(depth),
            9..=17 => {
                let functions = functions();
                let index = (self.below)(functions.len());
                self.call(&functions[index], depth)
            }
            18 | 19 => {
                let left = self.expression(depth - 1);
                let operator = self.pick(&OPERATORS);
                format!("{left}{operator}{}", self.expression(depth - 1))
            }
            20 => format!("-{}", self.expression(depth - 1)),
            21 => format!("({})", self.expression(depth - 1)),
            22 => self.reference_operation(depth),
            23 => self.binding(depth),
            24 => self.function_call(depth),
            30 | 31 => format!("@{}", self.expression(depth - 1)),
            32 => format!("@{}", self.reference(depth - 1)),
            33 => format!("{}#", self.reference(depth - 1)),
            _ => {
                let count = self.new_locals();
                let function = self.lambda(count, depth - 1);
                let arguments: Vec<_> = (0..count).map(|_| self.expression(depth - 1)).collect();
                format!("{function}({})", arguments.join(","))
            }
        }
    }

    /// A call that calculates an array of [`REPEATED`] more than once.
    fn repeated_call(&mut self, depth: usize) -> String {
        let array = self.pick(&REPEATED);
        match (self.below)(5) {
            0 => {
                let other = self.expression(depth - 1);
                format!("LET(x,{array},y,x,SUM(x*{other},y))")
            }
            1 => {
                let (name, count) = CALLERS[(self.below)(CALLERS.len())];
                let first = if count == 2 { "1," } else { "" };
                format!("{name}({first}{array},{})", self.lambda(count, depth - 1))
            }
            _ => {
                let name = self.pick(&REPEATERS);
                let count = 2 + (self.below)(3);
                let place = (self.below)(count);
                let arguments: Vec<_> = (0..count)
                    .map(|index| match index == place {
                        true => array.clone(),
                        false => self.expression(depth - 1),
                    })
                    .collect();
                format!("{name}({})", arguments.join(","))
            }
        }
    }

    /// How many local names the next binding makes.
    fn new_locals(&mut self) -> usize {
        1 + (self.below)(LOCALS.len() - 1)
    }

    fn reference(&mut self, depth: usize) -> String {
        match (self.below)(8) {
            0 if self.is_local => self.pick(&LOCAL_REFERENCES),
            1 if depth > 0 => {
                let mut arguments = vec![self.pick(&REFERENCES)];
                arguments.extend((0..2 + (self.below)(3)).map(|_| self.expression(depth - 1)));
                format!("OFFSET({})", arguments.join(","))
            }
            2 if depth > 0 => format!("INDIRECT({})", self.expression(depth - 1)),
            _ => self.pick(&REFERENCES),
        }
    }

    /// A union, an intersection, or the range between two references.
    fn reference_operation(&mut self, depth: usize) -> String {
        let left = self.reference(depth - 1);
        let operator = self.pick(&[",", " ", ":"]);
        let right = self.reference(depth - 1);
        format!("({left}{operator}{right})")
    }

    /// A call of LET.
    fn binding(&mut self, depth: usize) -> String {
        let outer = self.locals;
        let count = self.new_locals();
        let mut arguments = Vec::new();
        for (index, local) in LOCALS.iter().enumerate().take(count) {
            arguments.push((*local).to_string());
            arguments.push(self.expression(depth - 1));
            self.locals = self.locals.max(index + 1);
        }
        arguments.push(self.expression(depth - 1));
        self.locals = outer;
        format!("LET({})", arguments.join(","))
    }

    /// A LAMBDA with `count` parameters.
    fn lambda(&mut self, count: usize, depth: usize) -> String {
        let outer = self.locals;
        self.locals = self.locals.max(count);
        let body = self.expression(depth);
        self.locals = outer;
        format!("LAMBDA({},{body})", LOCALS[..count].join(","))
    }

    /// A call of a function that takes a function.
    fn function_call(&mut self, depth: usize) -> String {
        let (name, count) = CALLERS[(self.below)(CALLERS.len())];
        let mut arguments: Vec<_> = (0..count).map(|_| self.expression(depth - 1)).collect();
        arguments.push(match (self.below)(6) {
            0 => functions()[(self.below)(functions().len())]
                .name
                .to_string(),
            _ => self.lambda(count, depth - 1),
        });
        format!("{name}({})", arguments.join(","))
    }

    /// One of [`EXTREMES`], or an array constant with some of them.
    fn extreme(&mut self) -> String {
        if (self.below)(6) > 0 {
            return self.pick(&EXTREMES);
        }
        let separator = self.pick(&[",", ";"]);
        let numbers: Vec<_> = (0..2 + (self.below)(3))
            .map(|_| self.pick(&EXTREMES))
            .collect();
        format!("{{{}}}", numbers.join(&separator))
    }

    /// A call of `function` with about as many arguments as it takes.
    pub fn call(&mut self, function: &Function, depth: usize) -> String {
        let (first, rest) = (&function.first, &function.rest);
        let count = match (self.below)(24) {
            0 => (self.below)(4),
            1 => 253 + (self.below)(4),
            2..=7 => (self.below)(first.len() + rest.len() + 1),
            _ => first.len() + rest.len() * (1 + (self.below)(3)),
        };
        let has_extremes = (self.below)(4) == 3;
        let arguments: Vec<_> = (0..count)
            .map(|index| {
                let repeated = index.saturating_sub(first.len()) % rest.len().max(1);
                let kind = first.get(index).or_else(|| rest.get(repeated));
                match (kind, (self.below)(16)) {
                    (_, 15) => String::new(),
                    (Some(Kind::Reference), 0..=12) => self.reference(depth - 1),
                    (_, 0..=11) if has_extremes => self.extreme(),
                    _ => self.expression(depth - 1),
                }
            })
            .collect();
        format!("{}({})", function.name, arguments.join(","))
    }
}
