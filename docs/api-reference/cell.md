Cell operations
===============

Read, write, and format individual cell values across sheets.


Reading and writing cells
-------------------------

### `get_cell_value(sheet, cell)` / `getCellValue(sheet, cell)`

Read the typed value of a single cell. Missing or blank cells return
`CellValue::Empty` in Rust and `null` in TypeScript.

**Rust:**

~~~~ rust
use sheetkit::{CellValue, Workbook};

let wb = Workbook::open("data.xlsx")?;
let value: CellValue = wb.get_cell_value("Sheet1", "B3")?;

match value {
    CellValue::String(s) => println!("String: {s}"),
    CellValue::Number(n) => println!("Number: {n}"),
    CellValue::Bool(b) => println!("Bool: {b}"),
    CellValue::Date(serial) => println!("Date serial: {serial}"),
    CellValue::Formula { expr, .. } => println!("Formula: ={expr}"),
    CellValue::Error(e) => println!("Error: {e}"),
    CellValue::RichString(runs) => println!("Rich text with {} runs", runs.len()),
    CellValue::Empty => println!("Empty"),
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const value = wb.getCellValue("Sheet1", "B3");
// value: string | number | boolean | DateValue | FormulaValue | null
// A formula cell returns { type: "formula", formula, result? } with its cached result.
~~~~

#### How stored values are read

`get_cell_value`, `get_rows`, `get_cols`, the streaming reader, and the row
buffers behind `getRows`, `toJSON`, and `toCSV` share one classification, so a
cell reads identically through every API:

 -  A number cell (`t="n"`, no `t` attribute, or an unknown type) must hold a
    finite number. `NaN`, infinities, overflowing literals such as `1e999`, and
    other non-numeric text fail with an `invalid number` error. Surrounding XML
    whitespace is ignored.
 -  A shared-string cell (`t="s"`) must hold a valid index into the shared
    string table. A malformed or out-of-range index returns an error.
 -  An error cell (`t="e"`) whose text is not an Excel error token such as
    `#N/A` reads as a string.
 -  A boolean cell reads `true` for `1` or `true` in any letter case, and
    `false` otherwise.
 -  An inline string reads as its direct text followed by every rich-text run.
    Phonetic runs are excluded, and CDATA sections and character references are
    treated as ordinary text.
 -  A cached formula result follows the same rules. A cached value rejected by
    these rules reads as having no cached result.

A read that encounters a value rejected by these rules fails as a whole rather
than returning a partial or empty value.

### `set_cell_value(sheet, cell, value)` / `setCellValue(sheet, cell, value)`

Write a value to a cell. Pass `CellValue::Empty` in Rust or `null` in
TypeScript to clear the cell.

Numbers, date serials, and numeric or date cached formula results must be
finite. Passing `NaN` or an infinity returns `Error::StreamNonFiniteValue`
(`"streamed numeric values must be finite"`), the same error used by
`StreamWriter`. `set_cell_values`, `set_row_values`, `set_sheet_data`, and
buffer transfers enforce the same check. Rich-text run font sizes must be
finite and greater than `0`.

In Node.js, an object value requires an own `type` property: `"date"` with an
own `serial`, or `"formula"` with an own `formula`. Any other `type`, or a
`type` inherited from a prototype, throws instead of writing a date or formula.

**Rust:**

~~~~ rust
use sheetkit::CellValue;

wb.set_cell_value("Sheet1", "A1", CellValue::String("Hello".into()))?;
wb.set_cell_value("Sheet1", "B1", CellValue::Number(42.0))?;
wb.set_cell_value("Sheet1", "C1", CellValue::Bool(true))?;
wb.set_cell_value("Sheet1", "D1", CellValue::Empty)?;

// Date from jiff types
let date = jiff::civil::date(2025, 1, 15);
wb.set_cell_value("Sheet1", "E1", CellValue::from(date))?;

// Formula
wb.set_cell_value(
    "Sheet1",
    "F1",
    CellValue::Formula {
        expr: "SUM(A1:B1)".into(),
        result: None,
    },
)?;
~~~~

In Rust, `CellValue` implements `From<jiff::civil::Date>` and
`From<jiff::civil::DateTime>`. See
[Date conversion functions](./advanced.md#date-conversion-functions-rust-only)
for `date_to_serial`, `datetime_to_serial`, `serial_to_date`, and
`serial_to_datetime`.

**TypeScript:**

~~~~ typescript
wb.setCellValue("Sheet1", "A1", "Hello");
wb.setCellValue("Sheet1", "B1", 42);
wb.setCellValue("Sheet1", "C1", true);
wb.setCellValue("Sheet1", "D1", null); // clear cell

// Date value
wb.setCellValue("Sheet1", "E1", { type: "date", serial: 45000 });

// Formula value
wb.setCellValue("Sheet1", "F1", { type: "formula", formula: "SUM(A1:B1)" });
~~~~

> Both Rust and TypeScript fail if the sheet name does not exist or the cell
> reference is invalid.


Cell value types and rules
--------------------------

### `CellValue` type mapping

The table below maps each Rust `CellValue` variant to its TypeScript
representation across SheetKit read and write APIs.

| Rust Variant                              | TypeScript Type                      | Description                                                                                                                                                                                            |
| ----------------------------------------- | ------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `CellValue::Empty`                        | `null`                               | Empty cell                                                                                                                                                                                             |
| `CellValue::String(String)`               | `string`                             | Text value                                                                                                                                                                                             |
| `CellValue::Number(f64)`                  | `number`                             | Numeric value (integers stored as `f64`)                                                                                                                                                               |
| `CellValue::Bool(bool)`                   | `boolean`                            | Boolean value                                                                                                                                                                                          |
| `CellValue::Date(f64)`                    | `DateValue`                          | Date stored as an Excel serial number                                                                                                                                                                  |
| `CellValue::Formula { expr, result }`     | `FormulaValue` / `FormulaValueInput` | `getCellValue` returns `FormulaValue`; `getRows` adds `formula`; `SheetData` returns the expression as the cell value; `getRowsRaw` stores it in `cellStringValues`; writes accept `FormulaValueInput` |
| `CellValue::Error(String)`                | `string`                             | Error token such as `"#DIV/0!"`                                                                                                                                                                        |
| `CellValue::RichString(Vec<RichTextRun>)` | `string`                             | Rich text (returned as concatenated plain text in TypeScript)                                                                                                                                          |

### Text and error value rules

Text and XML serialization enforce the following limits and escaping rules:

 -  **Maximum text length**: Text longer than 32,767 UTF-16 code units, the unit
    of JavaScript's `string.length`, is rejected with `CellValueTooLong`
    (`cell value too long` in TypeScript). The runs of rich text count together.
    The limit applies to every write API, to `StreamWriter`, and to cached
    formula text.
 -  **Allowed error tokens**: An error value (`CellValue::Error`, or a formula
    result with `valueType: "error"`) must be one of Excel's error tokens:
    `#NULL!`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#N/A`,
    `#GETTING_DATA`, `#SPILL!`, `#CALC!`, `#FIELD!`, `#BLOCKED!`, `#UNKNOWN!`,
    `#CONNECT!`, `#BUSY!`, or `#PYTHON!`. Any other value is rejected with
    `InvalidArgument` across `set_cell_value`, `set_cell_values`,
    `set_sheet_data`, raw buffer transfer, and `StreamWriter`. Excel does not
    open a file that contains `#SPILL!`, `#CALC!`, `#FIELD!`, `#BLOCKED!`,
    `#UNKNOWN!`, `#CONNECT!`, or `#PYTHON!`, so these are stored as
    `#VALUE!`.
 -  **Cells of array formulas**: a cell that an array formula
    (Ctrl+Shift+Enter) in another cell fills cannot be written on its own
    (`InvalidArgument`). Write the first cell, which replaces the formula, or a
    batch that includes it. A write into a cell that a dynamic array fills is
    accepted and blocks the array.
 -  **Formula text**: a formula gets the form in which Excel stores it, so
    `IFS(1,2)` reads back as `_xlfn.IFS(1,2)` and `SUM (A1:A2)` as
    `SUM(A1:A2)`. See
    [Function names in the file](./formula.md#function-names-in-the-file).
 -  **Forbidden XML 1.0 characters**: XML 1.0 forbids `U+0000` through `U+001F`
    (except TAB, LF, and CR), `U+FFFE`, `U+FFFF`, and lone surrogates (which
    cannot occur in Rust strings). In cell strings, text results of formulas,
    and legacy note (comment) text, SheetKit escapes these characters using
    Excel's `_xHHHH_` notation (such as `_x0001_`) on save and decodes them on
    open. A literal `_xHHHH_` sequence in those fields is saved as
    `_x005F_xHHHH_`, matching Excel, and Excel's `_xHHHH_` escapes are decoded
    on open. In all other generated XML fields (threaded comments, defined
    names, hyperlinks, document properties, styles, charts), disallowed
    characters are stripped on save.
 -  **Whitespace preservation**: In generated XML, a carriage return in
    character data is written as `&#13;`, and a tab, line feed, or carriage
    return inside an attribute value is written as a numeric character
    reference so external XML readers preserve the stored characters. Comments,
    CDATA sections, and processing instructions pass through unchanged except
    for disallowed character removal.

### `DateValue` (TypeScript)

TypeScript exports the following types for date and cell inputs:

~~~~ typescript
interface DateValue {
  type: "date";       // always "date"
  serial: number;     // Excel serial number (1 = 1900-01-01; 60 maps to 1900-02-28)
  iso: string | null; // ISO 8601 string when converted, or null on failure
}

interface DateValueInput {
  type: "date";
  serial: number;
  iso?: string | null; // optional and ignored on write
}

interface FormulaResultValueInput {
  valueType: "empty" | "string" | "number" | "boolean" | "date" | "error" | "formula";
  value?: string;
  numberValue?: number;
  boolValue?: boolean;
  date?: DateValueInput;
}

interface FormulaValueInput {
  type: "formula";
  formula: string;
  result?: FormulaResultValueInput;
}

type CellValueInput =
  | string
  | number
  | boolean
  | DateValueInput
  | FormulaValueInput
  | null;
~~~~

Write APIs (`setCellValue`, `setCellValues`, `setRowValues`, `setSheetData`,
`fromJSON`, and `JsStreamWriter`'s `writeRow`, `writeRows`,
`writeRowWithStyle`) accept `CellValueInput`, so you can omit `iso` when
writing a date:

~~~~ typescript
wb.setCellValue("Sheet1", "A1", { type: "date", serial: 45000 });
~~~~

> A combined date-and-time serial adds the fraction of a day since midnight to
> the integer day serial (for example, `0.5` is noon). Excel's 1900 leap-year
> bug treats 1900 as a leap year: SheetKit maps serial `60` to `1900-02-28` and
> serial `61` to `1900-03-01`. Formatted text and date functions follow Excel
> instead and show serial `60` as `1900-02-29` and serial `0` as `1900-01-00`.

#### Formula value input

Native `JsStreamWriter` methods declare wider `string` types for `type` and
`valueType` (re-exported as `NativeDateValueInput`, `NativeFormulaValueInput`,
and `NativeFormulaResultValueInput`), so any `CellValueInput` is structurally
assignable to native writer inputs. At runtime, `JsStreamWriter` and `Workbook`
cell-write methods (`setCellValue`, `setCellValues`, `setRowValues`,
`setSheetData`) share one native conversion path:

 -  They validate the top-level `type` and the cached result's `valueType`.
 -  Although `FormulaResultValueInput` includes `valueType: "formula"` in its
    type union, write APIs reject nested formula results and unknown
    `valueType` strings.
 -  Each `valueType` requires its matching payload field: `"empty"` needs no
    payload, `"boolean"` requires `boolValue`, `"number"` requires
    `numberValue`, `"date"` requires `date`, and `"string"` and `"error"`
    require `value`.
 -  Native cell-write APIs read `date.serial` on cached formula dates without
    checking `date.type === "date"`, whereas `fromJSON` with
    `formulas: "allow"` enforces `date.type === "date"`.

#### Date serial and ISO formatting

Every `DateValue` returned on read (`getCellValue`, `evaluateFormula`,
`SheetData`, `toJSON`, and `formula.result.date` in `getRows`,
`getRowsIterator`, `SheetStreamReader`, and `getCols`) includes `type: "date"`,
`serial: number`, and an own `iso` property (`string | null`). Native reads and
`SheetData`/`toJSON` produce identical `iso` output:

 -  **Formatting**: Whole-day serials format as `YYYY-MM-DD`, and fractional
    serials format as `YYYY-MM-DDTHH:MM:SS` rounded to the nearest second.
    Years `10000` through `262142` include a leading `+` (for example,
    `+10000-01-01` and `+262142-12-31T23:59:59`).
 -  **Conversion failure (`iso: null`)**: Conversion fails for non-finite
    values, serials below `1` (`1900-01-01`), serials at or above `95,051,806`
    (after `262142-12-31`), and fractional times that round up to `24:00:00`.
    Invalid stored cell XML can still fail the read before ISO conversion runs.
 -  **Column vs. row iterators**: For ordinary date cells, `getCols` and
    `openSheetReader` place the serial in `numberValue` and set `value` only
    when ISO conversion succeeds. `getRows` and `getRowsIterator` return
    `numberValue` without `value`.
 -  **Writing dates**: `serial` determines the stored value and `iso` is
    optional and ignored (`JsStreamWriter` also accepts `iso: null`).
    `set_cell_value` / `setCellValue` writes a plain date as a numeric cell. A
    cell that already has a date or time number format keeps its style; any
    other cell keeps its font, fill, border, and alignment and gets number
    format 14 (`m/d/yyyy`). Batch writes (`set_cell_values`, `set_row_values`,
    `set_sheet_data`, and `set_sheet_data_buffer`) never change a style, so a
    date written to a cell without a date format reads back as a number. For
    newly written values, `StreamWriter` date cells and cached formula date
    results are written as `t="d"` (`YYYY-MM-DDTHH:MM:SS`) only when
    `floor(serial)` is in `1..=2,958,465` (years `1900` through `9999`), is not
    serial 60 (Excel's nonexistent 1900-02-29), and the rounded time is below
    `24:00:00`. Other finite date serials are written as numeric cells without
    a `t` attribute while retaining their style (`s`) and formula (`<f>`).
 -  **Existing `t="d"` cells**: Unchanged `t="d"` cells in an opened workbook
    keep `t="d"` on save instead of being converted to numbers. Non-finite date
    serials are rejected before writing (`Error::StreamNonFiniteValue`, or
    `TypeError` in `fromJSON`).

#### 1904 date system

Some workbooks count days from 1904-01-01. `date_system` / `dateSystem` on the
workbook reports which system a file uses. Date values of the API are 1900
serials in every workbook: SheetKit adds or subtracts 1,462 days when it reads
or writes a date cell of a 1904 workbook. Plain numbers are not converted, and
formulas see the stored serials, as in Excel. A time without a date, stored as
`0.5`, therefore reads as serial `1462.5`.

#### `fromJSON` date handling

`fromJSON` handles `iso` strings and formula results according to the selected
`formulas` mode:

 -  With the default `formulas: "allow"`, `fromJSON` validates cached formula
    results: any payload field (`value`, `numberValue`, `boolValue`, or `date`)
    that does not match `valueType` is rejected, `numberValue` and
    `date.serial` must be finite, cached dates require `date.type === "date"`,
    and strings must be at most 32,767 UTF-16 code units long.
 -  With `formulas: "text"`, `fromJSON` stores the formula expression as text
    without validating `result` (an own accessor property on `result` is still
    rejected).
 -  With `formulas: "reject"`, `fromJSON` rejects formula objects.
 -  For `DateValueInput`, `fromJSON` accepts an omitted, own `undefined`, or
    `null` `iso`, or a string of up to `64 bytes` in UTF-8 without validating
    ISO syntax or comparing it against `serial`. `fromJSON` does not store
    `iso`, though any supplied `iso` string counts toward
    `limits.maxRetainedBytes`.

### Date detection

Cells with built-in date number formats (IDs 14–22 and 45–47) are read as
`CellValue::Date` in Rust or `DateValue` in TypeScript. Custom number formats
containing date or time tokens (`y`, `m`, `d`, `h`, `s`) in one of the first two
sections are also detected as dates. Quoted text, padding characters, and
bracketed parts such as `[Red]` or `[$USD]` do not count, so amounts with the
format `[Red]0.00` read as numbers.


Formatting and occupancy
------------------------

### `get_cell_formatted_value(sheet, cell)` / `getCellFormattedValue(sheet, cell)`

Return the display text for a cell by applying its number format. Numeric cells
with a format style (date, percentage, thousands separator, and so on) are
rendered through that format code. Text goes through the text section of the
format code and is returned as stored when the code has none. Empty cells
return an empty string, and logical values and errors ignore the number format.
Dates of a 1904 workbook are formatted in that system.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let wb = Workbook::open("data.xlsx")?;
let formatted: String = wb.get_cell_formatted_value("Sheet1", "A1")?;
// e.g. "1,234.50" for a number with "#,##0.00" format
// e.g. "2024-12-31" for a date serial with "yyyy-mm-dd" format
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const text = wb.getCellFormattedValue("Sheet1", "A1");
// "1,234.50", "2024-12-31", "85.00%", etc.
~~~~

### `format_number(value, format_code)` / `formatNumber(value, formatCode)`

Format a numeric value using an Excel format code string without requiring a
workbook instance. Dates are 1900 serials.

**Rust:**

~~~~ rust
use sheetkit::format_number;

assert_eq!(format_number(1234.5, "#,##0.00"), "1,234.50");
assert_eq!(format_number(0.85, "0.00%"), "85.00%");
assert_eq!(format_number(45657.0, "yyyy-mm-dd"), "2024-12-31");
assert_eq!(format_number(0.5, "h:mm AM/PM"), "12:00 PM");
~~~~

**TypeScript:**

~~~~ typescript
import { formatNumber } from "@sheetkit/node";

formatNumber(1234.5, "#,##0.00");   // "1,234.50"
formatNumber(0.85, "0.00%");        // "85.00%"
formatNumber(45657, "yyyy-mm-dd");  // "2024-12-31"
formatNumber(0.5, "h:mm AM/PM");    // "12:00 PM"
~~~~

The table below lists the Excel format features supported by `format_number` /
`formatNumber`.

| Feature             | Examples                             | Description                                                                         |
| ------------------- | ------------------------------------ | ----------------------------------------------------------------------------------- |
| General             | `General`                            | Default display format                                                              |
| Integer / Decimal   | `0`, `0.00`, `#,##0.00`              | Digit placeholders with optional thousands separator                                |
| Percentage          | `0%`, `0.00%`                        | Multiplies by 100 and appends `%`                                                   |
| Scientific          | `0.00E+00`                           | Exponential notation; exponents are multiples of the number of integer placeholders |
| Date                | `m/d/yyyy`, `yyyy-mm-dd`, `d-mmm-yy` | Date from an Excel serial number                                                    |
| Time                | `h:mm`, `h:mm:ss`, `h:mm AM/PM`      | Time from a fractional day                                                          |
| Date + Time         | `m/d/yyyy h:mm`                      | Combined date and time                                                              |
| Fractions           | `# ?/?`, `# ??/??`                   | Fractional representation, padded with spaces to the width of the placeholders      |
| Multi-section       | `pos;neg;zero;text`                  | Up to four sections separated by `;`                                                |
| Color codes         | `[Red]0.00`, `[Color11]0`            | Color tags are parsed and stripped                                                  |
| Currency and locale | `[$$-409]#,##0.00`                   | The currency text is shown; the locale is ignored                                   |
| Elapsed time        | `[h]:mm`, `[mm]:ss`                  | Hours, minutes, or seconds beyond one day or hour                                   |
| Text section        | `0;-0;0;"<"@">"`, `"x: "@`           | Applied to text; `@` stands for the text                                            |
| Literal text        | `"text"`, `\x`                       | Quoted strings and escaped characters, kept at their position                       |

The text section is the fourth section, or the last one when it contains `@`.
`@` stands for the text: `"x: "@` shows `abc` as `x: abc`, and `0.00;;;` hides
it. A number under a code with only a text section is shown alone: 5 with
`"x: "@` is `5`. The built-in accounting formats 41 to 44 put a space on each
side of text.

Digits fill their placeholders from the right, `0` pads with zeros, `?` pads
with spaces, and `#` drops insignificant zeros. The decimal point of the code
is always shown, so 1 with `0.##` is `1.`. Values are rounded at 15 significant
digits, and `General` uses at most 11 characters. East Asian digit shapes
(`[DBNum1]`) and era years are not interpreted, and month and weekday names are
English.

A format code longer than `4,096 bytes` is not interpreted and falls back to
`General`. The same limit applies to `get_cell_formatted_value` /
`getCellFormattedValue`. The `TEXT` function returns `#VALUE!` for a code of
more than 255 UTF-16 code units, as in Excel.

#### Codes that Excel cannot open

Excel reports a workbook as damaged when it contains a code that it cannot read.
`add_style` / `addStyle` and the styles of conditional formats return
`InvalidArgument` for such a code. `format_number`, `TEXT`, and opened files
accept it. Only the first 255 UTF-16 code units of a code are checked, because
Excel drops the rest. The check covers the codes that Excel 16.118 refused:

 -  more than four sections, digit or date placeholders in the fourth section,
    or a condition after the second section;
 -  `@` before the last section or together with other placeholders, digits
    together with date parts or `General`, and more than 32 `@`;
 -  a `/` that is not between two numbers, a fraction with a decimal point, an
    exponent without digits on both sides, more than three decimals of a second,
    or two elapsed times in one section;
 -  a quotation mark or bracket that is not closed, an unknown name in brackets,
    two colors in one section, or an unquoted `n`;
 -  too much literal text. Excel limits the text and not the length of the code:
    a code can hold 122 quoted characters or 82 characters escaped with `\`, and
    1,000 digit placeholders are accepted.

### `builtin_format_code(id)` / `builtinFormatCode(id)`

Look up the format code string for a built-in number format ID (`0`–`49`).
Returns `None` in Rust or `null` in TypeScript for unrecognized IDs.

**Rust:**

~~~~ rust
use sheetkit::builtin_format_code;

assert_eq!(builtin_format_code(0), Some("General"));
assert_eq!(builtin_format_code(14), Some("m/d/yyyy"));
assert_eq!(builtin_format_code(100), None);
~~~~

**TypeScript:**

~~~~ typescript
import { builtinFormatCode } from "@sheetkit/node";

builtinFormatCode(0);   // "General"
builtinFormatCode(14);  // "m/d/yyyy"
builtinFormatCode(100); // null
~~~~

### `get_occupied_cells(sheet)` (Rust only)

Return `(col, row)` coordinate pairs for every non-empty cell in a sheet. Both
values are 1-based, letting you iterate over populated cells without scanning
the full grid.

~~~~ rust
let cells = wb.get_occupied_cells("Sheet1")?;
for (col, row) in &cells {
    println!("Cell at col {col}, row {row}");
}
~~~~
