Error reference
===============

Fallible operations return `Result<T, Error>` in Rust using `sheetkit::Error`.
In TypeScript, resource-limit failures throw a typed `ResourceLimitError`
checked with `isResourceLimitError`, while all other failures throw a standard
`Error` carrying the Rust message.


Rust `Error` enum
-----------------

`sheetkit::Error` defines 50 variants. Caller-supplied values echoed in error
messages are truncated at 64 characters (`MAX_ECHOED_CHARS`) with control
characters escaped as `\u{..}`.

`Error::code()` returns `"resource_limit_exceeded"` for `ResourceLimitExceeded`
and `"sheetkit_error"` for all other variants.

### Cell and reference errors

These variants cover invalid A1 coordinates, range syntax, merge ranges, and
cell text length limits.

| Variant                              | Message                                                              | Description                           |
| ------------------------------------ | -------------------------------------------------------------------- | ------------------------------------- |
| `InvalidCellReference(String)`       | `invalid cell reference: {0}`                                        | Invalid A1-style cell reference       |
| `InvalidRowNumber(u32)`              | `invalid row number: {0}`                                            | Row number outside `1..=1,048,576`    |
| `InvalidColumnNumber(u32)`           | `invalid column number: {0}`                                         | Column number outside `1..=16,384`    |
| `InvalidReference { reference }`     | `invalid reference: {reference}`                                     | Invalid cell range (`sqref`)          |
| `InvalidMergeCellReference(String)`  | `invalid merge cell reference: {0}`                                  | Malformed merge range string          |
| `MergeCellOverlap { new, existing }` | `merge cell range '{new}' overlaps with existing range '{existing}'` | Overlapping merge cell ranges         |
| `MergeCellNotFound(String)`          | `merge cell range '{0}' not found`                                   | Specified merge range does not exist  |
| `CellValueTooLong { length, max }`   | `cell value too long: {length} characters (max {max})`               | Text exceeds 32,767 UTF-16 code units |

### Sheet and workbook errors

These variants cover missing or duplicate sheets, invalid arguments, and
unclassified internal failures.

| Variant                       | Message                         | Description                                                                         |
| ----------------------------- | ------------------------------- | ----------------------------------------------------------------------------------- |
| `SheetNotFound { name }`      | `sheet '{name}' does not exist` | Named sheet does not exist in workbook                                              |
| `SheetAlreadyExists { name }` | `sheet '{name}' already exists` | Duplicate sheet name                                                                |
| `InvalidSheetName(String)`    | `invalid sheet name: {0}`       | Sheet name violates Excel naming rules                                              |
| `InvalidArgument(String)`     | `invalid argument: {0}`         | Invalid argument or configuration value, or an operation the sheet does not support |
| `Internal(String)`            | `internal error: {0}`           | Unclassified internal error                                                         |

### I/O and XML errors

These variants cover filesystem, ZIP container, XML parsing, and file extension
errors.

| Variant                            | Message                           | Description                                                                                                       |
| ---------------------------------- | --------------------------------- | ----------------------------------------------------------------------------------------------------------------- |
| `Io(std::io::Error)`               | `I/O error: {0}`                  | Underlying OS I/O failure                                                                                         |
| `Zip(String)`                      | `ZIP error: {0}`                  | ZIP archive read or write error, a missing required part, or a file that is not an OOXML package (such as `.xls`) |
| `XmlParse(String)`                 | `XML parse error: {0}`            | Malformed XML input                                                                                               |
| `XmlDeserialize(String)`           | `XML deserialization error: {0}`  | XML fails schema deserialization                                                                                  |
| `UnsupportedFileExtension(String)` | `unsupported file extension: {0}` | Extension is not `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, or `.xlam`                                                   |

### Style and limit errors

These variants cover stylesheet lookups, style count caps, row heights, column
widths, and outline depth limits.

| Variant                               | Message                                       | Description                                                                      |
| ------------------------------------- | --------------------------------------------- | -------------------------------------------------------------------------------- |
| `StyleNotFound { id }`                | `style not found: {id}`                       | Style ID absent from stylesheet                                                  |
| `CellStylesExceeded { max }`          | `cell styles exceeded maximum ({max})`        | Registered styles exceed limit (or > 130,860 scanned entries on untrusted files) |
| `ColumnWidthExceeded { width, max }`  | `column width {width} exceeds maximum {max}`  | Width outside `0.0..=255.0` (including `NaN` and infinities)                     |
| `RowHeightExceeded { height, max }`   | `row height {height} exceeds maximum {max}`   | Row height exceeds 409                                                           |
| `OutlineLevelExceeded { level, max }` | `outline level {level} exceeds maximum {max}` | Outline level exceeds 7                                                          |

### Stream writer errors

These variants enforce `StreamWriter` ordering, lifecycle state, and finite
numeric input.

| Variant                           | Message                                                                   | Description                                             |
| --------------------------------- | ------------------------------------------------------------------------- | ------------------------------------------------------- |
| `StreamRowAlreadyWritten { row }` | `row {row} has already been written (must write rows in ascending order)` | Non-ascending row index passed to `StreamWriter`        |
| `StreamAlreadyFinished`           | `stream writer already finished`                                          | Operation called after finalizing `StreamWriter`        |
| `StreamedSheetMutation { sheet }` | `cannot mutate streamed sheet '{sheet}' with random-access operations`    | Random-access mutation attempted on a streamed sheet    |
| `StreamNonFiniteValue`            | `streamed numeric values must be finite`                                  | `NaN` or infinite number/date serial passed to a writer |
| `StreamColumnsAfterRows`          | `cannot set column width after rows have been written`                    | Column configuration called after writing rows          |

### Formula errors

These variants cover formula parsing, dependency cycles, and evaluation
failures. Failures that Excel shows in a cell, such as an unknown function or a
wrong number of arguments, are not errors of `evaluate_formula`: it returns
them as `CellValue::Error`. The last three variants mainly reach code that calls
the formula engine directly.

| Variant                                 | Message                                                   | Description                                      |
| --------------------------------------- | --------------------------------------------------------- | ------------------------------------------------ |
| `CircularReference { cell }`            | `circular reference detected at {cell}`                   | Dependency cycle detected in `calculate_all`     |
| `UnknownFunction { name }`              | `unknown function: {name}`                                | Unrecognized Excel function name                 |
| `WrongArgCount { name, expected, got }` | `function {name} expects {expected} arguments, got {got}` | Incorrect number of arguments passed to function |
| `FormulaError(String)`                  | `formula evaluation error: {0}`                           | General formula parse or evaluation error        |

### Data feature errors

These variants cover defined names, tables, pivot tables, slicers, threaded
comments, charts, and images.

| Variant                                 | Message                                                | Description                              |
| --------------------------------------- | ------------------------------------------------------ | ---------------------------------------- |
| `InvalidDefinedName(String)`            | `invalid defined name: {0}`                            | Defined name violates Excel naming rules |
| `DefinedNameNotFound { name }`          | `defined name '{name}' not found`                      | Named range does not exist               |
| `PivotTableNotFound { name }`           | `pivot table '{name}' not found`                       | Pivot table does not exist               |
| `PivotTableAlreadyExists { name }`      | `pivot table '{name}' already exists`                  | Duplicate pivot table name               |
| `TableNotFound { name }`                | `table '{name}' not found`                             | Table does not exist                     |
| `TableAlreadyExists { name }`           | `table '{name}' already exists`                        | Duplicate table name                     |
| `TableColumnNotFound { table, column }` | `column '{column}' not found in table '{table}'`       | Column absent from target table          |
| `InvalidSourceRange(String)`            | `invalid source range: {0}`                            | Invalid pivot table source range         |
| `SlicerNotFound { name }`               | `slicer '{name}' not found`                            | Slicer does not exist                    |
| `SlicerAlreadyExists { name }`          | `slicer '{name}' already exists`                       | Duplicate slicer name                    |
| `ThreadedCommentNotFound { id }`        | `threaded comment '{id}' not found`                    | Threaded comment ID does not exist       |
| `ChartNotFound { sheet, cell }`         | `no chart found at cell '{cell}' on sheet '{sheet}'`   | No chart anchored at target cell         |
| `PictureNotFound { sheet, cell }`       | `no picture found at cell '{cell}' on sheet '{sheet}'` | No image anchored at target cell         |
| `UnsupportedImageFormat { format }`     | `unsupported image format: {format}`                   | Image format not supported               |

### Encryption errors

These variants cover password-protected and encrypted OOXML packages.

| Variant                         | Message                                | Description                              |
| ------------------------------- | -------------------------------------- | ---------------------------------------- |
| `FileEncrypted`                 | `file is encrypted, password required` | Encrypted file opened without a password |
| `IncorrectPassword`             | `incorrect password`                   | Decryption password is wrong             |
| `UnsupportedEncryption(String)` | `unsupported encryption method: {0}`   | Unrecognized encryption scheme           |

### Resource limit errors

`ResourceLimitExceeded(ResourceLimitError)` reports any finite archive, XML,
formula, traversal, rendering, export, encryption, macro, or streaming budget
exhaustion.

| Variant                                     | Message                                                                                              | Description                                                                           |
| ------------------------------------------- | ---------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------- |
| `ResourceLimitExceeded(ResourceLimitError)` | `resource limit exceeded: operation=... category=... dimension=... limit=... observed=... stage=...` | Finite resource budget exhausted (`stage=...` is omitted when the error has no stage) |

When the exceeded limit equals an untrusted default that `Trust::Trusted`
lifts, the message ends with the
[trust hint](../guide/trust-levels.md#the-error-hint) and
`ResourceLimitError::suggests_trust()` returns `true` in Rust.

Inspect structured fields in Rust via `error.resource_metadata()`:

~~~~ rust
use sheetkit::{Error, Workbook};

match Workbook::open("upload.xlsx") {
    Ok(wb) => {
        // Process workbook
    }
    Err(Error::ResourceLimitExceeded(details)) => {
        eprintln!(
            "Limit hit in {} ({}): {} > {} (suggests_trust={})",
            details.operation_code(),
            details.dimension_code(),
            details.observed(),
            details.limit(),
            details.suggests_trust(),
        );
    }
    Err(err) => return Err(err),
}
~~~~


TypeScript error handling
-------------------------

In TypeScript, resource-limit failures throw a `ResourceLimitError` object
carrying typed metadata fields, whereas all other failures throw a standard
`Error` whose `message` matches the Rust `Error` message.

### `ResourceLimitError` and `isResourceLimitError`

Use the `isResourceLimitError(error)` type guard instead of parsing error
strings to detect resource exhaustion across both synchronous and async methods.

| Property    | Type                        | Description                                                                           |
| ----------- | --------------------------- | ------------------------------------------------------------------------------------- |
| `code`      | `'resource_limit_exceeded'` | Constant error code identifying resource-limit failures                               |
| `operation` | `ResourceOperation`         | Operation code (`'workbook_open'`, `'formula_calculate'`, `'export'`, etc.)           |
| `category`  | `ResourceCategory`          | Subsystem code (`'archive'`, `'xml'`, `'formula'`, `'output'`, etc.)                  |
| `dimension` | `ResourceDimension`         | Exhausted dimension (`'entry_count'`, `'retained_bytes'`, `'output_bytes'`, etc.)     |
| `limit`     | `bigint`                    | Configured limit as an unsigned integer                                               |
| `observed`  | `bigint`                    | Observed count or byte size that exceeded `limit`                                     |
| `stage`     | `ResourceStage \| null`     | Processing stage (`'inspect'`, `'parse'`, `'calculate'`, etc.), or `null` when absent |

The example below catches `ResourceLimitError` with `isResourceLimitError` and
falls back to message matching for other `Error` values:

~~~~ typescript
import { isResourceLimitError, Workbook } from "@sheetkit/node";

try {
  const wb = await Workbook.open("upload.xlsx");
  wb.getCellValue("Missing", "A1");
} catch (error) {
  if (isResourceLimitError(error)) {
    console.error(
      `Resource limit exceeded during ${error.operation} (${error.dimension}): ` +
        `${error.observed} > ${error.limit} (stage=${error.stage})`,
    );
  } else if (error instanceof Error && error.message.includes("does not exist")) {
    console.error("Sheet not found:", error.message);
  } else {
    throw error;
  }
}
~~~~
