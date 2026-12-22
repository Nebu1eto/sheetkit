CLI Tool
========

SheetKit includes a command-line tool for inspecting, editing, and converting
Excel (`.xlsx`) files directly from the terminal without writing application
code.


Installation
------------

Install the binary from source with the `cli` feature enabled:

~~~~ bash
cargo install sheetkit --features cli
~~~~

You can also build the release binary locally in the repository:

~~~~ bash
cargo build --release --package sheetkit --features cli
~~~~

This creates the binary at `target/release/sheetkit`.


Commands
--------

All subcommands accept the global `--trusted` flag (described in
[Trusted input](#trusted-input)).

### info

Show workbook metadata, including sheet names, the active sheet, and document
properties.

~~~~ bash
sheetkit info report.xlsx
~~~~

Example output:

~~~~ text
File: report.xlsx
Sheets: 3
  1: Summary (active)
  2: Data
  3: Charts
Creator: John Smith
Modified: 2025-01-15T10:30:00Z
~~~~

The `info` subcommand accepts the following option:

| Flag             | Short | Description                               |
| ---------------- | ----- | ----------------------------------------- |
| `--format <fmt>` | `-f`  | Output format: `text` (default) or `json` |

### sheets

List all sheet names in the workbook, one per line.

~~~~ bash
sheetkit sheets report.xlsx
~~~~

Example output:

~~~~ text
Summary
Data
Charts
~~~~

Read lines with `IFS=` and `read -r` so sheet names containing spaces stay
intact in shell scripts, or pass `--format json` to parse names with a JSON
tool such as `jq`:

~~~~ bash
while IFS= read -r sheet; do
  sheetkit convert report.xlsx -f csv -o "${sheet}.csv" --sheet "$sheet"
done < <(sheetkit sheets report.xlsx)
~~~~

The `sheets` subcommand accepts the following option:

| Flag             | Short | Description                               |
| ---------------- | ----- | ----------------------------------------- |
| `--format <fmt>` | `-f`  | Output format: `text` (default) or `json` |

### read

Read and print sheet data. By default, `read` prints the active sheet as a
tab-separated table.

~~~~ bash
# Read the active sheet as a table
sheetkit read report.xlsx

# Read a specific sheet
sheetkit read report.xlsx --sheet Data

# Output as CSV
sheetkit read report.xlsx --format csv

# Output as JSON
sheetkit read report.xlsx --format json
~~~~

The `read` subcommand accepts the following options:

| Flag                            | Short | Description                                                                                                                 |
| ------------------------------- | ----- | --------------------------------------------------------------------------------------------------------------------------- |
| `--sheet <name>`                | `-s`  | Sheet to read (default: active sheet)                                                                                       |
| `--format <fmt>`                | `-f`  | Output format: `table` (default), `csv`, or `json`                                                                          |
| `--csv-formula-policy <policy>` | —     | CSV formula handling: `spreadsheet-safe` (default, neutralizes formula-capable text) or `raw-exchange` (preserves raw text) |

CSV written to a pipe or file is byte-exact. When stdout is an interactive
terminal, `--format csv` escapes terminal control characters inside the CSV so
cell text cannot inject terminal sequences. Specifically, it escapes C0
controls other than the LF record separator, DEL, C1 controls, and the
bidirectional and invisible format characters listed below. Escaped CSV output
keeps the 64 MiB limit and stops with an error beyond that. Redirect stdout or
use `convert` when you need exact bytes.

Human-readable output (`info`, `sheets`, `get`, `read` tables, and error
messages) escapes control characters as `\xNN` and invisible or bidirectional
format characters as `\u{XXXX}` so text cannot be reordered or hidden on
screen. This applies to U+061C, U+200B, U+200E, U+200F, U+202A–U+202E,
U+2060–U+2064, U+2066–U+2069, and U+FEFF. JSON output writes these characters
as `\uXXXX` escapes, which parse back to the original text.

### get

Read a single cell value.

~~~~ bash
sheetkit get report.xlsx Sheet1 A1
~~~~

This command prints the cell value to stdout and produces no output for empty
cells. Integers appear without trailing zeros, and booleans appear as `TRUE` or
`FALSE`.

The `get` subcommand accepts the following option:

| Flag             | Short | Description                               |
| ---------------- | ----- | ----------------------------------------- |
| `--format <fmt>` | `-f`  | Output format: `text` (default) or `json` |

### set

Set a cell value and save the result to a new file.

~~~~ bash
sheetkit set report.xlsx Sheet1 A1 "New Title" -o updated.xlsx
~~~~

`set` infers the cell type from the input string:

 -  `TRUE` and `FALSE` (case-insensitive) become booleans.
 -  Finite numbers, including negative ones, become numeric values.
 -  Any other input becomes a string, including `NaN`, `inf`, and numbers that
    are too large, such as `1e999`.

A value that starts with `-` and is not a plain negative number (such as `-.5`,
`-1e-5`, or `-draft`) would be read as an option. Put it last, after `--`:

~~~~ bash
sheetkit set report.xlsx Sheet1 B2 -5 -o updated.xlsx
sheetkit set report.xlsx Sheet1 B3 -o updated.xlsx -- -draft
~~~~

The `set` subcommand accepts the following option:

| Flag              | Short | Description                 |
| ----------------- | ----- | --------------------------- |
| `--output <path>` | `-o`  | Output file path (required) |

### convert

Convert a sheet to another format.

~~~~ bash
# Convert active sheet to CSV
sheetkit convert report.xlsx -f csv -o output.csv

# Convert a specific sheet
sheetkit convert report.xlsx -f csv -o data.csv --sheet Data
~~~~

The `convert` subcommand accepts the following options:

| Flag                            | Short | Description                                                                                                                 |
| ------------------------------- | ----- | --------------------------------------------------------------------------------------------------------------------------- |
| `--format <fmt>`                | `-f`  | Target format: `csv` (required)                                                                                             |
| `--output <path>`               | `-o`  | Output file path (required)                                                                                                 |
| `--sheet <name>`                | `-s`  | Sheet to convert (default: active sheet)                                                                                    |
| `--csv-formula-policy <policy>` | —     | CSV formula handling: `spreadsheet-safe` (default, neutralizes formula-capable text) or `raw-exchange` (preserves raw text) |

`convert` writes its output the way `set` saves a workbook: through a temporary
file that replaces the output at the end, so a failed run leaves an existing
file intact. A new file gets the permissions of your umask, and an existing
file keeps its own. If the output is a symbolic link, the file it points to is
replaced, provided it has the same extension. An output path that names the
input file is an error.


Trusted input
-------------

Every command opens its input file as untrusted, applying SheetKit's finite
default limits. For a large file from a trusted source, pass the global
`--trusted` flag before or after the subcommand:

~~~~ bash
sheetkit --trusted info big-export.xlsx
sheetkit convert big-export.xlsx -f csv -o big-export.csv --trusted
~~~~

The global flag works across all subcommands:

| Flag        | Description                                                                                      |
| ----------- | ------------------------------------------------------------------------------------------------ |
| `--trusted` | Treat the input file as coming from a trusted source and lift SheetKit's default quantity limits |

 -  `--trusted` applies to `info`, `sheets`, `read`, `get`, `set`, and
    `convert`.
 -  `read` and `get` keep the 64 MiB output cap even under `--trusted` because
    they write to a terminal or pipe.
 -  `convert` removes the CSV output size cap under `--trusted`, and `set`
    saves under trusted save limits.
 -  When an untrusted command hits a limit that `--trusted` lifts, stderr
    prints the error (ending with the
    [trust hint](./trust-levels.md#the-error-hint) for SheetKit defaults),
    followed by this line:

~~~~ text
hint: if the file comes from a trusted source, rerun with --trusted
~~~~

This line is omitted when the command hits a limit that `--trusted` keeps, such
as the 64 MiB output cap of `read` and `get`. See
[Trust Levels](./trust-levels.md) for the full list of lifted and retained
checks.


Exit codes
----------

The CLI exits with one of the following status codes:

| Code | Meaning                                                                                                |
| ---- | ------------------------------------------------------------------------------------------------------ |
| `0`  | Success                                                                                                |
| `1`  | Error (invalid file, missing sheet, invalid cell reference, refused output path, and similar failures) |
| `2`  | Wrong usage: unknown command or option, missing argument, or no arguments at all                       |

Error messages are written to stderr. A command whose output pipe is closed
early, as in `sheetkit read data.xlsx | head -5`, exits with `0` and prints no
error.


Examples
--------

The examples below demonstrate common CLI workflows:

~~~~ bash
# Quick inspection of an unknown spreadsheet
sheetkit info data.xlsx
sheetkit sheets data.xlsx
sheetkit read data.xlsx | head -5

# Extract a specific value for use in a script
total=$(sheetkit get data.xlsx Summary B10)
echo "Total: $total"

# Update a cell and export to CSV
sheetkit set template.xlsx Report A1 "Q4 2025" -o report.xlsx
sheetkit convert report.xlsx -f csv -o report.csv

# Export all sheets to CSV safely, preserving spaces in sheet names
while IFS= read -r sheet; do
  sheetkit convert workbook.xlsx -f csv -o "${sheet}.csv" --sheet "$sheet"
done < <(sheetkit sheets workbook.xlsx)
~~~~
