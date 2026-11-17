# CLI Tool

SheetKit includes a command-line tool for working with Excel (.xlsx) files directly from the terminal. The CLI provides quick access to common workbook operations without writing code.

## Installation

Build from source with the `cli` feature:

```bash
cargo install sheetkit --features cli
```

Or build locally:

```bash
cargo build --release --package sheetkit --features cli
```

The binary will be at `target/release/sheetkit`.

## Commands

### info

Show workbook information including sheet names, active sheet, and document properties.

```bash
sheetkit info report.xlsx
```

Example output:

```
File: report.xlsx
Sheets: 3
  1: Summary (active)
  2: Data
  3: Charts
Creator: John Smith
Modified: 2025-01-15T10:30:00Z
```

### sheets

List all sheet names in the workbook, one per line.

```bash
sheetkit sheets report.xlsx
```

Example output:

```
Summary
Data
Charts
```

This is useful for scripting:

```bash
for sheet in $(sheetkit sheets report.xlsx); do
  sheetkit convert report.xlsx -f csv -o "${sheet}.csv" --sheet "$sheet"
done
```

### read

Read and display sheet data. Defaults to the active sheet with tab-separated output.

```bash
# Read the active sheet as a table
sheetkit read report.xlsx

# Read a specific sheet
sheetkit read report.xlsx --sheet Data

# Output as CSV
sheetkit read report.xlsx --format csv
```

Options:

| Flag | Short | Description |
|------|-------|-------------|
| `--sheet <name>` | `-s` | Sheet to read (default: active sheet) |
| `--format <fmt>` | `-f` | Output format: `table` (default), `csv`, or `json` |

CSV written to a pipe or file is byte-exact. When stdout is an interactive terminal, `--format csv` escapes terminal control characters inside the CSV (C0 controls other than the LF record separator, DEL, C1 controls, and the bidirectional and invisible format characters listed below) so cell text cannot drive the terminal. The escaped output is limited to 64 MiB, like other CSV output, and stops with an error beyond that. Redirect the output or use `convert` to get the exact bytes.

Human-readable output (`info`, `sheets`, `get`, `read` tables, and error messages) shows control characters as `\xNN` and the Unicode bidirectional and invisible format characters U+061C, U+200B, U+200E, U+200F, U+202A to U+202E, U+2060 to U+2064, U+2066 to U+2069, and U+FEFF as `\u{XXXX}`, so text cannot be reordered or hidden on screen. JSON output writes these characters as `\uXXXX` escapes, which parse back to the original text.

### get

Get a single cell value.

```bash
sheetkit get report.xlsx Sheet1 A1
```

Returns the cell value to stdout. Empty cells produce no output. Numeric values are displayed without trailing zeros for integers. Boolean values are displayed as `TRUE` or `FALSE`.

### set

Set a cell value and save to a new file.

```bash
sheetkit set report.xlsx Sheet1 A1 "New Title" -o updated.xlsx
```

The value is automatically interpreted:

- `TRUE` / `FALSE` (case-insensitive) are stored as booleans.
- Valid numbers are stored as numeric values.
- Everything else is stored as a string.

Options:

| Flag | Short | Description |
|------|-------|-------------|
| `--output <path>` | `-o` | Output file path (required) |

### convert

Convert a sheet to another format.

```bash
# Convert active sheet to CSV
sheetkit convert report.xlsx -f csv -o output.csv

# Convert a specific sheet
sheetkit convert report.xlsx -f csv -o data.csv --sheet Data
```

Options:

| Flag | Short | Description |
| ------ | ------- | ------------- |
| `--format <fmt>` | `-f` | Target format: `csv` (required) |
| `--output <path>` | `-o` | Output file path (required) |
| `--sheet <name>` | `-s` | Sheet to convert (default: active sheet) |

## Trusted input

Every command opens its input file as untrusted, with SheetKit's default limits. For a file from a trusted source, pass the global `--trusted` flag, before or after the subcommand:

```bash
sheetkit --trusted info big-export.xlsx
sheetkit convert big-export.xlsx -f csv -o big-export.csv --trusted
```

| Flag | Description |
|------|-------------|
| `--trusted` | Treat the input file as coming from a trusted source and lift SheetKit's default quantity limits |

`--trusted` applies to `info`, `sheets`, `read`, `get`, `set`, and `convert`. With it, `set` saves under the trusted save limits, and `convert` writes CSV with no output limit. `read` and `get` keep the 64 MiB cap on what they print, because their output goes to a terminal or pipe.

When an untrusted command fails on a limit that `--trusted` would lift, stderr shows the error (for SheetKit's default limits it ends with the [trust hint](./trust-levels.md#the-error-hint)), followed by:

```text
hint: if the file comes from a trusted source, rerun with --trusted
```

The line is not printed when the limit is one that `--trusted` keeps, such as the output cap of `read` and `get`.

## Exit Codes

| Code | Meaning |
|------|---------|
| 0 | Success |
| 1 | Error (invalid file, missing sheet, bad cell reference, etc.) |

Error messages are printed to stderr.

## Examples

```bash
# Quick inspection of an unknown spreadsheet
sheetkit info data.xlsx
sheetkit sheets data.xlsx
sheetkit read data.xlsx | head -5

# Extract a specific value for use in a script
total=$(sheetkit get data.xlsx Summary B10)
echo "Total: $total"

# Batch update a cell and export
sheetkit set template.xlsx Report A1 "Q4 2025" -o report.xlsx
sheetkit convert report.xlsx -f csv -o report.csv

# Export all sheets to CSV
for sheet in $(sheetkit sheets workbook.xlsx); do
  sheetkit convert workbook.xlsx -f csv -o "${sheet}.csv" --sheet "$sheet"
done
```
