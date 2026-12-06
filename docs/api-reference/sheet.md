Sheet management
================

Create, delete, rename, copy, list, and activate sheets in a workbook.

### `new_sheet(name)` / `newSheet(name)`

Create a new empty sheet and return its 0-based index. Returns an error if
`name` violates Excel sheet-name rules or already exists (matched
case-insensitively).

**Rust:**

~~~~ rust
let index: usize = wb.new_sheet("Sales")?;
~~~~

**TypeScript:**

~~~~ typescript
const index: number = wb.newSheet("Sales");
~~~~

### `delete_sheet(name)` / `deleteSheet(name)`

Delete a sheet by name. Returns an error if the sheet does not exist, if it is
the last remaining sheet (a workbook must always have at least one sheet), or
if the sheet has pivot table or slicer relationships.

**Rust:**

~~~~ rust
wb.delete_sheet("Sheet2")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteSheet("Sheet2");
~~~~

### `set_sheet_name(old, new)` / `setSheetName(old, new)`

Rename an existing sheet. Returns an error if `old` does not exist, or if `new`
violates sheet-name rules or already exists.

**Rust:**

~~~~ rust
wb.set_sheet_name("Sheet1", "Summary")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setSheetName("Sheet1", "Summary");
~~~~

### `copy_sheet(src, dst)` / `copySheet(src, dst)`

Copy `src` into a new sheet named `dst` and return the new sheet's 0-based
index. Returns an error if `src` does not exist, or if `dst` violates
sheet-name rules or already exists.

**Rust:**

~~~~ rust
let index: usize = wb.copy_sheet("Sheet1", "Sheet1_Copy")?;
~~~~

**TypeScript:**

~~~~ typescript
const index: number = wb.copySheet("Sheet1", "Sheet1_Copy");
~~~~

### `get_sheet_index(name)` / `getSheetIndex(name)`

Return the 0-based index of a sheet by name, or `None` / `null` if not found.

**Rust:**

~~~~ rust
let idx: Option<usize> = wb.get_sheet_index("Sales");
~~~~

**TypeScript:**

~~~~ typescript
const idx: number | null = wb.getSheetIndex("Sales");
~~~~

### `get_active_sheet()` / `getActiveSheet()`

Return the name of the currently active sheet.

**Rust:**

~~~~ rust
let name: &str = wb.get_active_sheet();
~~~~

**TypeScript:**

~~~~ typescript
const name: string = wb.getActiveSheet();
~~~~

### `set_active_sheet(name)` / `setActiveSheet(name)`

Set the active sheet by name. Returns an error if the sheet does not exist.

**Rust:**

~~~~ rust
wb.set_active_sheet("Sales")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setActiveSheet("Sales");
~~~~

### Sheet name rules

Every sheet name must satisfy these Excel constraints:

 -  Must be non-empty.
 -  Must be at most 31 characters.
 -  Must not contain `: \ / ? * [ ]` or XML control characters.
 -  Must not start or end with a single quote (`'`).
