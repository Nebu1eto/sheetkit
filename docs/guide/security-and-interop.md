Security and interoperability
=============================

SheetKit supports workbook and sheet protection, ECMA-376 file encryption, raw
ZIP-part preservation on round-trip, and read-only VBA macro extraction. For
full method signatures and limits, see the
[Security and Protection API](../api-reference/security-and-protection.md) and
[Trust Levels](./trust-levels.md).


Workbook protection
-------------------

Workbook protection prevents users from adding, deleting, or renaming sheets
(`lock_structure` / `lockStructure`) and can optionally lock window layout or
revision tracking.

An optional password uses Excel's legacy 16-bit XOR hash
(`legacy_password_hash`). That mechanism only deters casual UI edits and does
not provide cryptographic confidentiality; use
[File encryption](#file-encryption) when you need to protect file contents.

The following Rust example locks workbook structure, checks the protection
state, and removes protection:

~~~~ rust
use sheetkit::{Workbook, WorkbookProtectionConfig};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // Protect workbook structure
    wb.protect_workbook(WorkbookProtectionConfig {
        password: Some("secret".into()),
        lock_structure: true,
        lock_windows: false,
        lock_revision: false,
    });

    let is_protected: bool = wb.is_workbook_protected();
    assert!(is_protected);

    wb.unprotect_workbook();
    wb.save("protected_workbook.xlsx")?;
    Ok(())
}
~~~~

The TypeScript example applies the same workbook protection settings in Node.js:

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.protectWorkbook({
  password: 'secret',
  lockStructure: true,
  lockWindows: false,
  lockRevision: false,
});

const isProtected: boolean = wb.isWorkbookProtected();
console.log('Protected:', isProtected);

wb.unprotectWorkbook();
await wb.save('protected_workbook.xlsx');
~~~~


Sheet protection
----------------

Sheet protection restricts cell-level editing actions on an individual
worksheet, including formatting, inserting or deleting rows and columns,
sorting, auto-filtering, and using pivot tables. Like workbook protection, the
optional password uses Excel's legacy hash rather than cryptographic security.

The following Rust example protects `"Sheet1"` while allowing sorting and
auto-filtering:

~~~~ rust
use sheetkit::sheet::SheetProtectionConfig;
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    wb.protect_sheet(
        "Sheet1",
        SheetProtectionConfig {
            password: Some("secret".into()),
            sort: true,
            auto_filter: true,
            ..Default::default()
        },
    )?;

    let is_protected: bool = wb.is_sheet_protected("Sheet1")?;
    assert!(is_protected);

    wb.unprotect_sheet("Sheet1")?;
    Ok(())
}
~~~~

The TypeScript example configures the same sheet permissions in Node.js:

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.protectSheet('Sheet1', {
  password: 'secret',
  sort: true,
  autoFilter: true,
});

const isProtected: boolean = wb.isSheetProtected('Sheet1');
console.log('Sheet protected:', isProtected);

wb.unprotectSheet('Sheet1');
~~~~

### `SheetProtectionConfig` fields

All boolean permission flags default to `false` when omitted:

| Field (Rust / TS)                               | Rust Type        | TS Type    | Description                           |
| ----------------------------------------------- | ---------------- | ---------- | ------------------------------------- |
| `password`                                      | `Option<String>` | `string?`  | Optional password (legacy Excel hash) |
| `select_locked_cells` / `selectLockedCells`     | `bool`           | `boolean?` | Allow selecting locked cells          |
| `select_unlocked_cells` / `selectUnlockedCells` | `bool`           | `boolean?` | Allow selecting unlocked cells        |
| `format_cells` / `formatCells`                  | `bool`           | `boolean?` | Allow formatting cells                |
| `format_columns` / `formatColumns`              | `bool`           | `boolean?` | Allow formatting columns              |
| `format_rows` / `formatRows`                    | `bool`           | `boolean?` | Allow formatting rows                 |
| `insert_columns` / `insertColumns`              | `bool`           | `boolean?` | Allow inserting columns               |
| `insert_rows` / `insertRows`                    | `bool`           | `boolean?` | Allow inserting rows                  |
| `insert_hyperlinks` / `insertHyperlinks`        | `bool`           | `boolean?` | Allow inserting hyperlinks            |
| `delete_columns` / `deleteColumns`              | `bool`           | `boolean?` | Allow deleting columns                |
| `delete_rows` / `deleteRows`                    | `bool`           | `boolean?` | Allow deleting rows                   |
| `sort`                                          | `bool`           | `boolean?` | Allow sorting                         |
| `auto_filter` / `autoFilter`                    | `bool`           | `boolean?` | Allow using auto-filter               |
| `pivot_tables` / `pivotTables`                  | `bool`           | `boolean?` | Allow using pivot tables              |


File encryption
---------------

SheetKit supports ECMA-376 file-level encryption for `.xlsx` and `.xlsm` files.
Encrypted packages are stored inside OLE/CFB compound containers rather than
plain ZIP archives.

 -  **Reading**: Supports Standard Encryption (Office 2007, AES-128/192/256-ECB
    with SHA-1) and Agile Encryption (Office 2010+, AES-CBC with SHA-1 or SHA-2
    and a package HMAC).
 -  **Writing**: Always uses Agile Encryption (AES-256-CBC with SHA-512 and
    100,000 key-derivation iterations).

> **Warning:** Standard Encryption has no integrity check. Anyone who can
> modify the file can alter or reorder ciphertext blocks without the password,
> and the modified package still opens. Agile packages are rejected when their
> HMAC fails. Check `encryption_type()` / `encryptionType` after opening, or
> set `require_authenticated_encryption` / `requireAuthenticatedEncryption` in
> open options to refuse Standard Encryption before deriving the key or
> verifying the password.

Unlike workbook and sheet protection, file encryption prevents opening the
package without the correct password. In Rust, enable the `encryption` feature
(`sheetkit = { features = ["encryption"] }`); Node.js bindings always include
encryption support.

The following Rust example encrypts a workbook, reopens it while requiring
Agile Encryption, and handles `Error::FileEncrypted`:

~~~~ rust
use sheetkit::{CellValue, EncryptionType, Error, OpenOptions, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::from("Confidential"))?;

    // Save with password (Agile Encryption)
    wb.save_with_password("encrypted.xlsx", "mypassword")?;

    // Open encrypted file
    let wb2 = Workbook::open_with_password("encrypted.xlsx", "mypassword")?;
    let val = wb2.get_cell_value("Sheet1", "A1")?;
    println!("A1 = {:?}", val);

    // Refuse unauthenticated Standard Encryption
    let opts = OpenOptions::new().require_authenticated_encryption(true);
    let wb3 = Workbook::open_with_password_with_options("encrypted.xlsx", "mypassword", &opts)?;
    assert_eq!(wb3.encryption_type(), Some(EncryptionType::Agile));

    // Opening without a password returns Error::FileEncrypted
    match Workbook::open("encrypted.xlsx") {
        Err(Error::FileEncrypted) => println!("Password required"),
        Err(e) => return Err(e),
        Ok(_) => {}
    }

    Ok(())
}
~~~~

The matching TypeScript example saves and opens encrypted workbooks using async
methods (sync variants `openWithPasswordSync` and `saveWithPasswordSync` are
also available):

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.setCellValue('Sheet1', 'A1', 'Confidential');

// Save with password (Agile Encryption)
await wb.saveWithPassword('encrypted.xlsx', 'mypassword');

// Open encrypted file (async)
const wb2 = await Workbook.openWithPassword('encrypted.xlsx', 'mypassword');
console.log('A1 =', wb2.getCellValue('Sheet1', 'A1'));

// Refuse unauthenticated Standard Encryption; encryptionType is 'standard', 'agile', or null
const wb3 = await Workbook.openWithPassword('encrypted.xlsx', 'mypassword', {
  requireAuthenticatedEncryption: true,
});
console.log('Encryption type:', wb3.encryptionType); // 'agile'

// Sync variants are also available:
// wb.saveWithPasswordSync('encrypted.xlsx', 'mypassword');
// const wbSync = Workbook.openWithPasswordSync('encrypted.xlsx', 'mypassword');
~~~~

> **Note:** In Node.js, password strings containing an unpaired UTF-16
> surrogate are rejected on both open and save with
> `invalid argument: password contains an unpaired UTF-16 surrogate`. Rust
> strings cannot hold unpaired surrogates, so both APIs accept the same set of
> passwords.

Trusted workbooks can save and open encrypted packages larger than 4 GiB by
streaming encryption and decryption in 4 KiB segments through temporary files,
while untrusted workbooks keep finite in-memory limits. See
[Large encrypted workbooks](./trust-levels.md#large-encrypted-workbooks) and
the [Security and Protection API](../api-reference/security-and-protection.md).


Round-trip fidelity
-------------------

SheetKit preserves both natively parsed SpreadsheetML structures and unparsed
package entries across an open-and-save cycle:

 -  Worksheet data, styles, shared strings, formulas, drawings, charts, images,
    pivot tables, tables, and relationships handled natively.
 -  Theme XML (`xl/theme/theme1.xml`), stored as raw bytes and written back
    unchanged.
 -  VML drawings for legacy comments and form controls, preserved as raw bytes
    when present.
 -  Raw chart XML when typed parsing does not handle a chart variant.
 -  **Unknown ZIP entries**: Any ZIP entry SheetKit does not explicitly handle
    (such as `customXml/`, `xl/printerSettings/`, add-in parts, or custom OPC
    parts) is captured as raw bytes during open and written back on save.

During `open()` / `open_from_buffer()`, SheetKit tracks every ZIP entry path it
parses or defers, then stores any remaining entries as `(path, bytes)` pairs.
During `save()` / `save_to_buffer()`, those preserved entries are written back
into the output archive alongside known parts.

The following Rust and TypeScript examples open a workbook with custom parts,
modify a cell, and save while preserving unknown entries:

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::open("complex.xlsx")?;
    wb.set_cell_value("Sheet1", "A1", CellValue::from("Updated"))?;
    wb.save("complex_updated.xlsx")?;
    Ok(())
}
~~~~

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('complex.xlsx');
wb.setCellValue('Sheet1', 'A1', 'Updated');
await wb.save('complex_updated.xlsx');
~~~~

Keep these limitations in mind for preserved unknown entries:

 -  Unknown entries are stored as unparsed binary data; SheetKit does not
    inspect or validate their contents.
 -  If an unknown entry's path collides with an owned part path that SheetKit
    generates on save, `save()` fails with an `InvalidArgument` error rather
    than silently overwriting either part.
 -  Existing `[Content_Types].xml` entries for unknown parts are preserved on
    round-trip, though SheetKit does not add new content-type entries for
    unknown parts that lacked them.


VBA project extraction
----------------------

SheetKit provides read-only extraction of VBA macro projects
(`xl/vbaProject.bin`, an OLE/CFB compound file inside `.xlsm`, `.xltm`, and
`.xlam` files). SheetKit does not create or modify VBA projects.

For automatic preservation of `xl/vbaProject.bin` when opening and saving
macro-enabled workbooks, see
[Workbook format and VBA preservation](./basic-operations.md#supported-formats-and-vba-preservation).

Use `get_vba_project()` / `getVbaProject()` to read the raw `xl/vbaProject.bin`
bytes, and `get_vba_modules()` / `getVbaModules()` to parse the CFB container
and decompress each module's source code:

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("macros.xlsm")?;

    if let Some(raw_bytes) = wb.get_vba_project() {
        println!("VBA project size: {} bytes", raw_bytes.len());
    }

    if let Some(project) = wb.get_vba_modules()? {
        for module in &project.modules {
            println!("Module: {} (type: {:?})", module.name, module.module_type);
            println!("Source:\n{}", module.source_code);
        }
        for warning in &project.warnings {
            eprintln!("Warning: {}", warning);
        }
    }

    Ok(())
}
~~~~

The TypeScript example reads the raw binary and extracted modules in Node.js:

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('macros.xlsm');

const rawProject: Buffer | null = wb.getVbaProject();
if (rawProject) {
  console.log(`VBA project size: ${rawProject.length} bytes`);
}

const project = wb.getVbaModules();
if (project) {
  for (const m of project.modules) {
    console.log(`Module: ${m.name} (type: ${m.moduleType})`);
    console.log(`Source:\n${m.sourceCode}`);
  }
  for (const warning of project.warnings) {
    console.warn('Warning:', warning);
  }
}
~~~~

### Module types

Each extracted module reports a `module_type` / `moduleType` classification:

| Rust Variant                  | TypeScript String | Description                                          |
| ----------------------------- | ----------------- | ---------------------------------------------------- |
| `VbaModuleType::Standard`     | `"standard"`      | Standard code module (`.bas`)                        |
| `VbaModuleType::Class`        | `"class"`         | Class module (`.cls`)                                |
| `VbaModuleType::Form`         | `"form"`          | UserForm module                                      |
| `VbaModuleType::Document`     | `"document"`      | Document module (for example, worksheet code-behind) |
| `VbaModuleType::ThisWorkbook` | `"thisWorkbook"`  | `ThisWorkbook` module                                |

### Codepage decoding and warnings

Module source bytes are decoded according to the VBA project's recorded
codepage:

 -  Codepages `1252` (Western European) and `65001` (UTF-8) decode completely.
 -  Codepages `932` (Shift-JIS), `949` (Korean), and `936` (GBK) decode
    lossily: ASCII characters (and half-width katakana under codepage `932`)
    are preserved, while double-byte sequences become `U+FFFD` and add a
    warning in `project.warnings` with the per-module replacement count.
 -  Unrecognized codepages fall back to lossy UTF-8 decoding and record a
    warning in `project.warnings`.
