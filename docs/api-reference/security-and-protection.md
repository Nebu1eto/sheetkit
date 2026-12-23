Security and protection
=======================

Use file-level encryption to protect an entire `.xlsx` file with a password, or
use workbook and sheet protection to restrict structural and cell edits in
spreadsheet editors.


File encryption
---------------

File-level encryption wraps the entire workbook inside an OLE/CFB compound
container instead of a plain ZIP archive:

 -  **Decryption**: Standard Encryption (Office 2007, AES-128/192/256-ECB +
    SHA-1, no integrity check) and Agile Encryption (Office 2010+, AES-CBC +
    SHA-1/SHA-2, HMAC-verified).
 -  **Encryption**: Agile Encryption (AES-256-CBC + SHA-512, 100,000
    iterations).

> **Note:** In Rust, enable the `encryption` feature
> (`sheetkit = { features = ["encryption"] }`). Node.js bindings always include
> encryption support.

### `Workbook::open_with_password(path, password)` / `Workbook.openWithPassword(path, password)`

Open an encrypted `.xlsx` file from disk with `password`. Returns an error if
the password is incorrect or the encryption method is unsupported.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open_with_password("encrypted.xlsx", "secret")?;
    println!("{:?}", wb.sheet_names());
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

// Async (recommended)
const wb = await Workbook.openWithPassword("encrypted.xlsx", "secret");

// Sync
const wbSync = Workbook.openWithPasswordSync("encrypted.xlsx", "secret");
~~~~

### `Workbook::open_from_buffer_with_password(data, password)` / `Workbook.openBufferWithPassword(data, password)`

Open an encrypted `.xlsx` file from an in-memory OLE/CFB buffer. In Node.js,
use `await Workbook.openBufferWithPassword(data, password)` or
`Workbook.openBufferWithPasswordSync(data, password)`.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let bytes = std::fs::read("encrypted.xlsx")?;
    let wb = Workbook::open_from_buffer_with_password(&bytes, "secret")?;
    println!("{:?}", wb.sheet_names());
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { readFile } from "node:fs/promises";
import { Workbook } from "@sheetkit/node";

const data = await readFile("encrypted.xlsx");
const wb = await Workbook.openBufferWithPassword(data, "secret");
const wbSync = Workbook.openBufferWithPasswordSync(data, "secret");
~~~~

### Encryption scheme and authenticated opens

Standard Encryption has no integrity check, so a file modified in transit or
storage can still decrypt and open with altered content. Agile Encryption
verifies an HMAC before parsing the package. Two APIs expose this distinction:

 -  `wb.encryption_type()` / `wb.encryptionType` returns
    `Some(EncryptionType::Standard)` (`"standard"`),
    `Some(EncryptionType::Agile)` (`"agile"`), or `None` (`null`) when the
    workbook was not opened with a password. Encrypted saves always write Agile
    Encryption, and saving does not change `encryption_type()` /
    `encryptionType`.
 -  `OpenOptions::require_authenticated_encryption` /
    `requireAuthenticatedEncryption` (default `false`) rejects Standard
    Encryption with `Error::UnsupportedEncryption` before password key
    derivation, whether or not the password matches.

Pass these options to `open_with_password_with_options` or
`open_from_buffer_with_password_with_options` in Rust, or as the third argument
in Node.js:

**Rust:**

~~~~ rust
use sheetkit::{EncryptionType, OpenOptions, Workbook};

fn main() -> sheetkit::Result<()> {
    let opts = OpenOptions::new().require_authenticated_encryption(true);
    let wb = Workbook::open_with_password_with_options("encrypted.xlsx", "secret", &opts)?;
    assert_eq!(wb.encryption_type(), Some(EncryptionType::Agile));
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.openWithPassword("encrypted.xlsx", "secret", {
    requireAuthenticatedEncryption: true,
});
console.log(wb.encryptionType); // "agile"
~~~~

### `wb.save_with_password(path, password)` / `wb.saveWithPassword(path, password)`

Save the workbook as an encrypted `.xlsx` file using Agile Encryption.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::new();
    wb.save_with_password("encrypted.xlsx", "secret")?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// Async (recommended)
await wb.saveWithPassword("encrypted.xlsx", "secret");

// Sync
wb.saveWithPasswordSync("encrypted.xlsx", "secret");
~~~~

In Rust, call `save_with_password_with_limits(path, password, limits)` to apply
explicit `CryptLimits` while keeping the workbook's default save limits. Like
plain path saves, encrypted saves replace the destination atomically without
flushing to disk by default. To flush the file and sync its directory, call
`save_with_password_with_options` with `SaveOptions { durable: true }` in Rust,
or pass `{ durable: true }` as the fourth argument in Node.js. See
[Durable saves](../guide/migration-v1.md#durable-saves).

### Large encrypted workbooks

Encrypted opens and saves use the encryption limits of the workbook's
[trust level](../guide/trust-levels.md). Untrusted workbooks process the
package in memory with a `128 MiB` default limit and `2 GiB` ceiling. Trusted
workbooks lift default limits and stream the package, supporting ZIP64 inner
archives and encrypted containers larger than `4 GiB`:

 -  **Trusted save**: Writes the unencrypted archive into memory up to
    `256 MiB` and spools larger archives to an anonymous temporary file,
    encrypts in `4 KiB` segments into a temporary file next to the destination,
    checks the output limit, and renames the file into place. Needs free
    temporary disk space of roughly twice the archive size; temporary files are
    removed on failure.
 -  **Trusted open**: Reads from a path or buffer and decrypts into memory up
    to `256 MiB`, spooling larger archives to an anonymous temporary file
    (roughly the archive size on disk). Agile archives verify their HMAC before
    any XML is parsed, and worksheets are read from that temporary file rather
    than the source.
 -  **Explicit limits**: Explicit `crypt_limits` / `cryptLimits` and
    `require_authenticated_encryption` / `requireAuthenticatedEncryption` apply
    under both trust levels.

In Node.js, `openBufferWithPassword` and `openBufferWithPasswordSync` are also
bounded by the maximum `Buffer` size allowed by the runtime.

### Detecting encrypted files

When `open` encounters an encrypted file, it returns `Error::FileEncrypted`
instead of parsing the container. Catch that error and reopen with
`open_with_password` or `openWithPassword`:

**Rust:**

~~~~ rust
use sheetkit::{Error, Workbook};

fn main() -> sheetkit::Result<()> {
    let wb = match Workbook::open("file.xlsx") {
        Ok(wb) => wb,
        Err(Error::FileEncrypted) => Workbook::open_with_password("file.xlsx", "password")?,
        Err(e) => return Err(e),
    };
    let _ = wb;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

let wb: Workbook;
try {
    wb = await Workbook.open("file.xlsx");
} catch (e) {
    if (e instanceof Error && e.message.includes("encrypted")) {
        wb = await Workbook.openWithPassword("file.xlsx", "password");
    } else {
        throw e;
    }
}
~~~~

### Encryption error types

The table below lists the errors returned or thrown during encrypted open and
save operations:

| Condition                      | Rust                                   | TypeScript Error Message                                                                                               | Trigger                                                                                                                       |
| ------------------------------ | -------------------------------------- | ---------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------- |
| File is encrypted              | `Error::FileEncrypted`                 | `"file is encrypted, password required"`                                                                               | Opening an encrypted file with `open`                                                                                         |
| Wrong password                 | `Error::IncorrectPassword`             | `"incorrect password"`                                                                                                 | Opening with an incorrect password                                                                                            |
| Unsupported method             | `Error::UnsupportedEncryption(String)` | `"unsupported encryption method: ..."`                                                                                 | Encountering an unsupported encryption version, or opening an encrypted file in a Rust build without the `encryption` feature |
| Not an OOXML file              | `Error::Zip(String)`                   | `"ZIP error: not an OOXML package: ..."`                                                                               | Opening a legacy `.xls` file or a damaged compound file                                                                       |
| Unauthenticated scheme refused | `Error::UnsupportedEncryption(String)` | `"unsupported encryption method: Standard Encryption has no integrity check and authenticated encryption is required"` | Opening Standard Encryption with `require_authenticated_encryption` enabled                                                   |
| Malformed password (Node.js)   | —                                      | `"invalid argument: password contains an unpaired UTF-16 surrogate"`                                                   | Passing an unpaired UTF-16 surrogate in a password on open or save                                                            |

### Encryption details

SheetKit writes encrypted `.xlsx` files with the following cryptographic
parameters:

| Property                  | Value                          |
| ------------------------- | ------------------------------ |
| Algorithm                 | AES-256-CBC                    |
| Hash                      | SHA-512                        |
| Key derivation iterations | 100,000                        |
| Segment size              | 4,096 bytes                    |
| Data integrity            | HMAC-SHA512                    |
| Container format          | OLE/CFB (Compound File Binary) |


Workbook protection
-------------------

Workbook protection restricts structural changes to the workbook (such as
adding, removing, or renaming sheets) and window resizing or movement in
spreadsheet editors.

### `wb.protect_workbook(config)` / `wb.protectWorkbook(config)`

Protect the workbook with optional password and lock settings.

**Rust:**

~~~~ rust
use sheetkit::protection::WorkbookProtectionConfig;
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.protect_workbook(WorkbookProtectionConfig {
        password: Some("secret".to_string()),
        lock_structure: true,
        lock_windows: false,
        lock_revision: false,
    });
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.protectWorkbook({
    password: "secret",
    lockStructure: true,
    lockWindows: false,
    lockRevision: false,
});
~~~~

### `wb.unprotect_workbook()` / `wb.unprotectWorkbook()`

Remove workbook protection.

**Rust:**

~~~~ rust
wb.unprotect_workbook();
~~~~

**TypeScript:**

~~~~ typescript
wb.unprotectWorkbook();
~~~~

### `wb.is_workbook_protected()` / `wb.isWorkbookProtected()`

Return `true` if workbook protection is active.

**Rust:**

~~~~ rust
let protected: bool = wb.is_workbook_protected();
~~~~

**TypeScript:**

~~~~ typescript
const isProtected: boolean = wb.isWorkbookProtected();
~~~~

### `WorkbookProtectionConfig`

The table below lists all fields on `WorkbookProtectionConfig`
(`JsWorkbookProtectionConfig` in TypeScript):

| Field (Rust / TS)                  | Rust Type        | TS Type    | Description                                                         |
| ---------------------------------- | ---------------- | ---------- | ------------------------------------------------------------------- |
| `password` / `password`            | `Option<String>` | `string?`  | Optional protection password hashed with the legacy Excel algorithm |
| `lock_structure` / `lockStructure` | `bool`           | `boolean?` | Prevent adding, deleting, or renaming sheets (default `false`)      |
| `lock_windows` / `lockWindows`     | `bool`           | `boolean?` | Prevent moving or resizing workbook windows (default `false`)       |
| `lock_revision` / `lockRevision`   | `bool`           | `boolean?` | Lock revision tracking (default `false`)                            |

> **Note:** Workbook protection passwords use Excel's legacy 16-bit hash
> algorithm, which is not cryptographically secure and serves only as UI
> deterrence. Use [File encryption](#file-encryption) when confidentiality is
> required.


Sheet protection
----------------

Sheet protection prevents editing cells within a single worksheet. You can
optionally set a password and allow specific editor actions.

### `wb.protect_sheet(sheet, config)` / `wb.protectSheet(sheet, config?)`

Protect `sheet` with an optional password and per-action permissions. A flag set
to `true` permits that action while the sheet is protected, and `false` forbids
it. Selecting locked and unlocked cells is permitted by default, as in Excel;
every other action is forbidden by default. In TypeScript, omit `config` to
protect the sheet with these defaults and no password.

> **Note:** Before 1.3, SheetKit wrote the flags inverted. Call this method
> again to correct files that an earlier version protected. See
> [Migrating to 1.3](../guide/migration-v1-3.md#sheet-protection).

**Rust:**

~~~~ rust
use sheetkit::sheet::SheetProtectionConfig;
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.protect_sheet("Sheet1", &SheetProtectionConfig {
        password: Some("mypass".to_string()),
        format_cells: true,
        insert_rows: true,
        sort: true,
        ..SheetProtectionConfig::default()
    })?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.protectSheet("Sheet1", {
    password: "mypass",
    formatCells: true,
    insertRows: true,
    sort: true,
});

// Protect with the defaults (no password)
wb.protectSheet("Sheet1");
~~~~

### `wb.unprotect_sheet(sheet)` / `wb.unprotectSheet(sheet)`

Remove sheet protection from `sheet`.

**Rust:**

~~~~ rust
wb.unprotect_sheet("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.unprotectSheet("Sheet1");
~~~~

### `wb.is_sheet_protected(sheet)` / `wb.isSheetProtected(sheet)`

Return `true` if `sheet` is protected.

**Rust:**

~~~~ rust
let protected: bool = wb.is_sheet_protected("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const isProtected: boolean = wb.isSheetProtected("Sheet1");
~~~~

### `SheetProtectionConfig`

The table below lists every field. The defaults apply to fields left out in
TypeScript and to `SheetProtectionConfig::default()` in Rust:

| Field (Rust / TS)                               | Rust Type        | TS Type    | Description                                                         |
| ----------------------------------------------- | ---------------- | ---------- | ------------------------------------------------------------------- |
| `password` / `password`                         | `Option<String>` | `string?`  | Optional protection password hashed with the legacy Excel algorithm |
| `select_locked_cells` / `selectLockedCells`     | `bool`           | `boolean?` | Allow selecting locked cells (default `true`)                       |
| `select_unlocked_cells` / `selectUnlockedCells` | `bool`           | `boolean?` | Allow selecting unlocked cells (default `true`)                     |
| `format_cells` / `formatCells`                  | `bool`           | `boolean?` | Allow formatting cells (default `false`)                            |
| `format_columns` / `formatColumns`              | `bool`           | `boolean?` | Allow formatting columns (default `false`)                          |
| `format_rows` / `formatRows`                    | `bool`           | `boolean?` | Allow formatting rows (default `false`)                             |
| `insert_columns` / `insertColumns`              | `bool`           | `boolean?` | Allow inserting columns (default `false`)                           |
| `insert_rows` / `insertRows`                    | `bool`           | `boolean?` | Allow inserting rows (default `false`)                              |
| `insert_hyperlinks` / `insertHyperlinks`        | `bool`           | `boolean?` | Allow inserting hyperlinks (default `false`)                        |
| `delete_columns` / `deleteColumns`              | `bool`           | `boolean?` | Allow deleting columns (default `false`)                            |
| `delete_rows` / `deleteRows`                    | `bool`           | `boolean?` | Allow deleting rows (default `false`)                               |
| `sort` / `sort`                                 | `bool`           | `boolean?` | Allow sorting (default `false`)                                     |
| `auto_filter` / `autoFilter`                    | `bool`           | `boolean?` | Allow using auto-filter (default `false`)                           |
| `pivot_tables` / `pivotTables`                  | `bool`           | `boolean?` | Allow using pivot tables (default `false`)                          |

> **Note:** Sheet protection passwords use Excel's legacy 16-bit hash
> algorithm, which is not cryptographically secure. Use
> [File encryption](#file-encryption) when confidentiality is required.
