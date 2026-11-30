# SheetKit ZIP fork

This package is a narrow security fork of `zip` 2.4.2.

- Upstream repository: <https://github.com/zip-rs/zip2>
- Upstream revision: `2283915c1e03477ce7cf9e6a0cfb92408c6108ec`
- crates.io archive SHA-256:
  `fabe6324e908f85a1c52063ce7aa26b68dcb7eb6dbc83a2d148403c9bc3eba50`
- Fork package: `sheetkit-zip`, versioned in lockstep with SheetKit
- Library crate name: `zip`

The fork adds an optional central-directory entry limit, a typed limit error,
checked ZIP32 and ZIP64 entry-count conversion, and structural validation of
central-directory size, bounds, and count before allocating its entry vector.
It also cross-checks unsaturated ZIP32 fields against ZIP64 metadata and bounds
the retained ZIP64 extensible data sector before allocation.
It searches for the end of central directory record only in the last 65,557
bytes (the 22-byte record plus the largest comment) and parses exactly one
record. Records whose comment ends at the end of the file are preferred; the
others are considered only when no record ends there, which keeps archives
with trailing data readable. A record is skipped only when a constant-cost
check shows that no central directory can end at it. Upstream 2.4.2 instead
retried every earlier signature in the file after any failure, which cost
quadratic time on hostile input and let an earlier embedded archive replace
one that failed, including one over the entry limit
(GHSA-2vxq-ffpp-66cq, GHSA-x2cq-c87r-5mfx, GHSA-wjr6-mhvj-cjvm). A failure of
the chosen record's central directory is now returned as is. ZIP64 footer
candidates are checked against their entry count and offset before their
extensible data sector is read, so a rejected candidate is cheap.
It retains the upstream source and licenses. Publication links identify the
SheetKit repository; this document records the upstream provenance.
The fork drops the `clap` dev-dependency, which only the unvendored upstream
examples used; its exact pin conflicted with the SheetKit workspace.
It also corrects four intra-doc link paths in `read.rs` and `spec.rs` so the
workspace rustdoc build passes with warnings denied.
On the write side, `start_entry` rejects a file name longer than 65,535 bytes
with `ZipError::InvalidArchive` before it changes any writer state, and the
local and central header builders in `types.rs` return that error instead of
unwrapping a failed 16-bit conversion of the name, extra field, or comment
length. Upstream panicked there, and the panic repeated in
`ZipWriter::drop`, which aborted the process.

SheetKit uses an exact path-and-version dependency during development. A
published SheetKit package resolves the same exact `sheetkit-zip` version from
the registry. The fork is a workspace member, so the release workflow publishes
it with the SheetKit crates in one `cargo publish` run, which uploads it first.
The workflow verifies that the fork version and the exact dependency
requirement match the SheetKit workspace version, and skips any crate whose
version already exists on crates.io.

## Entry bounds and scope

- A ZIP64 extended-information extra field supplies only the values whose
  32-bit field holds the `0xFFFFFFFF` sentinel (APPNOTE 4.5.3). Upstream
  2.4.2 overwrote all three values whenever the record was 24 bytes long,
  so an entry could read a different payload than other readers. A record
  shorter than the sentinels require is rejected, and an entry with a
  second ZIP64 record is rejected.
- `parse_extra_field` builds the stripped extra field in one pass instead
  of copying the remaining field once per ZIP64 record.
- Central-directory parsing rejects an entry whose data range,
  `data_start + compressed_size`, reaches past the start of the central
  directory, so the declared compressed size is backed by archive bytes.
- Decompressing reads fail as soon as an entry yields more bytes than its
  declared uncompressed size (`DeclaredSizeReader`, one comparison per
  read call). Upstream zip 9.0.1 added the same check.
- `Config::max_central_directory_size` (default `None`) bounds the
  central directory before any entry is parsed.
- The entry vector reserved for a central directory never exceeds the
  entries its bytes can hold (one per 46 bytes), in addition to the
  declared-count checks, so a footer claiming billions of entries cannot
  size a large reservation.
- The two `Large file option has not been set` errors of the writer carry
  the public marker `write::LargeFileRequired` inside their `io::Error`.
  Kind and text are unchanged; SheetKit detects the marker and writes the
  entry again with `large_file(true)`.
- `start_entry` writes the ZIP64 extra field of a raw copy with the
  copied entry's sizes. Upstream wrote zeros there, and a raw copy never
  rewrites its local header, so a copied entry above 4 GiB had a ZIP64
  field claiming zero bytes in both headers.
- Every entry whose central record carries a ZIP64 extended-information
  field declares version 45 as made-by and needed version in its central
  and local headers (APPNOTE 4.4.3.2), including an entry that needs ZIP64
  only because its local header starts at or past 4 GiB. Upstream 2.4.2
  declared 45 only for `large_file` entries, so the parts written after a
  4 GiB worksheet declared 2.0 while carrying a ZIP64 field, and Microsoft
  Excel reported the workbook as damaged. The local ZIP64 field now holds
  both sizes and nothing else, and only when the sizes need ZIP64 (APPNOTE
  4.5.3); upstream also put the header offset there. The central record
  gets its own ZIP64 field with a value for each 32-bit field that holds
  the sentinel, so the offset appears only there. A large entry keeps its
  real sizes after its local header is updated instead of the sentinel.
  Entries that need no ZIP64 are written byte for byte as before. The
  reader is unchanged and still accepts a local ZIP64 field with an offset.
- The upstream test `deflate64_index_out_of_bounds` now accepts rejection
  at open, because its fixture declares compressed data past the central
  directory.
- The upstream extraction API (`ZipArchive::extract`,
  `ZipArchive::extract_unwrapped_root_dir`, `ZipStreamReader::extract`),
  its helpers, the `extract` feature and the `path` module are removed.
  SheetKit never extracts archives, and the upstream advisories against
  2.4.2 (RUSTSEC-2026-0367, -0368, -0369, -0429) are in that code. An
  earlier fork release only gated it behind a non-default feature, which
  still published the vulnerable code to anyone who enabled it.
- `ZipStreamReader` (`zip::unstable::stream`) is removed. It names
  entries from local headers only, which is the parser differential of
  RUSTSEC-2026-0548 / GHSA-m665-v7pm-7grj, and SheetKit never streams
  archives. `read::read_zipfile_from_stream` remains; it reads local
  headers only and does not consult the central directory.
- `Config::enforce_header_consistency` (default `false`) rejects an entry
  whose local header disagrees with its central entry: raw name, Unicode
  Path and AES extra fields, encryption, data-descriptor,
  strong-encryption and UTF-8 flags, compression method, CRC-32 and
  sizes, with ZIP64 local sizes taken from the single local ZIP64 field;
  a second local ZIP64 field is rejected. When both headers set the data
  descriptor flag, the local header may leave CRC-32 and sizes zero; the
  data descriptor itself is not compared. Only entries listed in the
  central directory are checked: an unlisted local entry is still visible
  to `read_zipfile_from_stream`. SheetKit enables the check. Upstream 9.0.5
  added a comparable opt-in check (zip-rs/zip2 8068ab4). The default
  stays off because `ZipWriter::shallow_copy_file` writes aliases that
  fail it by design.
- `AesReader::new` returns an error when the declared compressed size
  cannot hold the AES salt, verifier and authentication code (upstream
  subtracted and underflowed), and `AesReaderValid` fails with
  `UnexpectedEof` when the entry ends before its declared size and
  checks the authentication code of an entry without payload. Upstream
  2.4.2 returned such data unauthenticated (GHSA-8hxf-qr8p-62x4,
  RUSTSEC-2026-0545; ported from zip-rs/zip2 ec265db).
- A decompressor can end before the ciphertext does, and a caller can
  stop at the declared size without asking for the end; either left the
  authentication code of a compressed AES entry unchecked even with the
  port above. The entry reader now reads the remaining ciphertext through
  the decrypting reader before the read that reaches the declared size,
  or the end, reports success, so the code is always checked. After a
  failed check, every later read of the entry fails instead of reporting
  a clean end. A retryable error (`Interrupted`, `WouldBlock`) during that
  check keeps the entry readable, and the retry returns the plaintext the
  failed read held back.
- `aes-crypto` is no longer a default feature; it remains available on
  request and is tested in CI. The package description
  marks the crate as SheetKit's internal fork, and the upstream
  `SECURITY.md`, which directs reports to zip-rs, is excluded from the
  published package. Report security issues through the SheetKit
  repository.
- `tests/duplicate_entry_names.rs`, `tests/header_consistency.rs` and
  `tests/heavy_zip64_offset.rs` are registered test targets. The manifest
  sets `autotests = false`, and the first and last were previously never
  compiled.

## Advisory tracking

Dependabot and cargo-deny match advisories by crate name and registry
source, so neither sees this path dependency named `sheetkit-zip`.
`security/vendored-zip` is a standalone crate whose committed `Cargo.lock`
pins `zip` at the upstream version above, so both tools report every
advisory against the fork's base. CI runs cargo-deny on it with
`security/vendored-zip/deny.toml`, which lists each advisory the fork has
fixed or removed with its reason; any other advisory fails CI. CI also
checks that the pin equals the upstream version named at the top of this
file.

To handle a new advisory against the base version: fix it here, add a
regression test, describe the fix in this file, then add the advisory ID
with a reason to that `deny.toml` and dismiss the matching Dependabot
alert as fixed. When the fork moves to a new upstream base, update the
pin, this file and the list together.
