# SheetKit ZIP fork

This package is a narrow security fork of `zip` 2.4.2.

- Upstream repository: <https://github.com/zip-rs/zip2>
- Upstream revision: `2283915c1e03477ce7cf9e6a0cfb92408c6108ec`
- crates.io archive SHA-256:
  `fabe6324e908f85a1c52063ce7aa26b68dcb7eb6dbc83a2d148403c9bc3eba50`
- Fork package: `sheetkit-zip`, versioned in lockstep with SheetKit
- Library crate name: `zip`

## Summary of changes

The fork hardens central-directory and EOCD parsing against resource-exhaustion and parser-differential inputs:

- Adds an optional central-directory entry limit, a typed limit error, checked ZIP32 and ZIP64 entry-count conversions, and structural validation of central-directory size, bounds, and count before allocating the entry vector.
- Cross-checks unsaturated ZIP32 fields against ZIP64 metadata and bounds the retained ZIP64 extensible data sector before allocation.
- Searches for the end of central directory (EOCD) record only within the last 65,557 bytes (the 22-byte record plus maximum comment) and parses one record. Records whose comment ends at EOF are preferred; earlier records are considered only when none end at EOF, keeping archives with trailing data readable.
- Skips an EOCD candidate only when a constant-cost check shows no central directory can end there, and returns any failure of the chosen record's central directory as is. Upstream 2.4.2 retried every earlier signature in the file after any failure, costing quadratic time on hostile input and allowing an earlier embedded archive to replace a failed one, including one exceeding the entry limit (`GHSA-2vxq-ffpp-66cq`, `GHSA-x2cq-c87r-5mfx`, `GHSA-wjr6-mhvj-cjvm`).
- Validates ZIP64 footer candidates against their entry count and offset before reading their extensible data sector, keeping rejected candidates cheap.

On the write path, `start_entry` rejects file names longer than 65,535 bytes with `ZipError::InvalidArchive` before mutating writer state. The local and central header builders in `types.rs` return `ZipError::InvalidArchive` instead of unwrapping failed 16-bit conversions for name, extra field, or comment lengths, eliminating panics that previously repeated in `ZipWriter::drop` and aborted the process.

The fork retains upstream source and licenses while updating publication links to the SheetKit repository. It also removes the `clap` dev-dependency (used only by unvendored upstream examples, whose exact pin conflicted with the workspace) and fixes four intra-doc link paths in `read.rs` and `spec.rs` so `cargo doc` passes with warnings denied.

## Workspace and release integration

SheetKit depends on `sheetkit-zip` via an exact path-and-version requirement during development, and published SheetKit crates resolve the same exact `sheetkit-zip` version from crates.io. Because the fork is a workspace member, the release workflow publishes it alongside the SheetKit crates in a single `cargo publish` run (uploading it first), verifies that the fork version and exact dependency requirement match the workspace version, and skips any crate already on crates.io.

## Entry bounds and scope

### Central directory and ZIP64 bounds

The fork enforces tighter bounds on entry metadata, extra fields, and decompression sizes:

- A ZIP64 extended-information extra field supplies only the values whose 32-bit field holds the `0xFFFFFFFF` sentinel (APPNOTE 4.5.3). Upstream 2.4.2 overwrote all three values whenever the record was 24 bytes long, letting an entry read a different payload than other readers. Records shorter than the sentinels require and entries with a second ZIP64 record are rejected.
- `parse_extra_field` builds the stripped extra field in one pass instead of copying the remaining field once per ZIP64 record.
- Central-directory parsing rejects any entry whose data range (`data_start + compressed_size`) reaches past the start of the central directory, ensuring declared compressed sizes are backed by archive bytes. The upstream test `deflate64_index_out_of_bounds` now expects rejection at open because its fixture declares compressed data past the central directory.
- Decompressing reads fail as soon as an entry yields more bytes than its declared uncompressed size (`DeclaredSizeReader`, one comparison per read call). Upstream `zip` 9.0.1 added the same check.
- `Config::max_central_directory_size` (default `None`) bounds the central directory before any entry is parsed.
- Entry vector reservation never exceeds the entries the central directory's bytes can hold (one per 46 bytes), in addition to declared-count checks, so a footer claiming billions of entries cannot trigger a large reservation.

### Writer fixes and ZIP64 headers

Writer changes preserve large-file markers and conform to APPNOTE 4.4.3.2 and 4.5.3:

- Both `"Large file option has not been set"` writer errors carry the public marker `write::LargeFileRequired` inside their `io::Error` without changing kind or text. SheetKit detects this marker and retries the entry with `large_file(true)`.
- `start_entry` populates the ZIP64 extra field of a raw copy with the copied entry's sizes. Upstream wrote zeros, and raw copies never rewrite local headers, leaving copied entries above 4 GiB with zero-byte ZIP64 fields in both headers.
- Every entry whose central record carries a ZIP64 extended-information field declares version 45 as both made-by and needed version in its central and local headers (APPNOTE 4.4.3.2), including entries that need ZIP64 only because their local header starts at or past 4 GiB. Upstream 2.4.2 declared 45 only for `large_file` entries, causing parts after a 4 GiB worksheet to declare 2.0 while carrying a ZIP64 field (reported as damaged by Microsoft Excel).
- The local ZIP64 field holds only both sizes and only when the sizes need ZIP64 (APPNOTE 4.5.3), whereas upstream also wrote the header offset there. The central record receives its own ZIP64 field containing a value for each 32-bit field holding the sentinel, placing the offset only in the central record.
- Large entries keep their real sizes after local header updates instead of the sentinel, while entries not needing ZIP64 are written byte for byte as before. The reader remains backward-compatible and still accepts a local ZIP64 field with an offset.

### Removed extraction and stream APIs

The fork removes upstream APIs that SheetKit does not use and that carry unresolved advisories:

- Removed the upstream extraction API (`ZipArchive::extract`, `ZipArchive::extract_unwrapped_root_dir`, `ZipStreamReader::extract`), its helpers, the `extract` feature, and the `path` module. SheetKit never extracts archives to disk, and upstream advisories against 2.4.2 (`RUSTSEC-2026-0367`, `RUSTSEC-2026-0368`, `RUSTSEC-2026-0369`, `RUSTSEC-2026-0429`) affect that code; gating it behind a non-default feature previously still published the vulnerable code when enabled.
- Removed `ZipStreamReader` (`zip::unstable::stream`), which names entries from local headers only—the parser differential behind `RUSTSEC-2026-0548` / `GHSA-m665-v7pm-7grj`. SheetKit never streams archives. `read::read_zipfile_from_stream` remains; it reads local headers only without consulting the central directory.

### Header consistency

`Config::enforce_header_consistency` (default `false`) rejects an entry whose local header disagrees with its central entry across these fields:

- Raw entry name, Unicode Path and AES extra fields, compression method, CRC-32, and sizes.
- Encryption, data-descriptor, strong-encryption, and UTF-8 flags.
- Local ZIP64 sizes, taken from the single local ZIP64 field (a second local ZIP64 field is rejected).

When both headers set the data-descriptor flag, the local header may leave CRC-32 and sizes zero; the data descriptor itself is not compared. Only entries listed in the central directory are checked, so unlisted local entries remain visible to `read_zipfile_from_stream`.

SheetKit enables this check. Upstream `zip` 9.0.5 added a comparable opt-in check (`zip-rs/zip2` `8068ab4`). The default remains off because `ZipWriter::shallow_copy_file` writes aliases that fail it by design.

### AES decryption and authentication

AES decryption checks prevent underflows and ensure authentication tags are always verified:

- `AesReader::new` returns an error when the declared compressed size cannot hold the AES salt, verifier, and authentication code (upstream subtracted and underflowed).
- `AesReaderValid` fails with `UnexpectedEof` when an entry ends before its declared size and checks the authentication code of entries without payload. Upstream 2.4.2 returned such data unauthenticated (`GHSA-8hxf-qr8p-62x4`, `RUSTSEC-2026-0545`; ported from `zip-rs/zip2` `ec265db`).
- Because a decompressor can stop before the ciphertext ends, or a caller can stop at the declared size without reading to EOF, the entry reader drains any remaining ciphertext through the decrypting reader before the read reaching the declared size or EOF reports success.
- After a failed authentication check, all subsequent reads fail rather than reporting EOF. Retryable errors (`Interrupted`, `WouldBlock`) during that check keep the entry readable, and the next retry returns any plaintext held back by the failed read.

### Crate metadata and test targets

The fork adjusts package metadata, default features, and Cargo test registration:

- `aes-crypto` is no longer a default feature; it remains available on request and is tested in CI.
- The package description marks the crate as SheetKit's internal fork, and upstream `SECURITY.md` (which directs reports to `zip-rs`) is excluded from the published package so security issues route to the SheetKit repository.
- `tests/duplicate_entry_names.rs`, `tests/header_consistency.rs`, and `tests/heavy_zip64_offset.rs` are registered as explicit test targets because the manifest sets `autotests = false` (the first and last were previously never compiled).

## Advisory tracking

Dependabot and `cargo-deny` match advisories by crate name and registry source, so neither monitors the `sheetkit-zip` path dependency directly. Instead, `security/vendored-zip` provides a standalone crate whose committed `Cargo.lock` pins `zip` at the upstream version listed at the top of this file, allowing both tools to surface every advisory affecting the fork's base.

CI runs `cargo-deny` against `security/vendored-zip/deny.toml`, which records each advisory the fork has fixed or removed along with its justification; any unlisted advisory fails CI. CI also verifies that the pinned version in `security/vendored-zip/Cargo.lock` matches the upstream version header at the top of this document.

Follow this workflow when a new advisory affects the upstream base version:

1. Fix or remove the affected code in `vendor/zip` and add a regression test.
2. Document the change in this file.
3. Add the advisory ID and justification to `security/vendored-zip/deny.toml`, then dismiss the matching Dependabot alert as fixed.
4. When rebasing the fork onto a new upstream version, update the `Cargo.lock` pin, this file's header, and `deny.toml` together.
