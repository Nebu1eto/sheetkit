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
