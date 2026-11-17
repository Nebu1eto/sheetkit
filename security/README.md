# Security fuzzing

This directory holds the fuzz drivers and corpora shared by the stable tests in
crates/sheetkit-core/tests and the cargo-fuzz targets in fuzz/.

## Layout

- fuzz_support.rs: byte-level entry points for workbook_open, worksheet_xml,
  worksheet_write, formula and transfer. Replayed on every change by
  crates/sheetkit-core/tests/security_fuzz_corpus_replay.rs.
- fuzz_package.rs: structure-aware drivers for package_api, encrypted_open,
  vba and numfmt. Each input is a plan whose bytes choose a seed workbook, the
  mutations applied to the XML inside its parts, the open mode and the API
  calls made on the result. Run on every change by
  crates/sheetkit-core/tests/security_structured_fuzz.rs with bounded sizes.
- fuzz-corpus/<target>/: the live corpus. Every file must replay without a
  panic on the current tree; the stable tests fail otherwise.

## Targets

| Target | Surface |
| --- | --- |
| workbook_open | ZIP metadata and package open, eager and lazy |
| worksheet_xml | worksheet XML deserialization and A1 parsing |
| worksheet_write | the direct worksheet writer against quick-xml's serializer, with and without characters XML 1.0 cannot carry |
| formula | formula parser and budgeted evaluator |
| transfer | raw row-transfer decoder and encoder |
| package_api | mutated XML inside every package part, opened in lazy, eager, eager-auxiliary and stream modes, then every getter, the stream reader, raw transfer, render, CSV, structural edits, copy_sheet, adders and removers, calculate_all, save and an eager reopen of the saved copy |
| encrypted_open | Office encryption: CFB header fields, same-length edits of the EncryptionInfo XML, agile and standard containers, wrong passwords, encryption round trip |
| vba | VBA project extraction (raw, mutated CFB, and inside a workbook) and the MS-OVBA decompressor fed by a token grammar |
| numfmt | number-format codes from a grammar with long digit, comma and zero runs, through format_number, the workbook style path, render and TEXT() |

The Node.js row-buffer codec (buffer-codec.ts, sheet-data.ts) is fuzzed by
packages/sheetkit/__test__/security-codec-fuzz.spec.ts.

## Mutation operators

Element: delete, duplicate, swap open and close tags, stray close tag first,
delete the close or the start tag, nest in itself, nest unknown or
mc:AlternateContent elements, swap with the next sibling, move first or last,
strip attributes, rename, empty, CDATA, comment out. Attribute: pool values
(numeric extremes, references, entities, traversal paths, non-ASCII),
same-length multi-byte replacement, run expansion, delete, thousands of
distinct attributes, very long names. Text: pool values, same-length
multi-byte replacement, run expansion. Relationship targets: other parts,
aliases, external and traversal paths, very long names. Parts: delete, empty,
truncate, byte-order mark, UTF-16, DOCTYPE with entities, NUL, invalid UTF-8,
padding, duplicate entry.

## Running

Stable, bounded (runs in CI):

    cargo test -p sheetkit-core --features encryption --test security_structured_fuzz

Stable, long campaign with the libFuzzer sizes and a new plan sequence:

    SHEETKIT_FUZZ_PROFILE=full SHEETKIT_FUZZ_ITERATIONS=2000 SHEETKIT_FUZZ_SEED=7 \
      cargo test --release -p sheetkit-core --features encryption \
      --test security_structured_fuzz bounded_structured_campaign -- --nocapture

libFuzzer (nightly toolchain and cargo-fuzz):

    cargo +nightly fuzz run package_api security/fuzz-corpus/package_api -- -timeout=10 -rss_limit_mb=2048

The scheduled workflow .github/workflows/fuzz.yml runs all three weekly.

## Adding a seed

Minimize the input and add it to fuzz-corpus/<target>/ in the change that
makes it replay cleanly.
