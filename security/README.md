Security fuzzing
================

This directory holds the fuzz drivers and corpora shared by the stable tests in
`crates/sheetkit-core/tests` and the `cargo-fuzz` targets in `fuzz/`.


Layout
------

The directory contains the following drivers and corpora:

 -  `fuzz_support.rs`: byte-level entry points for `workbook_open`,
    `worksheet_xml`, `worksheet_write`, `formula`, and `transfer`. Replayed on
    every change by `crates/sheetkit-core/tests/security_fuzz_corpus_replay.rs`.
 -  `fuzz_package.rs`: structure-aware drivers for `package_api`,
    `encrypted_open`, `vba`, and `numfmt`. Each input is a plan whose bytes
    choose a seed workbook, the mutations applied to the XML inside its parts,
    the open mode, and the API calls made on the result. Run on every change by
    `crates/sheetkit-core/tests/security_structured_fuzz.rs` with bounded sizes.
 -  `fuzz_formula.rs`: a generator of random formulas. It reads the names and
    parameters of all functions from the function tables. Used by
    `fuzz_package.rs` and by
    `crates/sheetkit-core/tests/formula_hostile_differential.rs`.
 -  `fuzz-corpus/<target>/`: the live corpus. Every file must replay without a
    panic on the current tree; otherwise the stable tests fail.


Targets
-------

The table below lists each fuzz target and the code surface it exercises.

| Target            | Surface                                                                                                                                                                                                                                                                   |
| ----------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `workbook_open`   | ZIP metadata and package open (`eager` and `lazy` modes)                                                                                                                                                                                                                  |
| `worksheet_xml`   | Worksheet XML deserialization and A1 reference parsing                                                                                                                                                                                                                    |
| `worksheet_write` | Direct worksheet writer against `quick-xml`'s serializer, with and without characters XML 1.0 cannot carry                                                                                                                                                                |
| `formula`         | Formula parser and budgeted evaluator                                                                                                                                                                                                                                     |
| `transfer`        | Raw row-transfer decoder and encoder                                                                                                                                                                                                                                      |
| `package_api`     | Mutated XML inside every package part, opened in `lazy`, `eager`, `eager-auxiliary`, and `stream` modes, then every getter, the stream reader, raw transfer, render, CSV, structural edits, `copy_sheet`, adders and removers, `calculate_all`, save, and an eager reopen |
| `encrypted_open`  | Office encryption: CFB header fields, same-length edits of `EncryptionInfo` XML, agile and standard containers, wrong passwords, and encryption round-trips                                                                                                               |
| `vba`             | VBA project extraction (raw, mutated CFB, and inside a workbook) and the MS-OVBA decompressor fed by a token grammar                                                                                                                                                      |
| `numfmt`          | Number-format codes from a grammar with long digit, comma, and zero runs, through `format_number`, the workbook style path, render, and `TEXT()`                                                                                                                          |

`packages/sheetkit/__test__/security-codec-fuzz.spec.ts` fuzzes the Node.js
row-buffer codec (`buffer-codec.ts` and `sheet-data.ts`).


Mutation operators
------------------

The structure-aware driver applies five categories of mutations to workbook XML
and package parts:

 -  **Element**: delete, duplicate, swap open and close tags, place a stray
    close tag first, delete the close or start tag, nest an element in itself,
    nest unknown or `mc:AlternateContent` elements, swap with the next sibling,
    move first or last, strip attributes, rename, empty, wrap in CDATA, or
    comment out.
 -  **Attribute**: pool values (numeric extremes, cell references, entities,
    traversal paths, non-ASCII), apply same-length multi-byte replacement,
    expand runs, delete, insert thousands of distinct attributes, or insert
    very long names.
 -  **Text**: pool values, apply same-length multi-byte replacement, or expand
    runs.
 -  **Relationship targets**: point to other parts, aliases, external and
    traversal paths, or very long names.
 -  **Parts**: delete, empty, truncate, or inject a byte-order mark, UTF-16,
    `DOCTYPE` with entities, `NUL`, invalid UTF-8, padding, or duplicate
    entries.


Running
-------

Run the bounded stable suite (the same check that runs in CI):

~~~~ bash
cargo test -p sheetkit-core --features encryption --test security_structured_fuzz
~~~~

Run a longer stable campaign using `libFuzzer` sizes and a custom plan sequence:

~~~~ bash
SHEETKIT_FUZZ_PROFILE=full SHEETKIT_FUZZ_ITERATIONS=2000 SHEETKIT_FUZZ_SEED=7 \
  cargo test --release -p sheetkit-core --features encryption \
  --test security_structured_fuzz bounded_structured_campaign -- --nocapture
~~~~

Run a `libFuzzer` target directly with nightly Rust and `cargo-fuzz`:

~~~~ bash
cargo +nightly fuzz run package_api security/fuzz-corpus/package_api -- -timeout=10 -rss_limit_mb=2048
~~~~

The scheduled workflow `.github/workflows/fuzz.yml` runs all three weekly.


Adding a seed
-------------

Minimize the failing input and add it to `fuzz-corpus/<target>/` in the same
change that makes it replay cleanly.
