Contributing to SheetKit
========================

Prerequisites
-------------

You need the following tools to build and test SheetKit:

 -  **[mise] 2026.9.2 or newer**: Installs the pinned Node.js version
    (`.node-version`), pnpm, stable Rust, and [Mr Boxington] as configured in
    `mise.toml`. Cargo commands run from a mise-activated shell or with
    `mise exec -- cargo ...` use the Mr Boxington build cache.
 -  **Manual setup without mise**: Install the latest stable **Rust toolchain**
    (`rustc`, `cargo`) with the `wasm32-wasip1` target
    (`rustup target add wasm32-wasip1`), **Node.js** 24 or newer, and the
    **pnpm** version specified in `package.json` `packageManager`. The
    `wasm32-wasip1` target is required by `pnpm -r build` for the WebAssembly
    package.

[mise]: https://mise.jdx.dev/
[Mr Boxington]: https://mr-boxington.jdx.dev/


Repository setup
----------------

Clone the repository, install the toolchain and JavaScript dependencies, and
build the Rust workspace:

~~~~ bash
git clone https://github.com/Nebu1eto/sheetkit.git
cd sheetkit
mise install
pnpm install
cargo build --workspace
~~~~

After the initial build succeeds, verify that all Rust tests, lints, and
formatting checks pass:

~~~~ bash
cargo test --workspace --features sheetkit-core/encryption
cargo clippy --workspace -- -D warnings
cargo fmt --check
~~~~


Project structure
-----------------

The repository separates XML schema types, core spreadsheet logic, language
bindings, examples, and documentation into the following directories:

~~~~ text
sheetkit/
  crates/
    sheetkit-xml/      # XML schema types (serde-based OOXML mappings)
    sheetkit-core/     # Core business logic (all features implemented here)
    sheetkit/          # Public facade crate (re-exports from sheetkit-core)
  packages/
    sheetkit/          # Node.js bindings via napi-rs
    wasm/              # WebAssembly build of the binding (@sheetkit/wasm)
    browser/           # Browser package on the WebAssembly build (@sheetkit/browser)
  examples/
    rust/              # Rust usage examples
    node/              # Node.js usage examples
    web/               # Vite page running @sheetkit/browser in a module worker
  docs/                # Documentation
~~~~


Build commands
--------------

### Rust workspace

Run these commands from the repository root to build, test, lint, and
format-check the Rust crates:

~~~~ bash
cargo build --workspace                                 # Build all crates
cargo test --workspace --features sheetkit-core/encryption  # Run all Rust tests
cargo clippy --workspace -- -D warnings                 # Lint (zero warnings allowed)
cargo fmt --check                                       # Verify formatting
~~~~

### Node.js bindings

Run `pnpm build` and `pnpm test` inside `packages/sheetkit` to compile the
native binding and run the Node.js test suite:

~~~~ bash
cd packages/sheetkit

# Full build: napi (Rust cdylib) -> typecheck -> tsdown (transpile + declarations)
pnpm build

# Run the Node.js test suite
pnpm test
~~~~

The `pnpm build` pipeline runs three steps in order:

1.  `build:napi` compiles Rust and generates `binding.js` and `binding.d.ts`.
2.  `typecheck` runs `tsc --noEmit`.
3.  `build:ts` runs `tsdown` to transpile `.ts` files to `.js` and emit `.d.ts`
    declarations.

The TypeScript source files (`index.ts`, `buffer-codec.ts`, `sheet-data.ts`,
`open-options.ts`, `platform.ts`, and the export and import modules) and the
generated `binding.js`/`binding.d.ts` files are committed to Git, while the
`.js` and `.d.ts` outputs produced by `tsdown` are gitignored. Commit the
regenerated `binding.d.ts` with every binding change because CI rebuilds it and
fails on diffs, and `@sheetkit/wasm` derives its declarations from it.

### WebAssembly and browser packages

Running `pnpm -r build` from the repository root builds every package in
dependency order: `@sheetkit/node`, `@sheetkit/wasm`, `@sheetkit/browser`, and
`examples/web`. Use the package filters below to build or test an individual
package:

~~~~ bash
pnpm --filter @sheetkit/wasm build      # cargo build for wasm32-wasip1 -> typecheck -> tsdown
pnpm --filter @sheetkit/wasm test       # Loader tests
pnpm --filter @sheetkit/browser build   # Copy the wrapper -> typecheck -> tsdown
pnpm --filter @sheetkit/browser test    # Browser package tests
pnpm --filter @sheetkit/browser typecheck:declarations   # API parity with @sheetkit/node
~~~~

`@sheetkit/wasm` derives its declarations from
`packages/sheetkit/binding.d.ts`, and `@sheetkit/browser` compiles against the
built `@sheetkit/wasm`, so build `@sheetkit/node` and `@sheetkit/wasm` first or
run `pnpm -r build`. See
[Architecture](./architecture.md#browser-packages-packages-wasm-packages-browser)
for how the packages connect. CI fails if `dist/sheetkit.wasm` exceeds
`WASM_SIZE_BUDGET` (13 MiB) in `.github/workflows/ci.yml`; raise the budget
only intentionally.

Two additional test suites run from the repository root after `pnpm -r build`:

~~~~ bash
pnpm test:wasm      # Run the Node.js spec suite against the WebAssembly binding in Node.js
pnpm test:browser   # Run Vitest browser mode in headless Chromium, Firefox, and WebKit
~~~~

`test:wasm` first typechecks its binding shim in
`packages/sheetkit/__test__/wasm`. By design, it skips one more test than
`pnpm test` because that test requires an in-progress save, which cannot occur
in a single-threaded module. `test:browser` drives browsers through Playwright,
so install the Playwright browsers once before running it:

~~~~ bash
pnpm --filter @sheetkit/browser exec playwright install chromium firefox webkit
~~~~


Heavy tests
-----------

Some tests generate inputs of several gigabytes, such as worksheets and
encrypted packages above 4 GiB. They are not part of CI or the standard
verification gates, so run them on demand with `SHEETKIT_HEAVY_TESTS=1` from
the repository root when modifying large-input paths:

~~~~ bash
pnpm test:heavy        # Rust heavy tests, then Node.js heavy tests
pnpm test:heavy:rust   # Rust heavy tests only
pnpm test:heavy:node   # Builds the binding, then runs the Node.js heavy specs
~~~~

How heavy tests are configured and run:

 -  **Activation**: Both Rust and Node.js heavy suites check
    `SHEETKIT_HEAVY_TESTS=1`. The root `pnpm test:heavy*` scripts set this
    variable automatically.
 -  **Rust**: Tests are marked with `#[ignore = "heavy: ..."]` and check
    `SHEETKIT_HEAVY_TESTS=1` on their first line. Running `--ignored` without
    `SHEETKIT_HEAVY_TESTS=1` fails immediately with
    `heavy test: set SHEETKIT_HEAVY_TESTS=1 (see docs/contributing.md)`.
    Ignored tests still compile on every `cargo test` run, and require
    `--release` because their inputs are too large for debug builds.
 -  **Other ignored Rust tests**: `pnpm test:heavy:rust` runs
    `SHEETKIT_HEAVY_TESTS=1 cargo test --workspace --release --features sheetkit-core/encryption -- --ignored`,
    which also executes the release-only formula workloads in
    `crates/sheetkit-core/tests/formula_default_limits_regression.rs` (marked
    `#[ignore]` because debug builds run them too slowly; they do not check
    `SHEETKIT_HEAVY_TESTS`).
 -  **Node.js**: Files named `__test__/*.heavy.spec.ts` wrap their suites in
    `describe.skipIf(process.env.SHEETKIT_HEAVY_TESTS !== '1')`. Normal
    `pnpm test` runs still typecheck these files and report them as skipped.
 -  **Disk space and retention**: Tests write inputs to the system temporary
    directory (set `TMPDIR` on Unix if needed). Reserve at least 40 GiB of free
    temporary disk space for a full run, and expect long execution times.
    Setting `SHEETKIT_HEAVY_KEEP_DIR` moves the workbook produced by
    `heavy_trusted_encrypted_round_trip_above_4_gib` into that directory
    instead of deleting it so you can open it in another application.

Pass extra arguments to run a single Rust heavy test:

~~~~ bash
pnpm test:heavy:rust heavy_reader_event_limit_matrix --exact
SHEETKIT_HEAVY_TESTS=1 cargo test -p sheetkit-core --release --features encryption --test heavy_encryption_regression -- --ignored --exact heavy_trusted_encrypted_round_trip_above_4_gib
~~~~

The heavy test inventory covers these targets:

| Test                                                                  | Location                                                        | What it checks                                                                      |
| --------------------------------------------------------------------- | --------------------------------------------------------------- | ----------------------------------------------------------------------------------- |
| `heavy_reader_event_limit_matrix`                                     | `crates/sheetkit-core/tests/heavy_reader_limits_regression.rs`  | Skipped-event budget at its limit on every reader path                              |
| `heavy_trusted_full_sheet_round_trip`                                 | `crates/sheetkit-core/tests/heavy_trust_regression.rs`          | Trusted sheet of 1,048,576 rows saves and reopens                                   |
| `heavy_trusted_part_above_4_gib_uses_zip64`                           | `crates/sheetkit-core/tests/heavy_trust_regression.rs`          | Part above 4 GiB is saved with ZIP64                                                |
| `heavy_serialized_part_above_4_gib_is_written_again_with_zip64`       | `crates/sheetkit-core/src/workbook/trust_tests.rs`              | Serialized part passing 4 GiB is rewritten with ZIP64                               |
| `heavy_agile_stream_above_4_gib`, `heavy_standard_stream_above_4_gib` | `crates/sheetkit-core/src/crypt/stream_tests.rs`                | Streaming encryption and decryption above 4 GiB                                     |
| `heavy_trusted_encrypted_round_trip_above_4_gib`                      | `crates/sheetkit-core/tests/heavy_encryption_regression.rs`     | Trusted encrypted save and open above 4 GiB, plus untrusted refusal with trust hint |
| `heavy_trusted_whole_column_workloads`                                | `crates/sheetkit-core/tests/heavy_formula_ranges_regression.rs` | Whole-column formulas over a full column of a trusted workbook                      |
| `heavy_trusted_stream_exceeds_default_formula_text`                   | `crates/sheetkit-core/tests/stream_writer_semantics.rs`         | Trusted stream writer accepts more formula text than the untrusted default          |
| `trust-large-output.heavy.spec.ts`                                    | `packages/sheetkit/__test__/`                                   | Node.js outputs above untrusted defaults (such as CSV above 64 MiB) and trust hints |


Differential and fidelity tests
-------------------------------

Three test modules of `sheetkit-core` compare the fast code paths with a simple
reference on generated input: `workbook/io/reader_differential.rs`,
`workbook/io/writer_differential.rs`, and `formula/range_differential.rs`. They
run 1,000, 1,000, and 200 cases by default. Set `SHEETKIT_DIFF_CASES` to change
the number, for example to search longer after you change a reader:

~~~~ bash
SHEETKIT_DIFF_CASES=20000 cargo test --release -p sheetkit-core \
  --features encryption --lib differential
~~~~

The weekly Fuzz workflow runs them with 20,000 documents and 2,000 range cases
in release mode, next to the `cargo-fuzz` targets.

`crates/sheetkit-core/tests/package_fidelity.rs` guards the content of opened
files. It applies each edit scenario to a workbook in every read mode and
compares the parts before and after. A failure lists the lost element or
attribute with its scenario, mode, part, and location. To cover more content:

1.  Add the content to `tests/support/rich_fixture.rs` as literal XML, following
    the element order and types of the standard.
2.  Run the test. Each loss it reports is a defect to fix.
3.  If losing the content is correct, for example because it is recomputed, add
    an entry with its reason to `ALLOWED` in `tests/support/xml_inventory.rs`.
4.  For a new kind of edit, add an entry to `SCENARIOS` in the test, with a
    check that the edit is visible after reopening.


Development workflow
--------------------

SheetKit follows a test-driven development (TDD) workflow:

1.  **Write tests first** describing the expected behavior.
2.  **Implement the feature** until all tests pass.
3.  **Run the verification checklist** before considering the change complete.

### Verification checklist                             {#verification-checklist}

Run every gate affected by your change; CI runs all of them:

 -  [ ] `cargo build --workspace`: compiles without errors.
 -  [ ] `cargo clippy --workspace -- -D warnings`: passes with zero warnings.
 -  [ ] `cargo clippy -p sheetkit --features cli -- -D warnings` and
    `cargo clippy -p sheetkit-core --all-targets -- -D warnings`: check the CLI,
    the tests, and the build without encryption.
 -  [ ] `cargo fmt --check`: passes formatting checks.
 -  [ ] `cargo test --workspace --features sheetkit-core/encryption`: passes
    all Rust tests except those of the CLI.
 -  [ ] `cargo test -p sheetkit --features cli`: passes the CLI tests.
 -  [ ] `RUSTDOCFLAGS="-D warnings" cargo doc --no-deps --workspace`: builds
    rustdoc with zero warnings.
 -  [ ] `pnpm check`: passes `oxlint`, `oxfmt --check`, `hongdown --check`, and
    typechecking of the lint rules, `scripts`, `examples/node`,
    `benchmarks/node`, and `docs/.vitepress`.
 -  [ ] `pnpm check:snippets`: compiles the Rust snippets of `README.md` and the
    English documentation and fails on any error or warning. Run it when you
    change a snippet or a public Rust API. A block without `fn main` may use a
    value of an earlier block on the page when the script lists it in
    `contextValues`. Mark a block that must not be compiled as `rust,ignore`.
 -  [ ] `pnpm lint:md`: passes Markdown lint and formatting checks
    (`hongdown --check`).
 -  [ ] `pnpm -r build`: builds all packages in dependency order.
 -  [ ] `pnpm test` and `pnpm --filter @sheetkit/node typecheck:declarations`:
    pass Node.js tests and declaration checks.
 -  [ ] `pnpm --filter @sheetkit/wasm test`,
    `pnpm --filter @sheetkit/browser test`,
    `pnpm --filter @sheetkit/browser typecheck:declarations`, `pnpm test:wasm`,
    and `pnpm test:browser`: pass WebAssembly and browser suites.
 -  [ ] `pnpm docs:build`: builds the documentation with zero warnings.

Optional (not a CI gate): run `pnpm test:heavy` when changing large-input
behavior such as trust limits, ZIP64, encryption streaming, or worksheet
readers and writers. For benchmark regression thresholds and baseline capture
instructions, see [`benchmarks/KPI.md`].

[`benchmarks/KPI.md`]: https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/KPI.md


Code style
----------

### Rust

 -  Follow standard Rust conventions and run `cargo fmt` for automated
    formatting.
 -  Check `git diff` after running `cargo fmt`, because it can reformat files
    in crates you did not modify directly. Include those reformatted files in
    your commit.

### TypeScript and JavaScript

 -  Use `oxlint` for linting and `oxfmt` for formatting via `pnpm check` (or
    `pnpm check:write` to apply fixes).
 -  Use ESM only for all JavaScript and TypeScript code.

### Markdown and documentation

 -  Format and check Markdown files with `hongdown` using `pnpm lint:md`
    (`hongdown --check`) or `pnpm format:md` (`hongdown --write`). Rules live
    in `.hongdown.toml`.

### General rules

 -  **English everywhere in code**: All variable names, string literals,
    comments, and test data must be in English (for example, `"Name"`,
    `"Sales"`, `"Employee List"`).
 -  **Doc comments**: Use `///` in Rust and `/** */` in TypeScript. State
    inputs, behavior, and outputs concisely.
 -  **Inline comments**: Add comments only when logic is not self-evident from
    the code.
 -  **No decorative comments**: Avoid comment banners, separator lines, or
    emoji anywhere.


Adding a new feature
--------------------

Follow these steps when implementing a new feature across Rust and Node.js:

### Step 1: XML types (if needed)

If the feature requires new OOXML XML structures, add serde-based types in
`crates/sheetkit-xml/src/`. Create a new module or extend an existing one
depending on the OOXML part involved.

### Step 2: Core business logic

Implement the feature in `crates/sheetkit-core/src/`. Place new features in
their own module file (for example, `feature_name.rs`) rather than adding to
large existing modules such as `crates/sheetkit-core/src/workbook/` to minimize
merge conflicts when multiple contributors work in parallel.

Write inline unit tests in `#[cfg(test)]` modules inside the same file to
verify core behaviors, then register the new module in
`crates/sheetkit-core/src/lib.rs`.

### Step 3: Facade re-exports (if needed)

If the feature introduces public types that end users need to import, re-export
them from `crates/sheetkit/src/lib.rs`.

### Step 4: Node.js bindings

Add napi bindings in `packages/sheetkit/src/lib.rs`:

 -  Add `#[napi]` methods to `Workbook` that delegate to the core
    implementation.
 -  Define `#[napi(object)]` structs for new configuration or result types.
 -  Use `Either` types for polymorphic parameters or return values.

Next, update the TypeScript wrapper in `packages/sheetkit/index.ts`:

 -  Add matching methods to `Workbook` that delegate to `this.#native`.
 -  Add TypeScript annotations matching the napi-generated `binding.d.ts`
    signatures.
 -  Re-export new public types from `binding.js`.

WebAssembly declarations and the browser wrapper derive from these files during
`pnpm -r build`, so new methods do not need duplicate bindings for
`@sheetkit/wasm` or `@sheetkit/browser`. However, route any runtime-specific
API (`Buffer`, `node:*` modules, or anything missing in browsers) through
`packages/sheetkit/platform.ts` and add its web implementation in
`packages/browser/src/platform.ts` so the browser build compiles and behaves
identically.

### Step 5: Node.js tests

Add test cases in a feature-specific spec file under
`packages/sheetkit/__test__/*.spec.ts` (for example, `sparkline.spec.ts`,
`vba.spec.ts`, or `trust-level.spec.ts`). Tests of a general workbook feature
belong in `packages/sheetkit/__test__/features/<feature>.spec.ts`, such as
`features/cells.spec.ts`.

### Step 6: Rebuild and verify

Rebuild the bindings and run the full
[verification checklist](#verification-checklist).


Workspace layout
----------------

### Cargo workspace

The Cargo workspace contains these members:

 -  `crates/sheetkit-xml`
 -  `crates/sheetkit-core`
 -  `crates/sheetkit`
 -  `packages/sheetkit` (the napi-rs crate, named `sheetkit-node` in
    `Cargo.toml`)
 -  `examples/rust`
 -  `benchmarks/rust` and `benchmarks/rust-comparison`
 -  `vendor/zip` (vendored ZIP fork)

### pnpm workspace

The pnpm workspace contains these package groups:

 -  `packages/*`
 -  `examples/*`
 -  `benchmarks/*`


Dependencies
------------

The table below lists the main crates used across the Rust workspace:

| Crate                  | Purpose                                                                          |
| ---------------------- | -------------------------------------------------------------------------------- |
| `quick-xml`            | XML parsing and serialization (with `serialize` and `overlapped-lists` features) |
| `serde`                | Derive-based serialization and deserialization for XML types                     |
| `zip`                  | ZIP archive handling for `.xlsx` files (with `deflate` feature)                  |
| `thiserror`            | Derive macros for error type definitions                                         |
| `nom`                  | Formula string parsing into an AST                                               |
| `napi` / `napi-derive` | Node.js native addon bindings (v3, no compat-mode)                               |
| `jiff`                 | Public Rust civil date and time types plus system clock and time-zone handling   |
| `tempfile`             | Temporary spool files and test files; maps to `TMPDIR` on WASI                   |
| `pretty_assertions`    | Readable assertion diffs in tests                                                |


Common gotchas
--------------

### ZIP compression options

When writing ZIP entries, always pass the deflated compression method:

~~~~ rust
SimpleFileOptions::default().compression_method(CompressionMethod::Deflated)
~~~~

### Staging files for commits

Stage only the specific files you changed. Never run `git add -A` or
`git add .`, because they can pick up generated outputs, test files, or
unrelated edits.

### Test output files

Any `.xlsx` files created by tests outside `fixtures/` are gitignored and must
not be committed.

### Namespace prefix handling

Certain OOXML namespace prefixes (`dc:`, `dcterms:`, `cp:`, `vt:`) cannot be
serialized or deserialized automatically by `serde` and require manual
`quick-xml` reader and writer code.

### Formula parser

The formula parser in `crates/sheetkit-core/src/formula/parser.rs` reads
literals, references, and function names with `nom` combinators, while
`parse_expr` keeps nested expressions on explicit heap stacks instead of
recursing. Keep new formula syntax off the native call stack because on
WebAssembly that stack belongs to the JavaScript engine and is small.
