# Contributing to SheetKit

## Prerequisites

- **[mise](https://mise.jdx.dev/) 2026.9.2 or newer** -- installs the pinned Node.js (`.node-version`) plus pnpm, stable Rust, and [Mr Boxington](https://mr-boxington.jdx.dev/) (`mise.toml`). Cargo started from a mise-activated shell or with `mise exec -- cargo ...` runs through the Mr Boxington build cache
- Without mise: the latest stable **Rust toolchain** (rustc, cargo), **Node.js** >= 24, and the **pnpm** version named in `package.json` `packageManager`

## Repository Setup

```bash
git clone <repo-url>
cd sheetkit
mise install
pnpm install
cargo build --workspace
```

After cloning, verify that the full workspace builds and all tests pass:

```bash
cargo test --workspace
cargo clippy --workspace
cargo fmt --check
```

## Project Structure

```
sheetkit/
  crates/
    sheetkit-xml/      # XML schema types (serde-based OOXML mappings)
    sheetkit-core/     # Core business logic (all features implemented here)
    sheetkit/          # Public facade crate (re-exports from sheetkit-core)
  packages/
    sheetkit/          # Node.js bindings via napi-rs
  examples/
    rust/              # Rust usage examples
    node/              # Node.js usage examples
  docs/                # Documentation
```

## Build Commands

### Rust workspace

```bash
cargo build --workspace        # Build all crates
cargo test --workspace         # Run all Rust tests
cargo clippy --workspace       # Lint (must produce zero warnings)
cargo fmt --check              # Verify formatting
```

### Node.js bindings

```bash
cd packages/sheetkit

# Full build: napi (Rust cdylib) -> typecheck -> tsdown (transpile + declarations)
pnpm build

# Run the Node.js test suite
pnpm test
```

The `pnpm build` pipeline runs three steps in order: `build:napi` (compiles Rust and generates `binding.js`/`binding.d.ts`), `typecheck` (tsc --noEmit), and `build:ts` (tsdown transpiles `.ts` to `.js` and generates `.d.ts` declarations). The generated `.js` and `.d.ts` files are gitignored -- only TypeScript sources are committed.

## Heavy Tests

Some tests generate inputs of several gigabytes, such as worksheets and encrypted packages above 4 GiB. They are not part of CI or the regular gates, and they run only on demand with `SHEETKIT_HEAVY_TESTS=1`. Run them from the repository root:

```bash
pnpm test:heavy        # Rust heavy tests, then Node.js heavy tests
pnpm test:heavy:rust   # Rust only
pnpm test:heavy:node   # Builds the binding, then runs the Node.js heavy specs
```

`test:heavy:rust` runs `SHEETKIT_HEAVY_TESTS=1 cargo test --workspace --release --features sheetkit-core/encryption -- --ignored`, so it runs every ignored Rust test in the workspace. Ignored tests need `--release`; their inputs are too large for a debug build. Extra arguments are passed to the test binaries, so one test runs with:

```bash
pnpm test:heavy:rust heavy_reader_event_limit_matrix --exact
```

How the tests are marked:

- **Rust**: `#[ignore = "heavy: ..."]` plus a guard on the first line. Without `SHEETKIT_HEAVY_TESTS=1`, a heavy test run with `--ignored` fails at once with `heavy test: set SHEETKIT_HEAVY_TESTS=1 (see docs/contributing.md)`. Ignored tests still compile in every `cargo test`.
- **Node.js**: files named `__test__/*.heavy.spec.ts` wrap their suites in `describe.skipIf(process.env.SHEETKIT_HEAVY_TESTS !== '1')`. `pnpm test` type-checks them and reports them as skipped.

The tests write their files to the system temporary directory (set `TMPDIR` on Unix if needed). Allow at least 40 GiB of free temporary disk space for the full heavy-test run, and expect a long run. `SHEETKIT_HEAVY_KEEP_DIR` (optional) makes `heavy_trusted_encrypted_round_trip_above_4_gib` move its encrypted workbook into that directory instead of deleting it, so it can be opened in another application.

| Test | Location | What it checks |
| --- | --- | --- |
| `heavy_reader_event_limit_matrix` | `crates/sheetkit-core/tests/heavy_reader_limits_regression.rs` | The skipped-event budget at its limit on every reader path |
| `heavy_trusted_full_sheet_round_trip` | `crates/sheetkit-core/tests/heavy_trust_regression.rs` | A trusted sheet of 1,048,576 rows saves and reopens |
| `heavy_trusted_part_above_4_gib_uses_zip64` | `crates/sheetkit-core/tests/heavy_trust_regression.rs` | A part above 4 GiB is saved with ZIP64 |
| `heavy_serialized_part_above_4_gib_is_written_again_with_zip64` | `crates/sheetkit-core/src/workbook/trust_tests.rs` | A serialized part that passes 4 GiB is written again with ZIP64 |
| `heavy_agile_stream_above_4_gib`, `heavy_standard_stream_above_4_gib` | `crates/sheetkit-core/src/crypt/stream_tests.rs` | Streaming encryption and decryption above 4 GiB |
| `heavy_trusted_encrypted_round_trip_above_4_gib` | `crates/sheetkit-core/tests/heavy_encryption_regression.rs` | A trusted encrypted save and open above 4 GiB, and the untrusted refusal with the trust hint |
| `heavy_trusted_whole_column_workloads` | `crates/sheetkit-core/tests/heavy_formula_ranges_regression.rs` | Whole-column formulas over a full column of a trusted workbook |
| `trust-large-output.heavy.spec.ts` | `packages/sheetkit/__test__/` | Node.js outputs above the untrusted defaults, such as CSV above 64 MiB, on trusted workbooks, and the trust hint on untrusted ones |

`test:heavy:rust` also runs the release-only formula workloads in `crates/sheetkit-core/tests/formula_default_limits_regression.rs`. They are marked ignored because a debug build runs them too slowly, and they do not check `SHEETKIT_HEAVY_TESTS`.

## Development Workflow

SheetKit follows a TDD (Test-Driven Development) approach:

1. **Write tests first** that describe the expected behavior.
2. **Implement the feature** until all tests pass.
3. **Run the full verification checklist** before considering the work complete.

### Verification Checklist

Every change must pass all of the following before submission:

- [ ] `cargo build --workspace` -- compiles without errors
- [ ] `cargo test --workspace` -- all tests pass
- [ ] `cargo clippy --workspace` -- no warnings
- [ ] `cargo fmt --check` -- formatting is correct
- [ ] `cd packages/sheetkit && npx vitest run` -- Node.js tests pass (if bindings were changed)

Optional, not a gate (CI does not run it): `pnpm test:heavy` when a change touches large-input behavior, such as trust limits, ZIP64, encryption streaming, or the worksheet reader and writer.

## Code Style

### Rust

- Follow standard Rust conventions. Use `cargo fmt` for automated formatting.
- Note that `cargo fmt` may reformat files in crates you did not directly modify. Include those reformatted files in your commits.

### TypeScript / JavaScript

- Use oxlint for linting and oxfmt for formatting (`pnpm check`).
- ESM only for all JavaScript and TypeScript code.

### General Rules

- **English everywhere in code**: All variable names, string literals, comments, and example data values must be in English. Even demo or test data should use English strings (e.g., "Name", "Sales", "Employee List").
- **Doc comments**: Use `///` for Rust and `/** */` for TypeScript. Describe inputs, behavior, and outputs concisely.
- **Inline comments**: Only for logic that is not self-evident from the code itself.
- **No section markers or decorative comments**: Do not add comment banners, separators, or ornamental markers.

## Adding a New Feature

Follow these steps when implementing a new feature:

### Step 1: XML types (if needed)

If the feature requires new OOXML XML structures, add serde-based types to `crates/sheetkit-xml/src/`. Create a new file or extend an existing one depending on the OOXML part involved.

### Step 2: Core business logic

Implement the feature in `crates/sheetkit-core/src/`. Place the logic in its own module file (e.g., `feature_name.rs`) to minimize merge conflicts when multiple contributors work in parallel.

Write tests in `#[cfg(test)]` inline test modules within the same file. Tests should verify essential behaviors, not trivial properties.

Register the new module in `crates/sheetkit-core/src/lib.rs`.

### Step 3: Facade re-exports (if needed)

If the feature introduces new public types that end users should access, ensure they are re-exported through `crates/sheetkit/src/lib.rs`.

### Step 4: Node.js bindings

Add napi bindings in `packages/sheetkit/src/lib.rs`:

- Add `#[napi]` methods to the `Workbook` class that delegate to the core implementation.
- Define `#[napi(object)]` structs for any new configuration or result types.
- Use `Either` types for polymorphic parameters or return values.

Then update the TypeScript wrapper in `packages/sheetkit/index.ts`:

- Add corresponding methods to the `Workbook` class that delegate to `this.#native`.
- Add type annotations matching the napi-generated `binding.d.ts` signatures.
- Re-export any new types from `binding.js`.

### Step 5: Node.js tests

Add test cases in `packages/sheetkit/__test__/index.spec.ts` covering the new bindings.

### Step 6: Rebuild and verify

Rebuild the napi bindings and run the full verification checklist (see Section 5).

## Workspace Layout

### Cargo workspace

The Cargo workspace includes:

- `crates/sheetkit-xml`
- `crates/sheetkit-core`
- `crates/sheetkit`
- `packages/sheetkit` (the napi-rs crate, named `sheetkit-node` in Cargo.toml)
- `examples/rust`

### pnpm workspace

The pnpm workspace includes:

- `packages/*`
- `examples/*`

## Key Dependencies

| Crate | Purpose |
| --- | --- |
| `quick-xml` | XML parsing and serialization (with `serialize` and `overlapped-lists` features) |
| `serde` | Derive-based (de)serialization for XML types |
| `zip` | ZIP archive handling for .xlsx files (with `deflate` feature) |
| `thiserror` | Ergonomic error type definitions |
| `nom` | Formula string parsing (produces an AST) |
| `napi` / `napi-derive` | Node.js native addon bindings (v3, no compat-mode) |
| `jiff` | Public Rust civil date/time types and system clock/time-zone handling |
| `tempfile` | Temporary file creation in tests |
| `pretty_assertions` | Improved assertion diff output in tests |

## Common Gotchas

### cargo fmt side effects

`cargo fmt` may reformat files in crates you did not directly change. Always check `git diff` after formatting and include any reformatted files in your commit.

### ZIP compression options

When writing ZIP entries, always use:

```rust
SimpleFileOptions::default().compression_method(CompressionMethod::Deflated)
```

### Build pipeline

`pnpm build` runs three steps: `build:napi` (Rust + napi codegen producing `binding.js`/`binding.d.ts`) -> `typecheck` (tsc --noEmit) -> `build:ts` (tsdown transpiles `.ts` to `.js` and generates `.d.ts`). The TypeScript sources (`index.ts`, `buffer-codec.ts`, `sheet-data.ts`) are committed; the generated `.js` and `.d.ts` outputs are gitignored.

### File organization

Place new features in their own source files rather than adding to existing large files (especially `workbook.rs`). This reduces merge conflicts when multiple people work on different features simultaneously.

### Staging files for commits

Stage only the specific files you changed. Do not use `git add -A` or `git add .`, as these can accidentally include generated files, test output, or other unintended changes.

### Test output files

Any `.xlsx` files generated by tests are gitignored and should not be committed to the repository.

### Namespace prefix handling

Some OOXML namespace prefixes (`dc:`, `dcterms:`, `cp:`, `vt:`) cannot be handled by serde and require manual quick-xml Writer/Reader code. If your feature involves document properties or similar namespace-prefixed elements, you will need to write manual serialization/deserialization logic.

### Formula parser

The formula parser uses the `nom` crate, not a hand-written parser. If you need to extend formula support, familiarize yourself with nom combinators in `crates/sheetkit-core/src/formula/parser.rs`.
