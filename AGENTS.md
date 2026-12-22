SheetKit Agent Guide
====================

SheetKit reads and writes Excel `.xlsx` files. Rust owns all logic; Node.js
bindings wrap it with napi-rs.


Layout
------

 -  `crates/sheetkit-xml`: serde XML types for OOXML.
 -  `crates/sheetkit-core`: all business logic (workbook, cells, styles,
    formulas, charts, streaming, encryption behind the `encryption` feature).
 -  `crates/sheetkit`: public facade that re-exports `sheetkit-core`.
 -  `packages/sheetkit`: napi cdylib plus the TypeScript wrapper (`index.ts`,
    and the modules it imports: `export-*.ts`, `import-json.ts`,
    `column-names.ts`, `buffer-codec.ts`, `sheet-data.ts`, `open-options.ts`,
    `platform.ts`). `binding.js`/`binding.d.ts` and the `.js`/`.d.ts` next to
    the sources are generated.
 -  `packages/wasm` (`@sheetkit/wasm`): the same binding crate built for
    `wasm32-wasip1` with emnapi, plus its loader. Output in `dist/`.
 -  `packages/browser` (`@sheetkit/browser`): the Node wrapper compiled against
    a web `platform.ts` on `@sheetkit/wasm`. Everything in `src/` except
    `platform.ts` is a generated copy of the wrapper: edit the wrapper in
    `packages/sheetkit`, and route runtime-specific APIs through `platform.ts`
    on both sides.
 -  `examples/` (`node`, `rust`, `web`: Vite and a module Web Worker),
    `benchmarks/`, `docs/` (VitePress, English and Korean),
    `tools/oxlint/anti-slop` (vendored lint rules; see its `UPSTREAM.md`).

Toolchain: `mise` 2026.9.2+ provides Node.js (`.node-version`) plus pnpm,
stable Rust through rustup with the `wasm32-wasip1` target, and Mr Boxington
(`mise.toml`). Cargo started through mise (`mise exec -- cargo ...` or an
activated shell) runs through the mbx build cache. Node.js 24 is the minimum
supported runtime, so keep `@types/node` on 24.x and avoid newer APIs.


Working rules
-------------

 -  Do the requested change and the validation it needs without asking first.
    Ask only when missing input would change the outcome. Confirm before
    destructive actions, publishing, releases, or dependency and toolchain
    changes the request did not cover.
 -  Keep the diff to the request. Do not fix, refactor, or extend nearby code,
    and add tests only for behavior that the change introduces or protects.
 -  Rust and Node.js APIs must behave identically: defaults, return values, and
    errors. A change on one side updates the other.
 -  Zero tolerance for diagnostics: no warning or error from any linter,
    formatter, type checker, compiler, or test may remain. Fix the cause. Never
    suppress with disable comments, `@ts-ignore`/`@ts-expect-error`, `any`,
    assertion chains, rule downgrades, or new ignore patterns.
 -  Prefer targeted edits to whole-file rewrites.


Code style
----------

 -  English for all identifiers, strings, comments, and example data, including
    demos and tests.
 -  Doc comments (`///`, `/** */`) state inputs, behavior, and outputs briefly.
    Inline comments only for non-obvious logic. No decorative comments or emoji
    anywhere.
 -  TypeScript: ESM only, no hand-written `.js`/`.mjs`/`.cjs`, no non-null `!`
    (use `assert(value != null)` from `node:assert`). Scripts run with `tsx`;
    library code builds with tsdown.
 -  Korean docs (`docs/ko/`, `README.ko.md`): polite declarative endings only
    (`~합니다/~됩니다/~입니다/~세요`), never `~이다/~한다/~된다`. Keep common
    technical terms untranslated. Code blocks may carry Korean comments;
    identifiers and data stay English.
 -  Documentation prose: always read the `effective-writing` skill before
    drafting or editing any documentation, and write natural, idiomatic English
    and Korean prose for software engineers.


Commands and gates
------------------

Run everything relevant to the change before reporting completion; CI runs the
same set.

~~~~ bash
cargo build --workspace
cargo clippy --workspace -- -D warnings
cargo clippy -p sheetkit --features cli -- -D warnings
cargo clippy -p sheetkit-core --all-targets -- -D warnings   # without encryption
cargo fmt --check
cargo test --workspace --features sheetkit-core/encryption
cargo test -p sheetkit --features cli
RUSTDOCFLAGS="-D warnings" cargo doc --no-deps --workspace
pnpm check            # oxlint + oxfmt --check + hongdown --check + typecheck of lint rules, scripts, examples
pnpm check:snippets   # compiles the Rust snippets of README.md and docs/
pnpm lint:md          # hongdown --check (Markdown lint and format gate)
pnpm format:md        # hongdown --write (format Markdown files)
pnpm -r build         # node (napi build -> tsc --noEmit -> tsdown), wasm, browser, examples/web
pnpm --filter @sheetkit/node typecheck:declarations
pnpm test             # vitest for the Node.js binding
pnpm --filter @sheetkit/wasm test
pnpm --filter @sheetkit/browser test
pnpm --filter @sheetkit/browser typecheck:declarations
pnpm test:wasm        # the Node.js suite on the WebAssembly binding
pnpm test:browser     # Chromium, Firefox, WebKit; once: pnpm --filter @sheetkit/browser exec playwright install
pnpm docs:build       # rustdoc (warnings are errors) + typedoc + VitePress
~~~~

Optional, not a gate (CI does not run it): `pnpm test:heavy` runs the
large-input tests with `SHEETKIT_HEAVY_TESTS=1`; see docs/contributing.md.

`SHEETKIT_DIFF_CASES` sets the number of generated cases of the differential
tests in `sheetkit-core`. Set it to a small number such as 500 for a quick local
run; the weekly Fuzz workflow runs the full counts in release mode.

`pnpm check:write` applies lint autofixes and formatting. Update `docs/` when a
public API changes.


Commits
-------

Use the `commit` skill. Subject
`[<crate-or-package>] <type>(#<issue>): <summary>` (`[*]` for repo-wide, omit
the issue segment when unknown), body of `- <what and why>` bullets, all lines
at most 72 characters, `Assisted-by: <agent>:<model>` and `Signed-off-by`
trailers, signed when signing is configured. Stage files explicitly; never
`git add -A` or `git add .`. See `AI_POLICY.md`.


Facts that are easy to get wrong
--------------------------------

 -  The XML declaration is prepended by hand:
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`.
 -  `dc:`, `dcterms:`, `cp:`, and `vt:` prefixes need manual quick-xml readers
    and writers; serde does not handle the namespaces.
 -  `sharedStrings.xml` is optional; use `Sst::default()` when absent.
 -  ZIP entries use
    `SimpleFileOptions::default().compression_method(CompressionMethod::Deflated)`.
 -  Encrypted files are OLE/CFB containers: ZIP starts with `PK\x03\x04`, CFB
    with `D0CF11E0A1B11AE1`. Node bindings always enable `encryption`.
 -  `cargo fmt` may touch other crates; include those files in the commit.
 -  Test output `.xlsx` files are gitignored except under `fixtures/`.
 -  `packages/wasm/dist/binding.d.ts` is derived from
    `packages/sheetkit/binding.d.ts`, which `napi build` regenerates, so
    `@sheetkit/wasm` dev-depends on `@sheetkit/node` and `pnpm -r build` runs
    node, wasm, browser, then `examples/web`. `@sheetkit/node` must not depend
    on `@sheetkit/wasm`; the `test:wasm` shim reaches `packages/wasm/dist` by
    relative path.
 -  On wasm a Rust panic traps and cannot be caught; the loader then latches
    the instance and every later call throws. Bound recursion and avoid panics
    rather than relying on `catch_unwind`.
 -  Import `module_init` unqualified in the binding: a test scans for lines
    starting with `#[napi` as exported methods, and
    `#[napi_derive::module_init]` would match.
