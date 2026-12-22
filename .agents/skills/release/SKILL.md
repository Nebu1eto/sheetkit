---
name: release
description: >-
  Create and publish a new version release for the SheetKit project.
  Use when bumping version, building, committing, tagging, pushing,
  and creating a GitHub draft release with an auto-generated changelog.
  Takes a version argument (e.g., /release 0.3.0).
---

Release skill
=============

This skill automates the release process for the SheetKit project.
All releases are created from the `main` branch.


Prerequisites
-------------

Before starting a release:

1.  Ensure you are on the `main` branch and it is up to date:

    ~~~~ bash
    git checkout main
    git pull origin main
    ~~~~

2.  Run the Rust verification suite:

    ~~~~ bash
    cargo build --workspace
    cargo test --workspace --features sheetkit-core/encryption
    cargo test -p sheetkit --features cli
    cargo clippy --workspace -- -D warnings
    cargo clippy -p sheetkit --features cli -- -D warnings
    cargo fmt --check
    ~~~~

3.  Build the Node.js bindings and all workspace packages:

    ~~~~ bash
    pnpm -r build
    ~~~~

4.  Run Node.js lint and tests across the workspace:

    ~~~~ bash
    pnpm check
    pnpm -r test
    ~~~~

    `pnpm check` runs oxlint, oxfmt, hongdown, and the type checks of the
    lint rules and scripts.
    `pnpm -r test` runs the Vitest suites of `@sheetkit/node`,
    `@sheetkit/wasm`, and `@sheetkit/browser`. Also run the two
    WebAssembly lanes:

    ~~~~ bash
    pnpm test:wasm
    pnpm test:browser
    ~~~~


Step 1: Bump versions
---------------------

The version must be updated in **all** of the following files.
Do **not** modify generated files (e.g., `packages/sheetkit/index.js`,
`packages/sheetkit/index.d.ts` — these are built from TypeScript sources).

### Cargo workspace

In `Cargo.toml` (workspace root), update **four** version fields:

~~~~ toml
[workspace.package]
version = "X.Y.Z"

[workspace.dependencies]
sheetkit-xml = { version = "X.Y.Z", path = "crates/sheetkit-xml" }
sheetkit-core = { version = "X.Y.Z", path = "crates/sheetkit-core" }
zip = { package = "sheetkit-zip", version = "=X.Y.Z", path = "vendor/zip", ... }
~~~~

### Vendored ZIP fork

`sheetkit-zip` is versioned in lockstep with SheetKit. In both
`vendor/zip/Cargo.toml` and `vendor/zip/Cargo.toml.orig`, update:

~~~~ toml
version = "X.Y.Z"
~~~~

The release workflow fails before publishing anything when the fork
version or the `=X.Y.Z` requirement differs from the workspace version.

### Node.js native addon crate

In `packages/sheetkit/Cargo.toml`, update:

~~~~ toml
version = "X.Y.Z"
~~~~

### Node.js main package

In `packages/sheetkit/package.json`, update the top-level version
**and** all 8 optional dependency versions:

~~~~ json
{
  "version": "X.Y.Z",
  "optionalDependencies": {
    "@sheetkit/node-darwin-x64": "X.Y.Z",
    "@sheetkit/node-darwin-arm64": "X.Y.Z",
    "@sheetkit/node-win32-x64-msvc": "X.Y.Z",
    "@sheetkit/node-win32-arm64-msvc": "X.Y.Z",
    "@sheetkit/node-linux-x64-gnu": "X.Y.Z",
    "@sheetkit/node-linux-arm64-gnu": "X.Y.Z",
    "@sheetkit/node-linux-x64-musl": "X.Y.Z",
    "@sheetkit/node-linux-arm64-musl": "X.Y.Z"
  }
}
~~~~

### Platform-specific packages

Update `"version"` in each of the 8 platform package.json files:

 -  `packages/darwin-arm64/package.json`
 -  `packages/darwin-x64/package.json`
 -  `packages/linux-arm64-gnu/package.json`
 -  `packages/linux-arm64-musl/package.json`
 -  `packages/linux-x64-gnu/package.json`
 -  `packages/linux-x64-musl/package.json`
 -  `packages/win32-arm64-msvc/package.json`
 -  `packages/win32-x64-msvc/package.json`

### WebAssembly and browser packages

Update `"version"` in `packages/wasm/package.json` and
`packages/browser/package.json`. Leave the `workspace:*` dependency of
`@sheetkit/browser` on `@sheetkit/wasm` as it is; pnpm rewrites it to the
exact version on publish, and the release workflow checks the result.

### Example packages

Update `"version"` in `examples/node/package.json` and
`examples/web/package.json`.

> **Note:** Do not update `benchmarks/node/package.json` — it is a
> private package with its own independent version.

### Documentation and READMEs

Search all documentation files for hardcoded SheetKit version references
and update them to the new version using the full **major.minor.patch**
format (e.g., `0.4.0`).

Files that typically contain version references:

 -  `README.md` — Rust installation example (`sheetkit = "X.Y.Z"`)
 -  `README.ko.md` — same as above
 -  `docs/getting-started.md` — Rust dependency example
 -  `docs/ko/getting-started.md` — same as above
 -  `docs/guide/basic-operations.md` — Rust dependency example
 -  `docs/ko/guide/basic-operations.md` — same as above
 -  `docs/guide/index.md` — Rust dependency example
 -  `docs/ko/guide/index.md` — same as above

To find all occurrences, run:

~~~~ bash
grep -rn 'sheetkit\s*=\s*"[0-9]' README.md README.ko.md docs/
grep -rn 'sheetkit.*version\s*=\s*"[0-9]' README.md README.ko.md docs/
~~~~

Update every match to the new version.  Do **not** change
toolchain versions (Node.js, Rust) or other unrelated version numbers
in documentation.


Step 2: Build and verify
------------------------

Run these commands in order to rebuild everything with the new version:

~~~~ bash
pnpm install
pnpm -r build
cargo build --workspace
cargo metadata --format-version 1 --manifest-path fuzz/Cargo.toml > /dev/null
~~~~

The builds write the new version into `Cargo.lock` and
`packages/sheetkit/binding.js`. The last command does the same for
`fuzz/Cargo.lock`, which belongs to a separate Cargo workspace.

Then run lint/format checks:

~~~~ bash
pnpm check:write
cargo fmt --check
cargo clippy --workspace -- -D warnings
~~~~

If `pnpm check:write` modifies any files, those changes should be
included in the release commit.

Finally, run the test suites:

~~~~ bash
cargo test --workspace --features sheetkit-core/encryption
pnpm -r test
pnpm test:wasm
pnpm test:browser
~~~~


Step 3: Commit
--------------

Stage **only** the version-bumped and build-affected files.
Do **not** use `git add -A` or `git add .`.

Files to stage:

~~~~ bash
git add Cargo.toml Cargo.lock fuzz/Cargo.lock \
  vendor/zip/Cargo.toml \
  vendor/zip/Cargo.toml.orig \
  packages/sheetkit/Cargo.toml \
  packages/sheetkit/package.json \
  packages/sheetkit/binding.js \
  packages/darwin-arm64/package.json \
  packages/darwin-x64/package.json \
  packages/linux-arm64-gnu/package.json \
  packages/linux-arm64-musl/package.json \
  packages/linux-x64-gnu/package.json \
  packages/linux-x64-musl/package.json \
  packages/win32-arm64-msvc/package.json \
  packages/win32-x64-msvc/package.json \
  packages/wasm/package.json \
  packages/browser/package.json \
  examples/node/package.json \
  examples/web/package.json
~~~~

Also stage any documentation files where versions were updated:

~~~~ bash
git add README.md README.ko.md \
  docs/getting-started.md \
  docs/ko/getting-started.md \
  docs/guide/basic-operations.md \
  docs/ko/guide/basic-operations.md \
  docs/guide/index.md \
  docs/ko/guide/index.md
~~~~

Also stage any files modified by `pnpm check:write` or `cargo fmt`.

Commit with the `commit` skill, which adds the body and the trailers, and
this subject:

~~~~ text
[*] release: vX.Y.Z
~~~~


Step 4: Tag
-----------

Create an annotated tag with the `v` prefix.  Always use `-m` to
provide a tag message (avoids opening an editor for GPG-signed tags):

~~~~ bash
git tag -a vX.Y.Z -m "vX.Y.Z"
~~~~


Step 5: Push
------------

Push the commit and tag together:

~~~~ bash
git push origin main vX.Y.Z
~~~~

The tagged commit must be the last commit of the push, because CI runs only
for that one. The release workflow waits up to two hours for CI to succeed on
the tagged commit and publishes nothing before that. If CI fails for a reason
unrelated to the commit, rerun it, and then rerun the failed jobs of the
release workflow.


Step 6: Create GitHub draft release
-----------------------------------

Generate a changelog by analyzing the git log between the previous
release tag and the new tag.

1.  Find the previous release tag:

    ~~~~ bash
    git tag -l 'v*' --sort=-v:refname | head -2
    ~~~~

    The second entry is the previous release.

2.  Collect commits since the previous release:

    ~~~~ bash
    git log --oneline vPREVIOUS..vX.Y.Z
    ~~~~

3.  Categorize commits and write a changelog body in this format:

    ~~~~ markdown
    ## What's Changed

    ### New Features
    -  Description of feature (PR #N)

    ### Performance
    -  Description of optimization (PR #N)

    ### Bug Fixes
    -  Description of fix (PR #N)

    ### Documentation
    -  Description of doc change (PR #N)

    ### Other
    -  Description of other change (PR #N)
    ~~~~

    Omit any empty categories.  Reference PR numbers where available.
    Write descriptions from the user's perspective, not internal details.

4.  Create the draft release using `gh`:

    ~~~~ bash
    gh release create vX.Y.Z \
      --title "vX.Y.Z" \
      --draft \
      --notes "$(cat <<'EOF'
    <changelog body here>
    EOF
    )"
    ~~~~


Version format reference
------------------------

 -  Tags use the `v` prefix: `v0.3.0`, `v1.0.0`
 -  Cargo.toml versions omit the prefix: `0.3.0`, `1.0.0`
 -  package.json versions omit the prefix: `0.3.0`, `1.0.0`
 -  Commit subject format: `[*] release: vX.Y.Z`
 -  Tag message format: `vX.Y.Z`


Files that contain version numbers
----------------------------------

A complete list for quick reference:

| File                                     | Fields to update                                                                                                                                                            |
| ---------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `Cargo.toml`                             | `workspace.package.version`, `workspace.dependencies.sheetkit-xml.version`, `workspace.dependencies.sheetkit-core.version`, `workspace.dependencies.zip.version` (`=X.Y.Z`) |
| `vendor/zip/Cargo.toml`                  | `version`                                                                                                                                                                   |
| `vendor/zip/Cargo.toml.orig`             | `version`                                                                                                                                                                   |
| `packages/sheetkit/Cargo.toml`           | `version`                                                                                                                                                                   |
| `packages/sheetkit/package.json`         | `version`, 8x `optionalDependencies`                                                                                                                                        |
| `packages/darwin-arm64/package.json`     | `version`                                                                                                                                                                   |
| `packages/darwin-x64/package.json`       | `version`                                                                                                                                                                   |
| `packages/linux-arm64-gnu/package.json`  | `version`                                                                                                                                                                   |
| `packages/linux-arm64-musl/package.json` | `version`                                                                                                                                                                   |
| `packages/linux-x64-gnu/package.json`    | `version`                                                                                                                                                                   |
| `packages/linux-x64-musl/package.json`   | `version`                                                                                                                                                                   |
| `packages/win32-arm64-msvc/package.json` | `version`                                                                                                                                                                   |
| `packages/win32-x64-msvc/package.json`   | `version`                                                                                                                                                                   |
| `packages/wasm/package.json`             | `version`                                                                                                                                                                   |
| `packages/browser/package.json`          | `version`                                                                                                                                                                   |
| `examples/node/package.json`             | `version`                                                                                                                                                                   |
| `examples/web/package.json`              | `version`                                                                                                                                                                   |
| `README.md`                              | Rust dependency example version                                                                                                                                             |
| `README.ko.md`                           | Rust dependency example version                                                                                                                                             |
| `docs/getting-started.md`                | Rust dependency example version                                                                                                                                             |
| `docs/ko/getting-started.md`             | Rust dependency example version                                                                                                                                             |
| `docs/guide/basic-operations.md`         | Rust dependency example version                                                                                                                                             |
| `docs/ko/guide/basic-operations.md`      | Rust dependency example version                                                                                                                                             |
| `docs/guide/index.md`                    | Rust dependency example version                                                                                                                                             |
| `docs/ko/guide/index.md`                 | Rust dependency example version                                                                                                                                             |


Checklist summary
-----------------

 -  [ ] On `main` branch, up to date
 -  [ ] All tests pass before starting
 -  [ ] Version bumped in `Cargo.toml` (4 fields)
 -  [ ] Version bumped in `packages/sheetkit/Cargo.toml`
 -  [ ] Version bumped in `packages/sheetkit/package.json` (version + 8
    optionalDeps)
 -  [ ] Version bumped in 8 platform `package.json` files
 -  [ ] Version bumped in `packages/wasm/package.json` and
    `packages/browser/package.json`
 -  [ ] Version bumped in `examples/node/package.json` and
    `examples/web/package.json`
 -  [ ] Version bumped in READMEs and docs
 -  [ ] `pnpm install` and `pnpm -r build` succeed
 -  [ ] `cargo build --workspace` succeeds, and `fuzz/Cargo.lock` has the
    new version
 -  [ ] `pnpm check:write` and `cargo fmt --check` pass
 -  [ ] `cargo test --workspace --features sheetkit-core/encryption` passes
 -  [ ] `pnpm -r test`, `pnpm test:wasm`, and `pnpm test:browser` pass
 -  [ ] Committed with subject `[*] release: vX.Y.Z`
 -  [ ] Tag `vX.Y.Z` created with `-m "vX.Y.Z"`
 -  [ ] Pushed commit and tag to `origin`
 -  [ ] GitHub draft release created with changelog
