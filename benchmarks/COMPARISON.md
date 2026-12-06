SheetKit: Rust Native vs. Node.js (napi-rs) Benchmark Comparison
================================================================

Benchmark run: 2026-10-24 (data from [Node.js results](./node/RESULTS.md),
[Rust native results](./rust/RESULTS.md), and
[Rust ecosystem comparison](./rust-comparison/RESULTS.md)).


Environment
-----------

Both the Rust and Node.js benchmark suites ran on the same hardware and
compiler toolchain.

| Item         | Value                                                    |
| ------------ | -------------------------------------------------------- |
| CPU          | Apple M4 Pro                                             |
| RAM          | 24 GB                                                    |
| OS           | macOS arm64 (`darwin arm64` / `macos aarch64`)           |
| Node.js      | v26.12.0                                                 |
| Rust         | `rustc 1.99.1 (58cf8f9c3 2026-10-13)`                    |
| Rust profile | Release (`opt-level=3`, `LTO=fat`)                       |
| Methodology  | 1 warmup + 5 measured runs per scenario, median reported |


napi-rs overhead analysis
-------------------------

This comparison measures the FFI overhead of calling SheetKit through napi-rs
in Node.js versus calling the Rust library directly. Each suite ran as a
separate process under the same methodology.

In the read tables below, the Rust baseline uses `Workbook::open` (eager mode),
whereas Node.js `Workbook.open` and `Workbook.openSync` default to `lazy` mode.
For comparison, Rust `lazy` mode runs `Read Large Data` in 431 ms and
`Read Multi-Sheet` in 253 ms.

### Read benchmarks (sync)

The table below compares native Rust reads against synchronous Node.js
`openSync` plus `getRows`.

| Scenario                           | Rust (median) | Node.js sync (median) | Overhead | Ratio |
| ---------------------------------- | ------------- | --------------------- | -------- | ----- |
| Large Data (50k rows x 20 cols)    | 450 ms        | 458 ms                | +8 ms    | 1.02x |
| Heavy Styles (5k rows, formatted)  | 24 ms         | 24 ms                 | 0 ms     | 1.00x |
| Multi-Sheet (10 sheets x 5k rows)  | 262 ms        | 270 ms                | +8 ms    | 1.03x |
| Formulas (10k rows)                | 27 ms         | 29 ms                 | +2 ms    | 1.07x |
| Strings (20k rows text-heavy)      | 97 ms         | 102 ms                | +5 ms    | 1.05x |
| Data Validation (5k rows, 8 rules) | 19 ms         | 19 ms                 | 0 ms     | 1.00x |
| Comments (2k rows with comments)   | 6 ms          | 7 ms                  | +1 ms    | 1.17x |
| Merged Cells (500 regions)         | 1 ms          | 1 ms                  | 0 ms     | 1.00x |
| Mixed Workload (ERP document)      | 24 ms         | 24 ms                 | 0 ms     | 1.00x |

### Read benchmarks (async)

The table below compares native Rust reads against asynchronous Node.js
`Workbook.open` plus `getRows`.

| Scenario                           | Rust (median) | Node.js async (median) | Overhead | Ratio |
| ---------------------------------- | ------------- | ---------------------- | -------- | ----- |
| Large Data (50k rows x 20 cols)    | 450 ms        | 455 ms                 | +5 ms    | 1.01x |
| Heavy Styles (5k rows, formatted)  | 24 ms         | 24 ms                  | 0 ms     | 1.00x |
| Multi-Sheet (10 sheets x 5k rows)  | 262 ms        | 263 ms                 | +1 ms    | 1.00x |
| Formulas (10k rows)                | 27 ms         | 29 ms                  | +2 ms    | 1.07x |
| Strings (20k rows text-heavy)      | 97 ms         | 102 ms                 | +5 ms    | 1.05x |
| Data Validation (5k rows, 8 rules) | 19 ms         | 19 ms                  | 0 ms     | 1.00x |
| Comments (2k rows with comments)   | 6 ms          | 7 ms                   | +1 ms    | 1.17x |
| Merged Cells (500 regions)         | 1 ms          | 2 ms                   | +1 ms    | 2.00x |
| Mixed Workload (ERP document)      | 24 ms         | 24 ms                  | 0 ms     | 1.00x |

For `Large Data`, SheetKit's binary transfer and streaming read APIs run faster
than standard `getRows` (`422 ms` with `getRowsBufferV2` and `394 ms` with
`openSheetReader`).

### Read scaling

The table below compares read scaling from 1,000 to 100,000 rows.

| Scenario        | Rust (median) | Node.js sync (median) | Node.js async (median) | Sync ratio | Async ratio |
| --------------- | ------------- | --------------------- | ---------------------- | ---------- | ----------- |
| Scale 1k rows   | 4 ms          | 5 ms                  | 5 ms                   | 1.25x      | 1.25x       |
| Scale 10k rows  | 45 ms         | 46 ms                 | 45 ms                  | 1.02x      | 1.00x       |
| Scale 100k rows | 457 ms        | 489 ms                | 470 ms                 | 1.07x      | 1.03x       |

### Write benchmarks

The table below compares native Rust writes against Node.js synchronous writes
using `setSheetData` and `saveSync`.

| Scenario               | Rust (median) | Node.js (median) | Overhead | Ratio |
| ---------------------- | ------------- | ---------------- | -------- | ----- |
| 50k rows x 20 cols     | 461 ms        | 474 ms           | +13 ms   | 1.03x |
| 5k styled rows         | 24 ms         | 38 ms            | +14 ms   | 1.58x |
| 10 sheets x 5k rows    | 248 ms        | 249 ms           | +1 ms    | 1.00x |
| 10k rows with formulas | 21 ms         | 34 ms            | +13 ms   | 1.62x |
| 20k text-heavy rows    | 92 ms         | 87 ms            | -5 ms    | 0.95x |
| 5k rows + 8 DV rules   | 8 ms          | 10 ms            | +2 ms    | 1.25x |
| 2k rows with comments  | 6 ms          | 8 ms             | +2 ms    | 1.33x |
| 500 merged regions     | 1 ms          | 2 ms             | +1 ms    | 2.00x |

### Write scaling

The table below compares write scaling from 1,000 to 100,000 rows (10 columns).

| Scenario            | Rust (median) | Node.js (median) | Overhead | Ratio |
| ------------------- | ------------- | ---------------- | -------- | ----- |
| 1k rows x 10 cols   | 4 ms          | 5 ms             | +1 ms    | 1.25x |
| 10k rows x 10 cols  | 43 ms         | 45 ms            | +2 ms    | 1.05x |
| 50k rows x 10 cols  | 224 ms        | 225 ms           | +1 ms    | 1.00x |
| 100k rows x 10 cols | 461 ms        | 502 ms           | +41 ms   | 1.09x |

### Other operations

The table below compares round-trip, streaming write, random-access read, and
mixed ERP write workloads. Node.js buffer round-trip, streaming write, and
mixed workload write use synchronous APIs.

| Scenario                              | Rust (median) | Node.js sync (median) | Node.js async (median) | Sync ratio | Async ratio |
| ------------------------------------- | ------------- | --------------------- | ---------------------- | ---------- | ----------- |
| Buffer round-trip (10k rows)          | 108 ms        | 122 ms                | -                      | 1.13x      | -           |
| Streaming write (50k rows)            | 145 ms        | 280 ms                | -                      | 1.93x      | -           |
| Random-access (open + 1k lookups)     | 416 ms        | 434 ms                | 415 ms                 | 1.04x      | 1.00x       |
| Random-access (lookup-only, 1k cells) | 344 ms        | 425 ms                | 416 ms                 | 1.24x      | 1.21x       |
| Mixed workload write (ERP-style)      | 14 ms         | 22 ms                 | -                      | 1.57x      | -           |


Node.js memory usage
--------------------

The Node.js benchmark measures Resident Set Size (RSS) delta via
`process.memoryUsage().rss` before and after each run, after calling
`global.gc()` when `--expose-gc` is active. This reports post-operation
residual memory rather than peak memory during execution, so intermediate
native or V8 allocations freed before the post-run sample do not appear in the
delta.

| Scenario                              | Sync RSS delta | Async RSS delta |
| ------------------------------------- | -------------- | --------------- |
| Read Large Data (50k x 20)            | 183.1 MB       | 24.3 MB         |
| Read Multi-Sheet (10 x 5k)            | 88.4 MB        | 23.8 MB         |
| Read Scale 100k rows                  | 174.4 MB       | 35.9 MB         |
| Read Heavy Styles (5k)                | 5.5 MB         | 0.0 MB          |
| Read Formulas (10k)                   | 9.2 MB         | 0.0 MB          |
| Read Strings (20k)                    | 12.5 MB        | 3.5 MB          |
| Write 50k x 20                        | 201.3 MB       | -               |
| Write 100k x 10                       | 173.8 MB       | -               |
| Streaming write (50k rows)            | 0.0 MB         | -               |
| Random-access (open + 1k lookups)     | 167.4 MB       | 31.8 MB         |
| Random-access (lookup-only, 1k cells) | 148.5 MB       | 24.2 MB         |

Async read paths show lower post-operation residual RSS than sync reads across
large workbooks (for example, 24.3 MB versus 183.1 MB on `Large Data`). V8 heap
deltas remained at `0.0 MB` across these SheetKit runs because SheetKit stores
workbook state in native Rust memory rather than V8 objects.


Rust ecosystem comparison
-------------------------

SheetKit was benchmarked against other Rust Excel libraries on the same Apple
M4 Pro machine. Each library covers a different scope: `calamine` is read-only,
`rust_xlsxwriter` is write-only, and `edit-xlsx` supports read, modify, and
write.

### Read (Rust libraries)

The table below compares read latency across `SheetKit`, `calamine`, and
`edit-xlsx`.

| Scenario                          | SheetKit | calamine | edit-xlsx | Winner   |
| --------------------------------- | -------- | -------- | --------- | -------- |
| Large Data (50k rows x 20 cols)   | 416 ms   | 236 ms   | 333 ms\*  | calamine |
| Heavy Styles (5k rows, formatted) | 22 ms    | 12 ms    | 19 ms\*   | calamine |
| Multi-Sheet (10 sheets x 5k rows) | 246 ms   | 135 ms   | 182 ms\*  | calamine |
| Formulas (10k rows)               | 26 ms\*  | 13 ms\*  | 21 ms\*   | N/A      |
| Strings (20k rows text-heavy)     | 89 ms    | 49 ms    | 72 ms\*   | calamine |
| Scale 1k rows                     | 4 ms     | 2 ms     | 3 ms\*    | calamine |
| Scale 10k rows                    | 41 ms    | 23 ms    | 33 ms\*   | calamine |
| Scale 100k rows                   | 444 ms   | 239 ms   | 338 ms\*  | calamine |

Results marked with `*` are excluded from winner selection because of
workload-count or value-probe mismatches. On all read fixtures above,
`edit-xlsx` recorded `0` rows and `0` cells read; on `Formulas`, cell counts
differed across libraries (`70,007` for SheetKit, `20,007` for `calamine`, and
`0` for `edit-xlsx`).

### Write (Rust libraries)

The table below compares write latency across `SheetKit`, `rust_xlsxwriter`,
and `edit-xlsx`.

| Scenario               | SheetKit | rust\_xlsxwriter | edit-xlsx | Winner           |
| ---------------------- | -------- | ---------------- | --------- | ---------------- |
| 50k rows x 20 cols     | 472 ms   | 491 ms           | 577 ms    | SheetKit         |
| 5k styled rows         | 25 ms    | 25 ms            | 40 ms     | SheetKit         |
| 10 sheets x 5k rows    | 249 ms   | 213 ms           | 282 ms    | rust\_xlsxwriter |
| 10k rows with formulas | 23 ms    | 24 ms            | 44 ms     | SheetKit         |
| 20k text-heavy rows    | 53 ms    | 48 ms            | 61 ms     | rust\_xlsxwriter |
| 500 merged regions     | 2 ms     | 2 ms             | 5 ms      | SheetKit         |
| 1k rows x 10 cols      | 4 ms     | 4 ms             | 9 ms      | rust\_xlsxwriter |
| 10k rows x 10 cols     | 44 ms    | 44 ms            | 58 ms     | SheetKit         |
| 50k rows x 10 cols     | 230 ms   | 236 ms           | 280 ms    | SheetKit         |
| 100k rows x 10 cols    | 470 ms   | 481 ms           | 566 ms    | SheetKit         |

### Other (Rust libraries)

The table below compares buffer round-trip, streaming write, random-access
lookup, and partial modification.

| Scenario                        | SheetKit | Best alternative            | Winner              |
| ------------------------------- | -------- | --------------------------- | ------------------- |
| Buffer round-trip (10k rows)    | 81 ms    | 51 ms (xlsxwriter+calamine) | xlsxwriter+calamine |
| Streaming write (50k rows)      | 161 ms   | 495 ms (rust\_xlsxwriter)   | SheetKit            |
| Random-access read (1k cells)   | 412 ms   | 241 ms (calamine)           | calamine            |
| Modify 1k cells in 50k-row file | 637 ms   | 439 ms (edit-xlsx)          | edit-xlsx           |

Across the 21 comparable scenarios, `calamine` and `SheetKit` each win 8/21,
`rust_xlsxwriter` wins 3/21, `xlsxwriter+calamine` wins 1/21, and `edit-xlsx`
wins 1/21.


Observations
------------

 -  **Read FFI overhead**: Node.js read latency closely matches native Rust
    across both sync and async paths (`1.00x`–`1.07x` on files >= 10k rows,
    including `1.03x` sync and `1.00x` async on `Multi-Sheet`). Small sub-10 ms
    fixtures show higher percentage variance (`1.17x`–`2.00x`) because a 1 ms
    difference doubles a 1 ms baseline.
 -  **Write FFI overhead**: Bulk writes at 10k–100k rows (`setSheetData`) run
    at `0.95x`–`1.09x` of Rust native speed. Feature-heavy writes with per-row
    or per-rule calls (`5k styled rows` at `1.58x`, `10k formulas` at `1.62x`,
    `mixed workload` at `1.57x`) reflect per-call marshaling cost across the
    FFI boundary. Streaming writes (`280 ms` vs. `145 ms`, `1.93x`) incur
    per-row FFI calls in `writeRow`.
 -  **Node.js memory profile**: Post-operation residual RSS is `24.3 MB` for
    async `Large Data` reads versus `183.1 MB` for sync, and `0.0 MB` for
    streaming writes. Native Rust peak memory deltas stay under `40 MB` for all
    read fixtures and `78.9 MB` for `50k x 20` writes.
 -  **Rust ecosystem**: `SheetKit` leads in 7 of 10 standard write scenarios
    and in streaming write (`161 ms` vs. `495 ms` for `rust_xlsxwriter`), while
    `rust_xlsxwriter` wins `10 sheets x 5k rows`, `20k text-heavy rows`, and
    `1k rows x 10 cols`. Dedicated read-only `calamine` remains faster on
    comparable read workloads (`236 ms` vs. `416 ms` on `Large Data`).


Summary
-------

The table below summarizes typical Node.js-to-Rust latency ratios across
operation categories.

| Category        | Sync ratio  | Async ratio |
| --------------- | ----------- | ----------- |
| Read (typical)  | 1.00x–1.07x | 1.00x–1.07x |
| Write (batch)   | 0.95x–1.09x | -           |
| Streaming write | 1.93x       | -           |
| Round-trip      | 1.13x       | -           |

For release regression thresholds and CI pass/fail targets, see
[Performance KPIs and Regression Criteria](./KPI.md).


Comparing revisions
-------------------

`benchmarks/node/compare-revisions.ts` measures release-gate operations on two
git revisions of SheetKit and reports changes in median latency. Run it before
a release to check for performance regressions.

Generate fixtures with `pnpm generate` first if `benchmarks/node/fixtures` is
empty, then run the comparison script against a baseline revision:

~~~~ bash
cd benchmarks/node
SHEETKIT_COMPARE_BASE=73819d8 pnpm bench:compare
~~~~

For each revision, the script checks out a detached git worktree under the
scratch root, copies `Cargo.lock` from the current checkout, runs
`pnpm install --frozen-lockfile`, and compiles `@sheetkit/node` in release mode
with a separate `CARGO_TARGET_DIR`. Copying `Cargo.lock` ensures both revisions
build against identical dependency versions. Both revisions run their own
`benchmarks/node/release-gate.ts` (falling back to the current checkout's
script when an older revision lacks one), and the script deletes temporary
worktrees and build directories on exit unless `SHEETKIT_COMPARE_KEEP=1` is set.

The table below lists the environment variables that configure `bench:compare`.

| Variable                             | Default                                     | Meaning                                                                                                                                                                     |
| ------------------------------------ | ------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `SHEETKIT_COMPARE_BASE`              | Required                                    | Baseline revision (any git revision name).                                                                                                                                  |
| `SHEETKIT_COMPARE_HEAD`              | `HEAD`                                      | Revision under test (uncommitted changes are excluded).                                                                                                                     |
| `SHEETKIT_COMPARE_SAMPLES`           | `20`                                        | Measured runs per operation and fixture.                                                                                                                                    |
| `SHEETKIT_COMPARE_WARMUPS`           | `3`                                         | Warmup runs (excluded from measurements).                                                                                                                                   |
| `SHEETKIT_COMPARE_THRESHOLD_PERCENT` | `10`                                        | Median increase percentage above which a row is marked `REGRESSION`.                                                                                                        |
| `SHEETKIT_COMPARE_SCRATCH`           | `/tmp/sheetkit-compare`                     | Scratch root for worktrees and build output.                                                                                                                                |
| `SHEETKIT_COMPARE_OPERATIONS`        | All                                         | Comma-separated subset of `ordinary-open`, `encrypted-open`, `scalar-calculation`, `dense-traversal`, `streaming`, `output-csv`, `output-json`, `output-html`, `output-svg` |
| `SHEETKIT_COMPARE_FIXTURES`          | Every `.xlsx` in `benchmarks/node/fixtures` | Comma-separated fixture file names.                                                                                                                                         |
| `SHEETKIT_COMPARE_PASSWORD`          | Unset                                       | Enables `encrypted-open` using an encrypted copy of the first fixture; skipped when unset.                                                                                  |
| `SHEETKIT_COMPARE_KEEP`              | Unset                                       | Set to `1` to keep worktrees and build output for inspection.                                                                                                               |

### Runtime

The script executes sequentially and saturates CPU cores, so run it on an idle
machine. After two cold release builds of the native binding, it runs every
selected operation on every fixture for `SAMPLES + WARMUPS` iterations,
alternating which revision runs first per row to cancel order bias. With
defaults (12 fixtures, 8 operations without a password, 23 iterations, 2
revisions), that spawns 192 release-gate processes; on an Apple M4 Pro, a
30-sample matrix took 12 to 13 minutes after the initial builds.

To verify your setup before a full run, narrow the matrix to a single fixture
and two operations:

~~~~ bash
SHEETKIT_COMPARE_BASE=73819d8 SHEETKIT_COMPARE_SAMPLES=3 SHEETKIT_COMPARE_WARMUPS=1 \
SHEETKIT_COMPARE_OPERATIONS=ordinary-open,output-csv SHEETKIT_COMPARE_FIXTURES=scale-1k.xlsx \
pnpm bench:compare
~~~~

### Reading the report

The script prints a summary and writes it to
`benchmarks/node/output/compare-<base>-<head>.md`, with raw release-gate JSON
files stored under `benchmarks/node/output/compare-<base>-<head>/`. Each row
covers one operation on one fixture.

| Column                             | Meaning                                                                                                                                         |
| ---------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------- |
| Base median (ms), Head median (ms) | Median latency of the measured runs.                                                                                                            |
| Base MAD, Head MAD                 | Median absolute deviation in milliseconds.                                                                                                      |
| Delta                              | `(head - base) / base`; positive values indicate the head revision is slower.                                                                   |
| Verdict                            | `ok`, `REGRESSION` (Delta exceeds threshold), `skipped (<error>)` (both revisions hit the same error), or `missing` (only one revision failed). |

The process exits with status `1` if any row is `REGRESSION` or `missing`;
`skipped` rows (such as shared output-limit failures) do not fail the run.
Treat a timing change as real only when the delta exceeds roughly three times
the larger MAD, because a `REGRESSION` mark alone only checks the threshold.
Investigate `missing` rows as behavior differences, and re-run sub-millisecond
or high-MAD rows on an idle machine with more samples before acting on them.


Benchmark dependencies
----------------------

The `xlsx` dependency in `benchmarks/node/package.json` points to the SheetJS
tarball (`https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz`) rather than the
npm registry package, because SheetJS no longer publishes to npm and the
registry package has unpatched advisories.

Whenever an install re-resolves the `benchmarks/node` importer (such as running
`pnpm add`), pnpm strips the `integrity` field from the `xlsx` entry in
`pnpm-lock.yaml` and subsequently fails with
`ERR_PNPM_MISSING_TARBALL_INTEGRITY`. Running `pnpm install --fix-lockfile`
does not repair it. Restore the entry manually in `pnpm-lock.yaml`:

~~~~ text
  xlsx@https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz:
    resolution: {integrity: sha512-oLDq3jw7AcLqKWH2AhCpVTZl8mf6X2YReP+Neh0SJUzV/BdZYjth94tG5toiMB1PPrYtxOCfaoUCkvtuH+3AJA==, tarball: https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz}
~~~~

Confirm that `pnpm install --frozen-lockfile` passes after editing. If the
tarball URL changes, compute the new SHA-512 hash and prefix it with `sha512-`:

~~~~ bash
curl -sSL https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz | openssl dgst -sha512 -binary | base64
~~~~
