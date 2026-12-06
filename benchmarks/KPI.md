Performance KPIs and Regression Criteria
========================================

This document defines measurable KPI thresholds for SheetKit's three read modes
(`lazy`, `stream`, `eager`). All relative targets use the `eager` mode baseline
as their reference point, and any measured value exceeding the defined
tolerance counts as a regression.


Reference fixtures
------------------

The table below lists the five primary fixtures used for KPI measurement.

| Fixture            | Rows    | Columns | Size   | Purpose                    |
| ------------------ | ------- | ------- | ------ | -------------------------- |
| `large-data.xlsx`  | 50,001  | 20      | 7.2 MB | Peak RSS and throughput    |
| `scale-100k.xlsx`  | 100,001 | 10      | 7.2 MB | Scaling upper bound        |
| `scale-10k.xlsx`   | 10,001  | 10      | 727 KB | Mid-range baseline         |
| `scale-1k.xlsx`    | 1,001   | 10      | 75 KB  | Overhead measurement       |
| `multi-sheet.xlsx` | 50,010  | 10      | 3.7 MB | Multi-sheet lazy hydration |


Open latency
------------

Open latency measures elapsed time from the `Workbook.open()` or
`Workbook::open()` call to the returned handle, excluding subsequent cell reads.

| Read mode | Target (relative to eager baseline) | Tolerance | Notes                                                                           |
| --------- | ----------------------------------- | --------- | ------------------------------------------------------------------------------- |
| `lazy`    | `< 30%` of eager                    | `+5%`     | Parses workbook metadata and ZIP index only without parsing worksheet XML       |
| `stream`  | Same target as `lazy`               | `+5%`     | Currently shares the `lazy` open path; tracked separately for future divergence |
| `eager`   | No regression                       | `+5%`     | Parses all sheets and auxiliary parts up front                                  |

Compare median open latency across all reference fixtures. The `lazy` and
`stream` targets apply to every fixture individually rather than in aggregate.


Peak RSS
--------

Peak RSS measures the maximum resident set size during an operation. Pass
`--expose-gc` in Node.js benchmarks and use external RSS sampling in Rust
benchmarks.

| Read mode | Scenario                   | Target (relative to eager baseline) | Tolerance |
| --------- | -------------------------- | ----------------------------------- | --------- |
| `lazy`    | Open only (no data access) | `< 20%` of eager peak RSS           | `+5%`     |
| `lazy`    | Open + single sheet read   | `< 40%` of eager peak RSS           | `+5%`     |
| `lazy`    | Open + all sheets read     | No regression                       | `+10%`    |
| `stream`  | Any file size              | `< 50 MB` absolute                  | `+10 MB`  |
| `eager`   | Full workbook              | No regression                       | `+5%`     |

The primary fixture for RSS checks is `large-data.xlsx` (50,000 rows x 20
columns, 1,000,000 cells). The `stream` mode 50 MB bound also applies to
`scale-100k.xlsx`.


`getRows` throughput
--------------------

Throughput measures total time for `getRows("Sheet1")` on a pre-opened
workbook, or the equivalent Rust `get_rows()` call.

| Read mode | Scenario                 | Target (relative to eager baseline) | Tolerance    |
| --------- | ------------------------ | ----------------------------------- | ------------ |
| `lazy`    | Lazy open then `getRows` | No regression                       | `+10%`       |
| `stream`  | Batch iteration (all)    | `>= 80%` of eager throughput        | `-20%` floor |
| `eager`   | `getRows` pre-opened     | No regression                       | `+5%`        |

Use the `getRows-only` (pre-opened) category from
`benchmarks/node/bench-baseline.ts` and the `get_rows` group from
`open_modes.rs`. The lazy-then-read scenario includes on-demand sheet hydration
cost.


Save latency
------------

Save latency measures elapsed time from the `save()` call until the workbook
finishes writing to a temporary file.

| Read mode | Scenario                   | Target (relative to eager baseline) | Tolerance |
| --------- | -------------------------- | ----------------------------------- | --------- |
| `lazy`    | Untouched workbook save    | `< 50%` of eager save               | `+10%`    |
| `lazy`    | Single-cell edit then save | No regression                       | `+10%`    |
| `eager`   | Full save                  | No regression                       | `+5%`     |

Untouched `lazy` workbooks avoid parsing and re-serializing unchanged parts via
ZIP entry passthrough. The single-cell edit scenario verifies that selective
materialization adds no unexpected save overhead.


Node.js async overhead
----------------------

Async overhead measures the ratio of asynchronous API latency to synchronous
API latency for equivalent operations on the `eager` mode baseline.

| Operation    | Max async/sync ratio | Notes                           |
| ------------ | -------------------- | ------------------------------- |
| `open`       | `1.3x`               | Worker thread dispatch overhead |
| `openBuffer` | `1.3x`               | Buffer transfer and dispatch    |
| `getRows`    | `1.2x`               | Data marshaling overhead        |
| `save`       | `1.3x`               | File I/O and dispatch           |

In `lazy` mode, async `open` is faster in absolute terms because it defers
worksheet parsing.


Regression failure criteria
---------------------------

A benchmark run fails the regression gate if any of the following conditions
hold:

1.  **Open latency** for any read mode exceeds `target + tolerance` on any
    reference fixture.
2.  **Peak RSS** for any read mode exceeds `target + tolerance` on
    `large-data.xlsx` or `scale-100k.xlsx`.
3.  **`getRows` throughput** for any read mode falls below `target - tolerance`
    on any reference fixture.
4.  **Save latency** for any scenario exceeds `target + tolerance` on any
    reference fixture.
5.  **Stream mode RSS** exceeds `60 MB` (`50 MB` target + `10 MB` tolerance) on
    any fixture regardless of file size.

Any regression fails the benchmark check. Fix the regression or update the
baseline with a maintainer-reviewed justification.


Baseline capture process
------------------------

### Capturing a baseline

Follow these steps to capture both the Rust and Node.js baselines:

1.  Generate the test fixtures if they are not already present:

    ~~~~ bash
    cd benchmarks/node && pnpm generate
    ~~~~

2.  Run the Rust benchmark suite:

    ~~~~ bash
    cargo bench --bench open_modes
    ~~~~

3.  Run the Node.js baseline script with GC exposed:

    ~~~~ bash
    node --expose-gc --import tsx benchmarks/node/bench-baseline.ts
    ~~~~

Criterion writes Rust results to `target/criterion/`, and `bench-baseline.ts`
writes Node.js results to `benchmarks/node/baseline-results.json`.

### Baseline file format

The Node.js baseline JSON file uses the following schema:

~~~~ json
{
  "timestamp": "ISO-8601",
  "platform": "darwin arm64",
  "nodeVersion": "v26.x.x",
  "cpu": "Apple M4 Pro",
  "ramGb": 24,
  "config": { "warmupRuns": 1, "benchRuns": 5 },
  "results": [
    {
      "category": "openSync-path",
      "fixture": "large-data",
      "median": 387.0,
      "p95": 395.0,
      "rssMedianMb": 120.0
    }
  ]
}
~~~~

The Rust baseline uses Criterion's JSON output under
`target/criterion/<group>/<benchmark>/new/estimates.json`.

### Updating baselines

Follow these steps when updating stored baselines:

1.  Run benchmarks on consistent hardware with minimal background load.
2.  Compare the new results against the stored baseline using percentage delta.
3.  Overwrite the baseline JSON with the new results only if all KPIs pass.
4.  Commit the updated baseline with a message explaining what changed (such as
    an optimization or fixture update).

### Comparison logic

Compute the percentage delta for each KPI entry with the formula below:

~~~~ text
delta_pct = ((new_value - baseline_value) / baseline_value) * 100
~~~~

Interpret the sign of `delta_pct` by metric category:

 -  **Latency KPIs**: positive delta indicates a regression (slower).
 -  **Throughput KPIs**: negative delta indicates a regression (slower).
 -  **RSS KPIs**: positive delta indicates a regression (higher memory usage).

A KPI passes when `delta_pct` falls within its tolerance column, and fails when
it exceeds tolerance.


CI integration
--------------

### Trigger policy

Because benchmark runs are compute-intensive and sensitive to host load, CI
runs them only under these triggers:

 -  **Manual dispatch**: a maintainer triggers the benchmark workflow via
    `workflow_dispatch`.
 -  **Label trigger**: adding the `bench` label to a pull request starts the
    benchmark job.
 -  **Release branches**: pull requests targeting `main` that modify
    `crates/sheetkit-core/src/` or `packages/sheetkit/src/` trigger the job
    automatically.

### CI workflow steps

The benchmark CI workflow runs these five steps in sequence:

1.  Generate fixtures if not present in cache.
2.  Run Rust benchmarks with
    `cargo bench --bench open_modes -- --output-format bencher`.
3.  Run Node.js benchmarks with
    `node --expose-gc --import tsx benchmarks/node/bench-baseline.ts`.
4.  Compare the measured values against the stored baseline.
5.  Post a summary comment on the pull request showing pass/fail status for
    each KPI.

### Summary output format

The comparison script formats its output as a Markdown table with `PASS`,
`FAIL`, or `PASS (new)` (when no baseline exists yet) in the `Status` column:

~~~~ markdown
| KPI | Fixture | Baseline | Current | Delta | Status |
|-----|---------|----------|---------|-------|--------|
| open_latency/lazy | large-data | - | 45ms | - | PASS (new) |
| open_latency/eager | large-data | 387ms | 392ms | +1.3% | PASS |
| peak_rss/lazy_open | large-data | - | 18MB | - | PASS (new) |
| getRows/lazy | large-data | 387ms | 410ms | +5.9% | PASS |
| save/untouched | large-data | 520ms | 245ms | -52.9% | PASS |
~~~~


Running benchmarks locally
--------------------------

Generate the fixtures first by following
[Benchmark Fixture Matrix](./FIXTURES.md).

Run the Rust `open_modes` benchmark suite:

~~~~ bash
# Full benchmark suite
cargo bench --bench open_modes

# Single benchmark group
cargo bench --bench open_modes -- open_latency

# With verbose output
cargo bench --bench open_modes -- --verbose
~~~~

Run the Node.js baseline benchmark with `--expose-gc` for RSS measurement:

~~~~ bash
# Full baseline run
node --expose-gc --import tsx benchmarks/node/bench-baseline.ts

# Quick spot-check (fewer runs, higher variance)
BENCH_RUNS=3 node --expose-gc --import tsx benchmarks/node/bench-baseline.ts
~~~~

For cross-revision comparisons before a release, see
[Benchmark Comparison](./COMPARISON.md).
