# Performance

SheetKit delivers native Rust performance to both Rust and TypeScript applications. This page demonstrates how fast SheetKit is and explains the optimizations that make it possible.

## 1.1 compared with 1.0.1 {#v1-1-vs-1-0-1}

These figures compare release builds of 1.0.1 and 1.1 on one Apple Silicon Mac. Runs of the two versions were interleaved, and the 1-minute load average stayed below 3.0 during every run. They are one machine's measurements, not a guarantee: other hardware and other data give other numbers. The tables further down this page come from separate measurements and are not comparable with these.

### Rust: reading a large file and writing a generated workbook

Open, Hydrate, and Read rows use `large-data.xlsx` from the Node.js benchmark fixtures. Build, Save to a buffer, and Save to a file use a workbook generated in memory with 50,000 rows and 20 columns of numbers and short strings: Build creates it with `set_cell_value`, and the two save phases write it. Each phase was timed in 5 interleaved pairs of 15 iterations. The table shows the median time in milliseconds; a ratio below 1 means 1.1 is faster.

| Phase | Workload | 1.0.1 (ms) | 1.1 (ms) | 1.1 / 1.0.1 |
| --- | --- | --- | --- | --- |
| Open (read the package and shared strings) | `large-data.xlsx` | 70.94 | 41.14 | 0.58 |
| Hydrate (read the worksheets into the model) | `large-data.xlsx` | 415.36 | 357.43 | 0.86 |
| Read rows (`get_rows` over the sheet) | `large-data.xlsx` | 16.05 | 16.21 | 1.01 |
| Build (create the workbook) | Generated 50,000 x 20 | 224.18 | 204.99 | 0.91 |
| Save to a buffer (`save_to_buffer`) | Generated 50,000 x 20 | 770.42 | 653.39 | 0.85 |
| Save to a file | Generated 50,000 x 20 | 199.14 | 83.87 | 0.42 |

The Read rows difference is within the run-to-run range: 15.87 to 16.62 ms for 1.0.1 and 15.89 to 16.60 ms for 1.1.

The peak memory (resident set size) of a process that opens `large-data.xlsx`, builds the generated workbook, and saves it to a file five times fell from 506 MB in 1.0.1 to 229 MB in 1.1. This is the peak of the whole process, not of the save step alone.

Across the 42 scenarios of the Rust benchmark suite (3 interleaved runs, median of medians), the median 1.1 / 1.0.1 time ratio is 0.86 and the lowest is 0.63. Streaming write of 50,000 rows is the only scenario above 1.00, at 1.03.

### Node.js

Each operation ran on 12 fixtures with 30 samples, in 2 runs. For each fixture and run, the change is the difference in median time from 1.0.1. Median is the median of these changes, and Range gives the lowest and highest. Negative means 1.1 is faster.

| Operation | Median | Range |
| --- | --- | --- |
| Open (`ordinary-open`) | -33% | -46% to +11% |
| Open an encrypted file (`encrypted-open`) | -64% | -65% to -64% |
| Evaluate one formula (`scalar-calculation`) | -8% | -11% to -6% |
| Dense traversal (`dense-traversal`) | -3% | -15% to +5% |
| Streaming write with `StreamWriter` (`streaming`) | -7% | -11% to -4% |
| CSV output (`output-csv`) | -25% | -48% to +3% |
| JSON output (`output-json`) | -49% | -70% to -2% |
| HTML output (`output-html`) | -27% | -43% to -12% |
| SVG output (`output-svg`) | -15% | -22% to -5% |

- **Open**: the highest changes come from some very small files, for example `formulas.xlsx` at +11% (0.166 to 0.184 ms in the first run). See [Opening small files](#small-file-open).
- **Encrypted open**: every fixture's measurement opens the same file, an encrypted copy of the first fixture.
- **Dense traversal**: the direction of the change varies between runs.
- **SVG output**: two large fixtures exceed the 64 MiB SVG limit for untrusted workbooks in both versions and are not compared.

### Opening small files {#small-file-open}

In Node.js, opening some very small files takes about 9 to 18 microseconds longer than in 1.0.1, depending on the measurement. The revision comparison above measured `formulas.xlsx` at 0.184 instead of 0.166 ms (+11%). A focused measurement in separate processes gave 113.3 instead of 104.5 microseconds (+8%), while `merged-cells.xlsx`, also small, was essentially unchanged at 130.8 instead of 130.3 microseconds. The cost comes from quick-xml 0.42 checking UTF-8 on every XML event and from the checks 1.1 adds while opening a package. It is a fixed cost per file, spread across the small parts every package has: styles, relationships, workbook, and theme. Files of about 1,000 rows and larger open faster than in 1.0.1. The cost was kept rather than removed by weakening the checks.

### Repeating the comparison

The Node.js figures come from the revision comparison script; [`benchmarks/COMPARISON.md`](https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/COMPARISON.md#comparing-revisions) documents its options and how to read its report. Run it from a 1.1 checkout. `SHEETKIT_COMPARE_PASSWORD` enables `encrypted-open`, and `pnpm generate` creates the fixtures if `benchmarks/node/fixtures` is empty:

```bash
cd benchmarks/node
SHEETKIT_COMPARE_BASE=v1.0.1 SHEETKIT_COMPARE_SAMPLES=30 \
SHEETKIT_COMPARE_PASSWORD=<password> pnpm bench:compare
```

The Rust suite figures come from `cargo run --release` in `benchmarks/rust`, run on a checkout of each version. The phase table has no script in the repository.

## How Fast is SheetKit?

### Compared with ExcelJS and SheetJS (Node.js)

In the existing Node.js benchmark suite (`benchmarks/node/RESULTS.md`), SheetKit is consistently faster than both ExcelJS and SheetJS in representative read/write workloads:

| Scenario | SheetKit | ExcelJS | SheetJS |
| ---------- | ---------- | --------- | --------- |
| Read Large Data (50k rows x 20 cols) | 455ms | 2.80s | 1.82s |
| Write 50k rows x 20 cols | 474ms | 2.68s | 1.15s |
| Buffer round-trip (10k rows) | 122ms | 511ms | 196ms |
| Random-access read (1k cells from 50k-row file) | 415ms | 2.87s | 1.62s |

### Compared with Rust Excel Libraries

Among pure Rust libraries, SheetKit is the fastest writer. For reads, calamine (read-only) is faster on comparable full-read workloads, while `edit-xlsx` read results require comparability checks.

| Scenario | SheetKit | calamine | rust_xlsxwriter | edit-xlsx |
| ---------- | ---------- | ---------- | ----------------- | ----------- |
| Read Large Data (50k rows) | 416ms | 236ms | N/A | 333ms* |
| Write 50k rows x 20 cols | 472ms | N/A | 491ms | 577ms |
| Streaming write (50k rows) | 161ms | N/A | 495ms | N/A |
| Modify 1k cells in 50k file | 637ms | N/A | N/A | 439ms |

\* `edit-xlsx` results marked with `*` are excluded from winner selection when workload counts or value probes do not match.

#### Why `edit-xlsx` can show anomalously fast read results

In SpreadsheetML, `fileVersion`, `workbookPr`, and `bookViews` under `workbook.xml` are optional.  
However, `edit-xlsx` 0.4.x can treat them as required during deserialize for some files. When this parse fails, read flows may fall back to default workbook/worksheet structures, which can produce `rows=0` and `cells=0` while reporting very short runtime.

To keep comparisons fair, the Rust comparison benchmark now requires:

- matching rows/cells workload counts across libraries
- sampled value-probe matches on the same coordinates

Results that fail these checks are marked non-comparable and excluded from winner selection.

### Rust vs Node.js Overhead

SheetKit's Node.js bindings stay close to native Rust performance:

| Operation | Overhead |
| ----------- | ---------- |
| **Read operations (sync)** | ~1.03x (~3% slower, typical) |
| **Read operations (async)** | ~1.01x (~1% slower, typical) |
| **Bulk value writes** | ~1.0x (0.95x to 1.05x) |
| **Styled and formula writes** | ~1.6x (5k styled rows, 10k formula rows) |
| **Streaming write** | 1.93x (93% slower) |
| **Buffer round-trip** | ~1.13x (13% slower) |

For most real-world workloads, Node.js performance remains close to native Rust.

### Read Performance Comparison

| Scenario | Rust | Node.js | Overhead |
| ---------- | ------ | --------- | ---------- |
| Large Data (50k rows x 20 cols) | 450ms | 455ms | +1% |
| Heavy Styles (5k rows, formatted) | 24ms | 24ms | 0% |
| Multi-Sheet (10 sheets x 5k rows) | 262ms | 263ms | 0% |
| Formulas (10k rows) | 27ms | 29ms | +7% |
| Strings (20k rows text-heavy) | 97ms | 102ms | +5% |

### Write Performance Comparison

| Scenario | Rust | Node.js | Overhead |
| ---------- | ------ | --------- | ---------- |
| 50k rows x 20 cols | 461ms | 474ms | +3% |
| 5k styled rows | 24ms | 38ms | +58% |
| 10k rows with formulas | 21ms | 34ms | +62% |
| 20k text-heavy rows | 92ms | 87ms | -5% (faster) |

Note: Node.js is slightly faster than Rust in the text-heavy write scenario. Ratios for the 1k-row scenarios look large because times are rounded to 1 ms.

### Scaling Performance

Read performance remains consistent across different file sizes:

| Rows | Rust | Node.js | Overhead |
| ------ | ------ | --------- | ---------- |
| 1k | 4ms | 5ms | +25% |
| 10k | 45ms | 45ms | 0% |
| 100k | 457ms | 470ms | +3% |

Write performance scales linearly:

| Rows | Rust | Node.js | Overhead |
| ------ | ------ | --------- | ---------- |
| 1k | 4ms | 5ms | +25% |
| 10k | 43ms | 45ms | +5% |
| 50k | 224ms | 225ms | 0% |
| 100k | 461ms | 502ms | +9% |

## Raw Buffer Transfer and Memory Behavior

SheetKit reduces Node.js-Rust boundary cost by transferring sheet data as raw buffers instead of per-cell JavaScript objects. This transfer model keeps the FFI boundary coarse-grained, reduces object marshalling overhead, and lowers GC pressure in read-heavy paths.

## Key Optimizations

### Buffer-Based FFI Transfer

Instead of creating individual JavaScript objects for each cell, SheetKit serializes entire sheets into compact binary buffers that cross the FFI boundary in a single operation.

**Before**: Per-cell object transfer across the FFI boundary
**After**: Single raw-buffer transfer for a sheet payload

This optimization:

- Reduces read-side FFI overhead
- Reduces allocation and GC pressure from per-cell object creation
- Maintains full type safety

### Internal Data Structure Optimizations

SheetKit's internal representation minimizes allocations:

- **CompactCellRef**: Cell references stored as inline `[u8;10]` arrays instead of heap `String`
- **CellTypeTag**: Cell types stored as 1-byte enums instead of `Option<String>`
- **Sparse-to-dense conversion**: Optimized row iteration avoids intermediate allocations

These optimizations benefit both Rust and Node.js performance.

### Sparse and Dense Encoding

The buffer layout follows the traversal mode. The default sparse layout stores only occupied cells, so its size tracks the data rather than the bounding rectangle. The dense layout stores a slot for every cell in the rectangle and is used only when requested with `mode: 'dense'`.

### Reader Paths

Worksheet rows and cells are read by a direct reader built on quick-xml's low-level event reader, without quick-xml's serde layer. It handles worksheets in XML 1.0 whose elements follow the schema order, the layout Excel and SheetKit write. The other worksheet elements still go through serde, as small separate documents. The shared-strings part also has a direct reader; shapes it does not handle are read again through serde.

Two kinds of worksheet are read entirely through quick-xml's serde deserializer: XML 1.1 documents, which normalize line ends differently, and worksheets that place `conditionalFormatting` before `sheetData`. Their `sheetData` is spooled to a temporary file and parsed as its own document. Both paths return the same values and parse errors. The serde path is slower, and it fails with an I/O error when the temporary directory is not writable. See [Architecture](./architecture.md#how-worksheets-are-read).

### Writer Paths

Saving writes `sheetData` directly and every other worksheet element through quick-xml's serializer. The output is byte for byte what the serializer alone would write. Rows and cells are streamed into the ZIP entry as they are written, so a save no longer builds the XML of a whole worksheet in memory first. The save limit for one XML part is checked as the bytes are written.

### SVG Rendering

SVG rendering visits only the rows and cells that have a value or a drawn style, and keeps row heights only for rows whose height is not the default. Its work follows the cells it draws and the size of its output, not the area of the range, so rendering `A1:XFD1048576` on a trusted workbook with little data does little work. Headers and gridlines produce output for every row and column, so with them the work follows that output. The SVG is byte for byte the same as before.

### Encrypted Workbooks

Trusted encrypted saves and opens stream the package through temporary files in fixed-size segments instead of holding several copies of it in memory. Above the in-memory threshold, the package's size shows up in temporary disk use rather than memory. Untrusted encrypted workbooks are still processed in memory under their finite limits. See [Large encrypted workbooks](./guide/trust-levels.md#large-encrypted-workbooks).

## Benchmark Environment

The library comparison and overhead tables on this page were measured on:

| Component | Version |
| ----------- | --------- |
| **CPU** | Apple M4 Pro |
| **RAM** | 24 GB |
| **OS** | macOS arm64 (Apple Silicon) |
| **Node.js** | v26.12.0 |
| **Rust** | rustc 1.99.1 |

Results are median values from 5 runs with 1 warmup run per scenario. The latest results were recorded at a load average of 4 to 6 from other processes, so absolute times can be slightly slower than on an idle machine. All libraries in a suite run in the same session, so comparisons between libraries stay fair.

## Benchmark Scope and Data

The numbers on this page are from SheetKit's own Rust and Node.js benchmark suites in this repository, except the phase table in [1.1 compared with 1.0.1](#v1-1-vs-1-0-1), which has no script in the repository. Results vary based on data shape, feature usage, and runtime environment.

For benchmark methodology and raw data, see [`benchmarks/COMPARISON.md`](https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/COMPARISON.md) in the repository.

## Performance Tips

### Choosing a Read Mode

SheetKit supports three read modes that control how much parsing is done during `open()`:

| Read Mode | Open Cost | Memory on Open | Best For |
| ----------- | ----------- | ---------------- | ---------- |
| `lazy` (default) | Low -- ZIP index + metadata only | Minimal | Most workloads. Sheets are parsed on first access. |
| `eager` | High -- all sheets parsed | Full workbook in memory | When you need all sheets immediately after open. |
| `stream` | Same as lazy today | Same as lazy today | Forward-compatibility mode; currently behaves like lazy in Rust core. |

```typescript
// Lazy open (default): fastest open, parses sheets on demand
const wb = await Workbook.open("huge.xlsx");
const rows = wb.getRows("Sheet1"); // Sheet1 parsed here

// Eager open: all sheets parsed during open
const wb2 = await Workbook.open("huge.xlsx", { readMode: "eager" });

// Stream mode: bounded-memory forward-only reading
const wb3 = await Workbook.open("huge.xlsx", { readMode: "stream" });
const reader = await wb3.openSheetReader("Sheet1", { batchSize: 500 });
for await (const batch of reader) {
  for (const row of batch) {
    process(row);
  }
}
```

### Deferred Auxiliary Parts

By default, auxiliary parts (comments, charts, images, pivot tables) are not parsed during open. They load on-demand when you first call a method that needs them. Set `auxParts: 'eager'` if you need all parts available immediately:

```typescript
const wb = await Workbook.open("report.xlsx", { auxParts: "eager" });
```

### For Read-Heavy Workloads

Use `OpenOptions` to load only what you need:

```typescript
const wb = await Workbook.open("huge.xlsx", {
  readMode: "lazy",
  sheetRows: 1000,      // Only read first 1000 rows per sheet
  sheets: ["Sheet1"],   // Only parse Sheet1
  maxUnzipSize: 100_000_000  // Limit uncompressed size
});
```

### Streaming Reads with SheetStreamReader

For very large files where you do not need random cell access, use `openSheetReader()` for forward-only bounded-memory iteration:

```typescript
const wb = await Workbook.open("huge.xlsx", { readMode: "stream" });
const reader = await wb.openSheetReader("Sheet1", { batchSize: 1000 });

for await (const batch of reader) {
  for (const row of batch) {
    // Process each row -- only one batch in memory at a time
  }
}
```

### Raw Buffer V2 Transfer

`getRowsBufferV2()` produces a v2 binary buffer with inline strings, enabling incremental row-by-row decoding without eagerly materializing a global string table:

```typescript
const bufV2 = wb.getRowsBufferV2("Sheet1");
```

For sheets with many repeated strings, pass `stringReferences: true`. Each repeated shared string is then stored once, later cells hold a 4-byte reference to it, and the decoder decodes the text once. A buffer that contains a reference says version 3 in its header and needs a SheetKit 1.1 or later decoder. `getRows`, `getRowsIterator`, `toJSON`, `toCSV`, and `toHTML` already use references internally.

```typescript
const compact = wb.getRowsBufferV2("Sheet1", { stringReferences: true });
```

### Copy-on-Write Save

When saving a workbook opened in `lazy` mode, unchanged sheets are written directly from the original ZIP entry without parse-serialize round-trips. This significantly reduces save latency for workloads that modify only a few sheets in a large workbook.

### Save Durability

`save()` replaces the destination atomically through a temporary file in the same directory and does not flush it to storage, which keeps small saves fast (about 1.6 ms for a 1k x 10 workbook on the benchmark machine). The temporary file and rename cost about 0.2 to 0.4 ms per save compared with an in-place overwrite. Pass `durable: true` in Node.js or `SaveOptions { durable: true }` in Rust when the file must survive a power loss; on the macOS benchmark machine this adds about 7 ms per save. See [Workbook API](./api-reference/workbook.md) for what each mode guarantees.

### For Write-Heavy Workloads

Use `StreamWriter` for sequential row writes. `StreamWriter` spools completed row XML to a temporary file instead of keeping all rows in memory; it buffers the current row and keeps sheet metadata such as column settings and merged ranges in memory:

```typescript
const wb = new Workbook();
const sw = wb.newStreamWriter("LargeSheet");

for (let i = 1; i <= 100_000; i++) {
  sw.writeRow(i, [`Item_${i}`, i * 1.5]);
}

wb.applyStreamWriter(sw);
await wb.save("output.xlsx");
```

### For Large Files

Combine lazy open with `StreamWriter`:

```typescript
// Lazy open -- only metadata is parsed
const wb = await Workbook.open("input.xlsx");

// Process with streaming
const sw = wb.newStreamWriter("ProcessedData");
// ... process data ...
wb.applyStreamWriter(sw);
```

> **Note:** Cell values in streamed sheets cannot be read directly after `applyStreamWriter`. Save the workbook and reopen it to read the data.

### Large Files from Trusted Sources

Opened files are untrusted by default, and large legitimate files can hit the default limits. Open files from trusted sources with `trust: 'trusted'` (`OpenOptions::trust(Trust::Trusted)` in Rust) so that size, count, and work limits do not stop them. See [Trust Levels](./guide/trust-levels.md).

## Performance KPIs and Regression Criteria

This section defines measurable KPI thresholds for the three read modes (`lazy`, `stream`, `eager`) introduced in the async-first lazy-open refactor. All targets are expressed relative to the current `Full` mode baseline. A regression is any measured value that exceeds the tolerance defined here.

### Reference Fixtures

The primary fixtures used for KPI measurement are:

| Fixture | Rows | Columns | Size | Purpose |
| --------- | ------ | --------- | ------ | --------- |
| `large-data.xlsx` | 50,001 | 20 | 7.2 MB | Peak RSS and throughput (primary) |
| `scale-100k.xlsx` | 100,001 | 10 | 7.2 MB | Scaling upper bound |
| `scale-10k.xlsx` | 10,001 | 10 | 727 KB | Mid-range baseline |
| `scale-1k.xlsx` | 1,001 | 10 | 75 KB | Overhead measurement |
| `multi-sheet.xlsx` | 50,010 | 10 | 3.7 MB | Multi-sheet lazy hydration |

### Open Latency

Measured as time from `open()` / `Workbook::open()` call to returned handle, excluding any subsequent data access.

| Read Mode | Target (relative to Full baseline) | Tolerance | Notes |
| ----------- | ------------------------------------- | ----------- | ------- |
| `lazy` | < 30% of Full | +5% | Metadata + ZIP index only; no sheet XML parse |
| `stream` | Same target as lazy (current implementation) | +5% | Currently same implementation as lazy; keep separate KPI for future divergence |
| `eager` | No regression | +5% | Same behavior as current Full mode |

**Measurement**: Compare median open latency across all reference fixtures. Lazy and stream targets apply to every fixture individually (not just the aggregate).

### Peak RSS (Memory)

Measured as peak resident set size during the operation. Use `--expose-gc` in Node.js benchmarks and external RSS sampling for Rust benchmarks.

| Read Mode | Scenario | Target (relative to Full baseline) | Tolerance |
| ----------- | ---------- | ------------------------------------ | ----------- |
| `lazy` | Open only (no data access) | < 20% of Full peak RSS | +5% |
| `lazy` | Open + single sheet read | < 40% of Full peak RSS | +5% |
| `lazy` | Open + all sheets read | No regression | +10% |
| `stream` | Any file size | < 50 MB absolute | +10 MB |
| `eager` | Full workbook | No regression | +5% |

**Primary fixture for RSS**: `large-data.xlsx` (50k x 20, 1M cells). The `stream` mode 50 MB bound must hold for `scale-100k.xlsx` as well.

### getRows Throughput

Measured as total time for `getRows("Sheet1")` on a pre-opened workbook, or equivalent Rust `get_rows()`.

| Read Mode | Scenario | Target (relative to Full baseline) | Tolerance |
| ----------- | ---------- | ------------------------------------ | ----------- |
| `lazy` | Lazy open then getRows | No regression | +10% |
| `stream` | Batch iteration (all rows) | >= 80% of eager throughput | -20% floor |
| `eager` | getRows on pre-opened | No regression | +5% |

**Measurement**: Use `getRows-only` (pre-opened) category from `bench-baseline.ts` and `get_rows` group from `open_modes.rs`. The lazy-then-read scenario includes the on-demand hydration cost.

### Save Latency

Measured as time from `save()` call to file written, using a temporary file target.

| Read Mode | Scenario | Target (relative to Full baseline) | Tolerance |
| ----------- | ---------- | ------------------------------------ | ----------- |
| `lazy` | Untouched workbook save | < 50% of Full save | +10% |
| `lazy` | Single-cell edit then save | No regression | +10% |
| `eager` | Full save | No regression | +5% |

**Rationale**: Untouched lazy workbooks should benefit from passthrough (no parse-serialize round-trip for unchanged parts). The single-cell edit scenario verifies that selective materialization does not introduce unexpected overhead.

### Node.js Async Overhead

Measured as the ratio of async API latency to sync API latency for equivalent operations.

| Operation | Max Async/Sync Ratio | Notes |
| ----------- | --------------------- | ------- |
| `open` (path) | 1.3x | Worker thread dispatch overhead |
| `openBuffer` | 1.3x | Buffer transfer + dispatch |
| `getRows` | 1.2x | Data marshalling overhead |
| `save` | 1.3x | File I/O + dispatch |

These ratios apply to the `eager` mode baseline. In `lazy` mode, async open should be faster in absolute terms since it does less work.

### Regression Fail Criteria

A benchmark result is a **regression** if any of the following hold:

1. **Open latency** for any read mode exceeds the target + tolerance on any reference fixture.
2. **Peak RSS** for any read mode exceeds the target + tolerance on `large-data.xlsx` or `scale-100k.xlsx`.
3. **getRows throughput** for any read mode is slower than the target - tolerance on any reference fixture.
4. **Save latency** for any scenario exceeds the target + tolerance on any reference fixture.
5. **Stream mode RSS** exceeds 60 MB (50 MB target + 10 MB tolerance) on any fixture regardless of file size.

**Blocking policy**: Any regression blocks PR merge. The PR author must either fix the regression or update the baseline with justification reviewed by at least one maintainer.

### Baseline Capture Process

#### Capturing a baseline

1. Ensure fixtures exist: `cd benchmarks/node && pnpm generate`
2. Run Rust benchmarks: `cargo bench --bench open_modes`
3. Run Node.js benchmarks: `node --expose-gc --import tsx benchmarks/node/bench-baseline.ts`
4. Criterion results are stored in `target/criterion/` (Rust). Node.js results are written to `benchmarks/node/baseline-results.json`.

#### Baseline file format

The Node.js baseline is a JSON file with this structure:

```json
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
```

The Rust baseline uses Criterion's built-in JSON output under `target/criterion/<group>/<benchmark>/new/estimates.json`.

#### Updating baselines

1. Run benchmarks on consistent hardware (same machine, minimal background load).
2. Compare new results against stored baseline using percentage delta.
3. If all KPIs pass, overwrite the baseline JSON with the new results.
4. Commit the updated baseline with a message explaining the reason (optimization landed, fixture changed, etc.).

#### Comparison logic

For each KPI entry, compute:

```
delta_pct = ((new_value - baseline_value) / baseline_value) * 100
```

- Latency KPIs: positive delta = regression (slower).
- Throughput KPIs: negative delta = regression (slower).
- RSS KPIs: positive delta = regression (more memory).

A KPI **passes** if `delta_pct` is within the tolerance column. A KPI **fails** if it exceeds tolerance.

### CI Integration

#### Trigger policy

Benchmarks do not run on every PR due to execution cost and environment variability. They run under these conditions:

- **Manual dispatch**: Maintainer triggers the benchmark workflow via `workflow_dispatch`.
- **Label trigger**: Adding the `bench` label to a PR triggers the benchmark job.
- **Release branches**: Benchmarks run automatically on PRs targeting `main` that modify files in `crates/sheetkit-core/src/` or `packages/sheetkit/src/`.

#### CI workflow steps

1. Generate fixtures if not cached.
2. Run Rust benchmarks (`cargo bench --bench open_modes -- --output-format bencher`).
3. Run Node.js benchmarks (`node --expose-gc --import tsx benchmarks/node/bench-baseline.ts`).
4. Compare results against stored baseline.
5. Post a summary comment on the PR with pass/fail per KPI.

#### Summary output format

The comparison script produces a markdown table:

```
| KPI | Fixture | Baseline | Current | Delta | Status |
|-----|---------|----------|---------|-------|--------|
| open_latency/lazy | large-data | - | 45ms | - | PASS (new) |
| open_latency/eager | large-data | 387ms | 392ms | +1.3% | PASS |
| peak_rss/lazy_open | large-data | - | 18MB | - | PASS (new) |
| getRows/lazy | large-data | 387ms | 410ms | +5.9% | PASS |
| save/untouched | large-data | 520ms | 245ms | -52.9% | PASS |
```

Status values: `PASS`, `FAIL`, `PASS (new)` (no baseline to compare against).

### Running Benchmarks Locally

**Rust**:

```bash
# Full benchmark suite
cargo bench --bench open_modes

# Single benchmark group
cargo bench --bench open_modes -- open_latency

# With verbose output
cargo bench --bench open_modes -- --verbose
```

**Node.js**:

```bash
# With GC exposure for accurate RSS measurement
node --expose-gc --import tsx benchmarks/node/bench-baseline.ts

# Quick spot-check (fewer runs, less accurate)
BENCH_RUNS=3 node --expose-gc --import tsx benchmarks/node/bench-baseline.ts
```

**Prerequisites**: Fixtures must be generated first. See [`benchmarks/FIXTURES.md`](https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/FIXTURES.md) for details.

## Next Steps

- [Getting Started](./getting-started.md) - Learn the basics
- [Architecture](./architecture.md) - Understand internal design
- [API Reference](./api-reference/) - See all available methods
