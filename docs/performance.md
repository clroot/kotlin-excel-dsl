# Performance and Benchmarks

[한국어](performance.ko.md)

`kotlin-excel-dsl` streams `.xlsx` output using Apache POI `SXSSFWorkbook`, keeping memory usage bounded even for hundreds of thousands of rows.

## Table of Contents

- [Streaming Architecture](#streaming-architecture)
- [Best Practices for Large Datasets](#best-practices-for-large-datasets)
- [JMH Benchmarks](#jmh-benchmarks)
  - [Running Benchmarks](#running-benchmarks)
  - [Methodology](#methodology)
  - [Local Baseline Results](#local-baseline-results)

## Streaming Architecture

- **Windowed row flushing (`SXSSFWorkbook`)**: `PoiRenderer` defaults to `rowAccessWindowSize = 100`, keeping only the most recent 100 rows in memory and flushing older rows to temporary XML storage.
- **Style and font caching (`StyleCache`)**: Identical `CellStyle` instances and font combinations are cached per workbook so rendering does not hit Excel/POI's ~64,000 unique cell-style limit.
- **Incremental column width tracking (`ColumnWidthTracker`)**: For `ColumnWidth.Auto` columns, `SheetRenderer` updates max widths incrementally as each cell streams, without retaining all row values in memory.

## Best Practices for Large Datasets

1. **Stream lazily with `Sequence.asIterable()`**: `rows(...)` accepts any `Iterable<T>`. Passing `sequence.asIterable()` avoids materializing a full `List` in memory:

   ```kotlin
   val dataSequence: Sequence<User> = fetchUsersLazily()

   excel {
       sheet<User>("Users") {
           column("Name") { it.name }
           column("Email") { it.email }
           rows(dataSequence.asIterable())
       }
   }.writeTo(output)
   ```

2. **Stream directly to an `OutputStream`**: Prefer `document.writeTo(fileOrResponseStream)` over `document.toByteArray()` for large exports so the entire compressed `.xlsx` archive is not buffered in heap.
3. **Use fixed column widths when width measurement is unnecessary**: Setting `width = 20.chars` skips per-cell character width scanning on millions of cells.
4. **Keep conditional styles bounded**: Return a small set of discrete `CellStyle` values (such as status colors) rather than constructing unique style combinations per row so `StyleCache` stays effective.
5. **Tune `PoiRenderer(rowAccessWindowSize)`**: Increase the window if you want fewer temp-file flushes at the cost of holding more `Row` objects in memory, or lower it for tighter heap limits.

## JMH Benchmarks

### Running Benchmarks

Run timing and GC allocation profiling separately:

```bash
./gradlew :benchmarks:jmh --rerun-tasks
./gradlew :benchmarks:jmh -PallocationProfile --rerun-tasks
```

### Methodology

- **Harness**: JMH `1.37`, 1 fork, 1 thread, 2 × 1s warmup iterations, 3 × 1s measurement iterations (a single large-row operation may exceed 1 second).
- **Workload**: 4 columns (`Long`, `String`, `Double`, `LocalDate`) across 100K, 500K, and 1M lazily generated rows, covering input construction, DSL building, and SXSSF `.xlsx` rendering into a null output stream (disk persistence excluded, SXSSF temp I/O included).
- **Allocation metrics**: The GC profiler measures cumulative allocated bytes per operation, not peak or retained heap size.
- **Scope**: These short local runs are exploratory baselines, not cross-machine guarantees or CI pass thresholds. For stable comparisons, run multiple forks and longer warmups on dedicated hardware with fixed heap settings.

### Local Baseline Results

Measured on **2026-11-02** (Intel Core Ultra 7 270K Plus, WSL2 x86_64, Temurin `21.0.13+9`, Kotlin `2.3.21`, Gradle `9.1.0`). Full raw outputs and JVM flags are recorded in [benchmarks/results/README.md](../benchmarks/results/README.md).

| Rows | POI 6.0.0 (`ms/op`) | POI 6.0.0 Allocation (`B/op`) | POI 5.5.1 Reference (`ms/op`) |
|---|---:|---:|---:|
| 100K | 359.80 | 291,105,618 | 330.46 |
| 500K | 1,716.10 | 1,450,056,576 | 1,683.16 |
| 1M | 3,393.91 | 2,925,406,723 | 3,268.07 |

---

See [DocumentationTest.kt](../excel-dsl/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt) for executable `Sequence`, DSL, annotation, and parsing examples verified in CI via `:excel-dsl:test` (JDK 21+).
