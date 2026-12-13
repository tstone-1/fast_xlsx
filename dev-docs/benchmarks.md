# Benchmarks

Moved verbatim from `AGENTS.md` on 2026-11-15, which keeps one index line per section.

## Benchmark methodology

- The main comparison suite is `benchmarks/benchmark.py`; use `--markdown` to regenerate the tables on `docs/performance.md` and `--json` for machine-readable output.
- The parallel CSV conversion suite is `benchmarks/benchmark_parallel.py`; the compression-level and thread-scaling tables come from `benchmarks/benchmark_compression.py` and `benchmarks/benchmark_threads.py`. All three print the published table with `--markdown`, and each refuses an output that does not unpack to the same workbook as its reference (`archive_contents` in `benchmark.py`).
- The compared writers, levels and thread counts run in an order rotated by one place per run (`run_order` in `benchmark.py`), so none always takes the first or last slot.
- `--memory` needs the `resource` module, so the memory column comes from a macOS or Linux machine. Which machines the published figures come from, their clones and interpreters, and how to reach them are in the gitignored `AGENTS.local.md`, because machine names and personal workflow stay out of this public repo.
- Published performance numbers are system-specific and must identify the machine, OS, Python version, and run methodology.
- Keep comparisons reproducible and fair: seed generated data, use native-fast dtypes for every compared library, perform warmup runs, report medians and standard deviations, and keep both benchmark suites methodologically aligned.
- Prefer honest, reproducible results over flattering headline numbers, including when a fairer method reduces the reported speedup.
- Generate measured documentation claims (benchmark results, variance, counts, and similar values) from their source script when practical; avoid hand-maintained factoids that silently become stale.

### Cell type tracking for table totals

Keep the shared cell writer. In the two five-million-cell workloads the median
paired cost of tracking types was about half a percent. A separate path for
exports without totals would duplicate the conversion rules for little gain.

On 2026-12-13, two release builds of `2f55f44` used the same locked dependencies.
The control returned `()` instead of `WrittenAs` from the value and row writers
and skipped allocation and updates of the column units. A separate date maximum
kept its date format only in the current build, confirming the control removed
the intended behavior.

Mac mini, Apple M4, macOS 27.2.1, Python 3.14.11, pandas 3.1.0, NumPy 2.5.4.
The comparison used the generator in `benchmarks/benchmark.py` with seed 42,
its plain and styled xlsxturbo runners and a separate unformatted numeric table
with a sum on `int_0`. Mixed frames were
100,000 x 50, the others 10,000 x 20. Each build ran in its own persistent
process. After one warmup pair per workload, the builds alternated first position.
Only the export to disk was timed. Times are medians in ms (sample standard deviation).
The last column is the median of each pair's percentage change relative to control.

| Workload | Pairs | Current | Control | Paired change |
|---|---:|---:|---:|---:|
| Mixed | 6 | 3282.9 (13.7) | 3268.8 (35.5) | +0.42% |
| Mixed, styled | 6 | 4027.0 (14.6) | 4002.9 (12.3) | +0.52% |
| Numeric | 12 | 104.9 (1.1) | 104.7 (1.0) | +0.11% |
| Strings | 12 | 166.6 (1.9) | 166.5 (3.1) | -0.85% |
| Numeric, sum | 12 | 110.6 (1.8) | 111.6 (1.5) | -1.01% |

All 106 exports including warmups matched within each workload after unpacking
and normalizing timestamps in `docProps/core.xml`. Readback of one output per
workload checked every input cell, the styled table and formats where applicable,
and the sum formula. The smaller workloads varied in both directions across pairs.
