"""Tests for what the library does while another thread is inside it.

These tests exist because `df_to_xlsx` and `dfs_to_xlsx` release the GIL for the
archive write, and `csv_to_xlsx` for its whole conversion. `TestConcurrentWrites`
covers the hazard that creates -- Rust code running with the interpreter unlocked
-- and `TestSaveReleasesTheGil` covers the benefit, which is the only reason to
accept the hazard.
"""

from __future__ import annotations

import errno
import multiprocessing
import os
import platform
import statistics
import sys
import threading
import time
from collections.abc import Callable
from pathlib import Path
from typing import NamedTuple, TypeVar

import pandas as pd
import pytest
import xlsxturbo

from tests.helpers import active_ws, load_workbook

ROWS = 4000

# A stuck save must fail the run rather than hang it: without these, a deadlock in the
# detached region -- the exact regression these tests exist to catch -- would stall CI
# until the job timeout with no diagnosis attached.
BARRIER_TIMEOUT_S = 30.0
CASE_TIMEOUT_S = 300.0
_RESULT = TypeVar("_RESULT")

# `scripts/coverage_report.py` builds the extension with `-Cinstrument-coverage` and sets
# this for both of the pytest passes it drives. Under that build the timing comparison
# below inverts -- see `TestSaveReleasesTheGil` -- so it is skipped there.
#
# Keyed on the script's own marker rather than on `LLVM_PROFILE_FILE`: only the first of
# those two passes sets that one, so keying on it left the second pass -- which runs
# against the same instrumented extension, under coverage.py tracing on top -- still
# making a wall-clock assertion, and failing it intermittently.
INSTRUMENTED = "XLSXTURBO_COVERAGE" in os.environ


def _frame(rows: int = ROWS) -> pd.DataFrame:
    """Build a frame big enough that the archive write is a real share of the call."""
    return pd.DataFrame(
        {
            "i": range(rows),
            "f": [x * 1.5 for x in range(rows)],
            "s": [f"row-{x}" for x in range(rows)],
        }
    )


def _run_isolated(action: Callable[..., _RESULT], *args: object, timeout: float = CASE_TIMEOUT_S) -> _RESULT:
    """Run one complete case in a disposable process, with a single wall-clock deadline."""
    # A native deadlock can hold the GIL, so the watchdog has to live in a
    # different process. Exiting the pool terminates and reaps the worker.
    with multiprocessing.get_context("spawn").Pool(1) as pool:
        result = pool.apply_async(action, args)
        try:
            value = result.get(timeout=timeout)
        except multiprocessing.TimeoutError as exc:
            raise TimeoutError(f"{action.__name__} exceeded {timeout:g}s") from exc
        # A normal worker exit flushes instrumented Rust coverage profiles.
        pool.close()
        pool.join()
        return value


def _run_threads(n_threads: int, body: Callable[[int], None]) -> tuple[float, list[str]]:
    """Release `n_threads` at once through a barrier and time them to completion.

    Args:
        n_threads: How many threads to start.
        body: Called once per thread with the thread's index.

    Returns:
        The wall time in seconds, and a description of every failure. Failures are
        returned rather than raised so the caller reports all of them, not merely
        whichever thread happened to finish first. The parent bounds the complete case.
    """
    barrier = threading.Barrier(n_threads)
    failures: list[str] = []
    lock = threading.Lock()

    def worker(index: int) -> None:
        try:
            barrier.wait(timeout=BARRIER_TIMEOUT_S)
            body(index)
        except BaseException as exc:
            with lock:
                failures.append(f"thread {index}: {type(exc).__name__}: {exc}")

    threads = [threading.Thread(target=worker, args=(i,)) for i in range(n_threads)]
    start = time.perf_counter()
    for thread in threads:
        thread.start()
    for thread in threads:
        thread.join()
    return time.perf_counter() - start, failures


def test_timed_out_case_reaps_its_worker() -> None:
    """A case that cannot finish by its deadline leaves no process waiting at shutdown."""
    existing = {child.pid for child in multiprocessing.active_children()}
    with pytest.raises(TimeoutError, match="sleep exceeded"):
        _run_isolated(time.sleep, 60, timeout=0.25)
    assert {child.pid for child in multiprocessing.active_children()} <= existing


def test_a_broken_thread_barrier_reports_each_failure(monkeypatch: pytest.MonkeyPatch) -> None:
    """A worker failing before the export still fails the case."""
    barrier = threading.Barrier(2)
    barrier.abort()
    monkeypatch.setattr(threading, "Barrier", lambda _count: barrier)
    _, failures = _run_threads(2, lambda _index: pytest.fail("worker passed a broken barrier"))
    assert sorted(failures) == ["thread 0: BrokenBarrierError: ", "thread 1: BrokenBarrierError: "]


class TestConcurrentWrites:
    """Concurrent calls must produce the same files serial ones would.

    The archive write runs without the GIL, so these exercise Rust code executing
    while other threads are live in the interpreter. Every output is read back: a
    thread that raised nothing but wrote a truncated file would otherwise pass.

    These do *not* cover the GIL release itself -- they stay green with it removed.
    They cover the hazard it introduces, which is the part that could corrupt data.
    """

    def test_eight_threads_share_one_frame(self, tmp_path: Path) -> None:
        """One DataFrame, eight concurrent readers, twenty-four verified workbooks."""
        _run_isolated(self._eight_threads_share_one_frame, tmp_path)

    @staticmethod
    def _eight_threads_share_one_frame(tmp_path: Path) -> None:
        frame = _frame()  # deliberately shared: every thread reads this one object

        def body(index: int) -> None:
            for k in range(3):
                xlsxturbo.df_to_xlsx(frame, str(tmp_path / f"t{index}-{k}.xlsx"), sheet_name="S")

        _elapsed, failures = _run_threads(8, body)
        assert not failures, failures

        written = sorted(p.name for p in tmp_path.iterdir())
        assert len(written) == 24, f"expected 24 files, got {len(written)}"
        for name in written:
            worksheet = active_ws(load_workbook(str(tmp_path / name)))
            assert worksheet.max_row == ROWS + 1, f"{name}: {worksheet.max_row} rows"
            assert worksheet.cell(ROWS + 1, 1).value == ROWS - 1, f"{name}: last row wrong"
            assert worksheet.cell(ROWS + 1, 3).value == f"row-{ROWS - 1}", f"{name}: text wrong"

    def test_multi_sheet_writes_concurrently(self, tmp_path: Path) -> None:
        """`dfs_to_xlsx` releases the GIL at the same point and needs the same cover."""
        _run_isolated(self._multi_sheet_writes_concurrently, tmp_path)

    @staticmethod
    def _multi_sheet_writes_concurrently(tmp_path: Path) -> None:
        frame = _frame()

        def body(index: int) -> None:
            xlsxturbo.dfs_to_xlsx([(frame, "one"), (frame, "two")], str(tmp_path / f"multi-{index}.xlsx"))

        _elapsed, failures = _run_threads(6, body)
        assert not failures, failures

        for index in range(6):
            workbook = load_workbook(str(tmp_path / f"multi-{index}.xlsx"))
            assert workbook.sheetnames == ["one", "two"]
            assert workbook["two"].max_row == ROWS + 1

    def test_configuration_errors_raise_correctly_from_many_threads(self, tmp_path: Path) -> None:
        """Twelve concurrent readers of the cached exception classes get one class object.

        This does *not* race the `PyOnceLock` that holds those classes: it is filled by
        `errors::register` during module import, so by the time any test runs it has been
        initialised for a long while. What it covers is concurrent *reads* of the cache
        while raising, and that `except` still matches -- which is identity, not equality.
        """
        _run_isolated(self._configuration_errors_raise_correctly_from_many_threads, tmp_path)

    @staticmethod
    def _configuration_errors_raise_correctly_from_many_threads(tmp_path: Path) -> None:
        frame = _frame()
        caught: list[type[BaseException]] = []
        lock = threading.Lock()

        def body(index: int) -> None:
            try:
                xlsxturbo.df_to_xlsx(
                    frame,
                    str(tmp_path / f"never-{index}.xlsx"),
                    column_widths={0: "wide"},  # type: ignore[dict-item]  # invalid on purpose
                )
            except BaseException as exc:
                with lock:
                    caught.append(type(exc))

        _elapsed, failures = _run_threads(12, body)
        assert not failures, failures
        assert len(caught) == 12, f"only {len(caught)} of 12 threads raised"
        # One class object, not twelve equal-looking ones: `except` matches by identity.
        assert set(caught) == {xlsxturbo.ConfigurationTypeError}

    def test_file_errors_from_inside_the_detached_save(self, tmp_path: Path) -> None:
        """A failure raised from *within* the GIL-free region must still arrive intact.

        The configuration error above is rejected before the save is reached, so it
        never crosses the detach boundary. This one does: a missing parent directory
        is detected inside `save_workbook`, and the `PyErr` for it is built after the
        GIL comes back. Eight threads do it at once.
        """
        _run_isolated(self._file_errors_from_inside_the_detached_save, tmp_path)

    @staticmethod
    def _file_errors_from_inside_the_detached_save(tmp_path: Path) -> None:
        frame = _frame()
        caught: list[tuple[type[BaseException], int | None]] = []
        lock = threading.Lock()

        def body(index: int) -> None:
            try:
                xlsxturbo.df_to_xlsx(frame, str(tmp_path / "no_such_dir" / f"{index}.xlsx"))
            except xlsxturbo.FileError as exc:
                with lock:
                    caught.append((type(exc), exc.errno))

        _elapsed, failures = _run_threads(8, body)
        assert not failures, failures
        assert len(caught) == 8, f"only {len(caught)} of 8 threads raised FileError"
        assert {kind for kind, _ in caught} == {xlsxturbo.FileError}
        assert {number for _, number in caught} == {errno.ENOENT}


ENTRY_POINTS = ("df_to_xlsx", "dfs_to_xlsx", "csv_to_xlsx")
MAX_RATIO = 0.80


def _export_case(tmp_path: Path, entry_point: str, rows: int = ROWS) -> tuple[int, Callable[[str], None]]:
    frame = _frame(rows)
    if entry_point == "df_to_xlsx":
        total = 12

        def export(name: str) -> None:
            xlsxturbo.df_to_xlsx(frame, str(tmp_path / name), sheet_name="S")
    elif entry_point == "dfs_to_xlsx":
        total = 8  # each call writes two sheets, so fewer calls for the same work

        def export(name: str) -> None:
            xlsxturbo.dfs_to_xlsx([(frame, "one"), (frame, "two")], str(tmp_path / name))
    else:
        total = 12
        source = tmp_path / "source.csv"
        frame.to_csv(source, index=False)

        # `parallel=False`: the four threads are the only parallelism this
        # measures. With rayon inside each call, both legs would also run on
        # several cores, and the ratio would no longer say what the GIL does.
        def export(name: str) -> None:
            xlsxturbo.csv_to_xlsx(source, tmp_path / name, parallel=False)

    return total, export


def _observe_save(tmp_path: Path, entry_point: str) -> None:
    # Only the archive's staging file and its final name can appear in this directory.
    out = tmp_path / "out"
    out.mkdir()
    _, export = _export_case(tmp_path, entry_point, rows=40_000)
    ready = threading.Event()
    done = threading.Event()
    observed = threading.Event()

    def watch() -> None:
        ready.set()
        while not done.is_set():
            # A directory read alone can complete with the GIL released and deliver a
            # stale name after the save. Python must run to start a SECOND lookup
            # before persist() renames the staging file.
            for path in out.iterdir():
                if path.name != "final.xlsx" and path.exists():
                    observed.set()
                    return
            time.sleep(0.001)

    observer = threading.Thread(target=watch)
    observer.start()
    try:
        assert ready.wait(BARRIER_TIMEOUT_S)
        export("out/final.xlsx")
    finally:
        done.set()
        observer.join()
    assert (out / "final.xlsx").is_file()
    assert observed.is_set(), f"{entry_point}: no Python thread progress during the staged save"


@pytest.mark.parametrize("entry_point", ENTRY_POINTS)
def test_python_thread_runs_during_save(tmp_path: Path, entry_point: str) -> None:
    """Check Python progress during the native write even on a single core."""
    _run_isolated(_observe_save, tmp_path, entry_point)


class _Sample(NamedTuple):
    wall: float
    cpu: float


def _describe(samples: list[_Sample]) -> str:
    times = [s.wall for s in samples]
    return (
        "wall/CPU (s): "
        + ", ".join(f"{s.wall:.3f}/{s.cpu:.3f}" for s in samples)
        + f", median wall={statistics.median(times):.3f}s, range={min(times):.3f}-{max(times):.3f}s"
    )


def _cpu_limits() -> str:
    """Report the worker's limits where the OS exposes them."""
    if sys.platform == "win32":
        import ctypes

        kernel = ctypes.WinDLL("kernel32")
        mask = ctypes.c_size_t()
        system = ctypes.c_size_t()
        # GetCurrentProcess() is the pseudo-handle -1, pointer-sized on Win64.
        affinity = "unknown"
        if kernel.GetProcessAffinityMask(ctypes.c_void_p(-1), ctypes.byref(mask), ctypes.byref(system)):
            affinity = hex(mask.value)
        # JobObjectCpuRateControlInformation (15) is two DWORDs. Only a hard
        # cap (ENABLE | HARD_CAP) expresses a CPU rate in hundredths of a percent.
        rate = (ctypes.c_uint32 * 2)()
        quota = "unknown"
        if kernel.QueryInformationJobObject(None, 15, ctypes.byref(rate), ctypes.sizeof(rate), None):
            quota = f"{rate[1] / 100:g}%" if rate[0] & 5 == 5 else "no hard cap"
        return f"affinity mask={affinity}, CPU quota={quota}"

    affinity = quota = "unknown"
    try:
        if hasattr(os, "sched_getaffinity"):
            affinity = str(sorted(os.sched_getaffinity(0)))
        if sys.platform == "linux":
            quota = Path("/sys/fs/cgroup/cpu.max").read_text().strip()
    except OSError:
        pass
    return f"affinity={affinity}, cpu.max={quota}"


def _environment() -> str:
    return (
        f"{platform.platform()}, Python {sys.version.splitlines()[0]}, "
        f"xlsxturbo {xlsxturbo.__version__}, coverage={INSTRUMENTED}, "
        f"logical CPUs={os.cpu_count()}, {_cpu_limits()}"
    )


@pytest.mark.skipif((os.cpu_count() or 1) < 4, reason="needs 4 cores to observe threads running in parallel")
@pytest.mark.skipif(
    INSTRUMENTED,
    reason="an -Cinstrument-coverage build inverts this comparison; see the class docstring",
)
class TestSaveReleasesTheGil:
    """Measure how well exports scale across four threads.

    This measures scaling. The staging-file observer checks Python progress. The
    gap it sits in is wide: with the GIL held across the save, four threads finish
    in 0.95-1.02x the single-threaded wall time; with it released they finish in
    about 0.43x. The threshold is 0.80x, and each leg is the best of three runs,
    because best-of is stable against a scheduler hiccup where a mean is not.

    It is skipped under `-Cinstrument-coverage`, and that is not the threshold being
    too tight. On an instrumented build four threads are *slower* than one: 1.693s
    against 1.347s, measured on a 32-core machine where the ordinary build gives
    0.43x. So the comparison there measures the instrumentation rather than the GIL,
    at any threshold. The uninstrumented CI legs on Linux, macOS and Windows all
    passed the same assertion on 4-core runners, which is what pins the cause to the
    build rather than to the core count.

    There are two detach sites, and each needs its own case. `df_to_xlsx` and
    `dfs_to_xlsx` both end in `finish_workbook` in `src/convert.rs`, which
    detaches for the archive write; both are measured, because the two calls reach
    that function by different routes. `csv_to_xlsx` detaches separately, in
    `src/lib.rs`, around its whole conversion. The `csv_to_xlsx` case was added
    after a review removed that wrapper and the whole suite stayed green: the two
    DataFrame cases cannot see it, since they never pass through it.

    The two legs are **interleaved** -- serial, parallel, serial, parallel,
    serial, parallel -- rather than run as two blocks, and best-of is taken per
    leg. Best-of protects a leg against a hiccup *inside* it; it cannot protect
    against machine load that covers the whole serial block and lifts before the
    parallel one, which inflates `serial` and produces a pass with the feature
    absent -- the one outcome this test exists to refuse. That is not
    hypothetical: during a review the `df_to_xlsx` leg passed against a build
    with neither `py.detach`, while a `cargo test` ran in the background; in
    isolation the same leg failed 10 of 10 runs. Interleaving makes any such
    load fall on both legs.

    A passing run records its ratio with `record_property`, so the number
    reaches the junit output instead of vanishing -- an assertion that prints
    nothing when it passes leaves nothing to compare a later run against.
    Measured: `--junitxml` yields `<property name="ratio" value="0.386..."/>`
    per case. pytest warns that `record_property` is "incompatible with
    junit_family 'xunit2'" and writes the property anyway; setting
    `junit_family = "legacy"` would silence it, and is not worth a change to
    `pyproject.toml` while nothing consumes the file.

    To prove a case can fail, delete the matching `py.detach` wrapper -- the one in
    `finish_workbook` in `src/convert.rs` for the two DataFrame cases, the one in
    `csv_to_xlsx` in `src/lib.rs` for the CSV case -- rebuild, and run this class:
    the affected cases report about 0.95x and go red.
    """

    @staticmethod
    def _interleaved_runs(total: int, export: Callable[[str], None]) -> tuple[list[_Sample], list[_Sample]]:
        """Keep all six measurements, alternating the two legs to share changes in load."""
        samples: dict[str, list[_Sample]] = {"s": [], "p": []}
        legs = (("s", 1, total), ("p", 4, total // 4))
        for run in range(3):
            for leg, n_threads, per_thread in legs:

                def body(index: int, leg: str = leg, run: int = run, per_thread: int = per_thread) -> None:
                    for k in range(per_thread):
                        export(f"{leg}{run}-{index}-{k}.xlsx")

                start_cpu = time.process_time()
                elapsed, failures = _run_threads(n_threads, body)
                cpu = time.process_time() - start_cpu
                assert not failures, failures
                samples[leg].append(_Sample(elapsed, cpu))
        return samples["s"], samples["p"]

    @pytest.mark.parametrize("entry_point", ENTRY_POINTS)
    def test_four_threads_beat_one_by_a_wide_margin(
        self,
        tmp_path: Path,
        entry_point: str,
        record_property: Callable[[str, object], None],
    ) -> None:
        """Four threads must finish a batch in under 80% of one thread's time.

        Args:
            tmp_path: pytest's per-test temporary directory.
            entry_point: The exported function under test.
            record_property: pytest's junit-property recorder, used so a passing
                run leaves its measured ratio behind.
        """
        single, threaded, environment = _run_isolated(self._measure_batch, tmp_path, entry_point)
        serial = min(s.wall for s in single)
        parallel = min(s.wall for s in threaded)
        ratio = parallel / serial
        record_property("ratio", ratio)

        assert ratio < MAX_RATIO, (
            f"{entry_point}: parallel / serial = {parallel:.3f}s / {serial:.3f}s = "
            f"{ratio:.3f} (required < {MAX_RATIO:.2f}), speedup = {serial / parallel:.2f}x\n"
            f"one thread: {_describe(single)}\nfour threads: {_describe(threaded)}\n{environment}"
        )

    @staticmethod
    def _measure_batch(tmp_path: Path, entry_point: str) -> tuple[list[_Sample], list[_Sample], str]:
        total, export = _export_case(tmp_path, entry_point)
        # Warm up: the first call in a process pays for lazy initialisation that would
        # otherwise land entirely on whichever leg happens to run first.
        export("warmup.xlsx")

        single, threaded = TestSaveReleasesTheGil._interleaved_runs(total, export)
        return single, threaded, _environment()


def test_timing_failure_reports_the_junit_ratio(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Reproduce the Windows near miss without making a real runner slow."""
    single = [_Sample(w, 0.4) for w in (0.500, 0.481, 0.510)]
    threaded = [_Sample(w, 0.6) for w in (0.449, 0.470, 0.460)]
    monkeypatch.setattr("tests.test_concurrency._run_isolated", lambda *_args: (single, threaded, "worker details"))
    properties: dict[str, object] = {}
    with pytest.raises(AssertionError, match=r"parallel / serial = 0.449s / 0.481s = 0.933") as exc:
        TestSaveReleasesTheGil().test_four_threads_beat_one_by_a_wide_margin(
            tmp_path, "df_to_xlsx", properties.__setitem__
        )
    assert properties["ratio"] == pytest.approx(0.449 / 0.481)
    message = str(exc.value)
    assert "required < 0.80" in message
    assert "speedup = 1.07x" in message
    assert "median wall=0.460s, range=0.449-0.470s" in message
    assert "worker details" in message
