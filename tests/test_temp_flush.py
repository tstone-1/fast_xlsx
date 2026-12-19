"""Exercise worksheet I/O after the constant-memory temporary file has opened."""

from __future__ import annotations

import errno
import multiprocessing
import signal
import sys
import tomllib
from functools import partial
from pathlib import Path

import pandas as pd
import pytest
import xlsxturbo

from tests.helpers import REPO_ROOT, repo_checkout_available


def _exercise_flush(dest: Path) -> None:
    """Limit individual file sizes in a child so the test runner stays unaffected."""
    import resource

    # A repeated value makes the worksheet XML bigger than the limit while
    # the complete ZIP fits. Prove that with the same input and destination.
    signal.signal(signal.SIGXFSZ, signal.SIG_IGN)
    old = resource.getrlimit(resource.RLIMIT_FSIZE)
    resource.setrlimit(resource.RLIMIT_FSIZE, (16384, old[1]))
    try:
        # A second row flushes the first during writing. With just one row
        # only save_to_writer can flush it.
        for rows, context in [(2, "Failed to write text"), (1, "Failed to save workbook")]:
            df = pd.DataFrame({"A": ["x" * 30000] * rows})
            xlsxturbo.df_to_xlsx(df, dest)
            original = dest.read_bytes()
            assert 0 < len(original) < 16384
            for export in (
                partial(xlsxturbo.df_to_xlsx, df, dest, constant_memory=True),
                partial(xlsxturbo.dfs_to_xlsx, [(df, "Data")], dest, constant_memory=True),
            ):
                with pytest.raises(xlsxturbo.FileError, match=context) as caught:
                    export()
                assert caught.value.errno == errno.EFBIG
                assert dest.read_bytes() == original
    finally:
        resource.setrlimit(resource.RLIMIT_FSIZE, old)


@pytest.mark.skipif(sys.platform == "win32", reason="requires RLIMIT_FSIZE and SIGXFSZ")
def test_temp_file_flush_failure(tmp_path: Path) -> None:
    """A failed row flush preserves the OS error and the previous export."""
    if not repo_checkout_available():
        pytest.skip("needs Cargo.lock to identify the writer")
    packages = tomllib.loads((REPO_ROOT / "Cargo.lock").read_text(encoding="utf-8"))["package"]
    writer = next(p for p in packages if p["name"] == "rust_xlsxwriter")
    # Upstream cc2f388 still calls itself 0.106.0 when built as a path patch.
    if writer["version"] == "0.106.0" and writer.get("source", "").startswith("registry+"):
        pytest.skip("released rust_xlsxwriter 0.106.0 panics on row flush errors before cc2f388")
    worker = multiprocessing.get_context("spawn").Process(target=_exercise_flush, args=(tmp_path / "out.xlsx",))
    worker.start()
    worker.join(60)
    if worker.is_alive():
        worker.kill()
        worker.join()
        pytest.fail("row flush worker timed out")
    assert worker.exitcode == 0
