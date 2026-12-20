"""Shared performance engine used by all three models.

Tracks the dashboard metrics from the spec and reports them through an optional
callback (the Streamlit UI passes one that updates progress bars/metric tiles).
"""
from __future__ import annotations

import os
import time
from typing import Callable, Optional

try:
    import psutil
except ImportError:  # pragma: no cover
    psutil = None


def memory_mb() -> float:
    if psutil is not None:
        return psutil.Process(os.getpid()).memory_info().rss / 1_048_576
    try:  # pragma: no cover
        import resource
        return resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024
    except Exception:  # noqa: BLE001
        return 0.0


def available_memory_mb() -> Optional[float]:
    return psutil.virtual_memory().available / 1_048_576 if psutil is not None else None


def choose_strategy(n_rows: int, n_cols: int, file_bytes: int) -> dict:
    """Adaptive strategy: decides how output is written (see writer.py)."""
    cells = n_rows * n_cols
    avail = available_memory_mb()
    # styled (template-preserving) writing costs roughly 50-100 bytes per cell in openpyxl
    styled_ok = cells <= 3_000_000 and (avail is None or cells * 100 / 1_048_576 < avail * 0.5)
    return {
        "cells": cells,
        "write_mode": "template-preserving" if styled_ok else "streaming (write-only)",
        "styled": styled_ok,
        "low_memory": avail is not None and file_bytes / 1_048_576 * 8 > avail,
    }


class PerfTracker:
    def __init__(self, total_records: int, total_columns: int,
                 callback: Optional[Callable[[dict, str], None]] = None, min_interval: float = 0.1):
        self.total_records = int(total_records)
        self.total_columns = int(total_columns)
        self.callback = callback
        self.min_interval = min_interval
        self.processed = 0
        self.error_records = 0
        self.stage = "Ready"
        self.t0 = time.perf_counter()
        self.peak_mb = memory_mb()
        self._last_emit = 0.0
        self._end: Optional[float] = None

    # -- updates
    def set_stage(self, stage: str, fraction: Optional[float] = None) -> None:
        self.stage = stage
        if fraction is not None:
            self.set_fraction(fraction, force=True)
        else:
            self._emit(force=True)

    def set_fraction(self, f: float, force: bool = False) -> None:
        self.processed = max(self.processed, min(self.total_records, int(self.total_records * f)))
        self._emit(force)

    def set_errors(self, n: int) -> None:
        self.error_records = int(n)

    def finish(self, stage: str = "Completed") -> dict:
        self.processed = self.total_records
        self.stage = stage
        self._end = time.perf_counter()
        self._emit(force=True)
        return self.metrics()

    # -- reporting
    def metrics(self) -> dict:
        end = self._end if self._end is not None else time.perf_counter()
        elapsed = max(end - self.t0, 1e-9)
        mem = memory_mb()
        self.peak_mb = max(self.peak_mb, mem)
        speed = self.processed / elapsed
        remaining = self.total_records - self.processed
        return {
            "Total Records": self.total_records,
            "Total Columns": self.total_columns,
            "Total Cells": self.total_records * self.total_columns,
            "Records Processed": self.processed,
            "Records Remaining": remaining,
            "Processing Speed (rec/s)": round(speed),
            "Processing Time (s)": round(elapsed, 2),
            "Memory Usage (MB)": round(mem),
            "Error Records": self.error_records,
            "Completion (%)": round(100 * self.processed / self.total_records, 1) if self.total_records else 100.0,
            "ETA (s)": round(remaining / speed, 1) if speed > 0 and remaining > 0 else 0.0,
        }

    def _emit(self, force: bool = False) -> None:
        if self.callback is None:
            return
        now = time.perf_counter()
        if force or now - self._last_emit >= self.min_interval:
            self._last_emit = now
            self.callback(self.metrics(), self.stage)
