"""Shared file-reading, normalisation and result types used by all three models.

Design rules (from the spec):
  * every value is read as an *object* so raw values are preserved (no type guessing);
  * nothing is truncated: no row/column/cell limits are imposed here;
  * trailing blank rows are the only thing trimmed (they are not data).
"""
from __future__ import annotations

import csv
import io
import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime, time
from typing import Any, Optional

import numpy as np
import pandas as pd

EXCEL_ERRORS = {"#REF!", "#N/A", "#DIV/0!", "#VALUE!", "#NAME?", "#NULL!", "#NUM!"}
PEEK_ROWS = 30
SUPPORTED_EXCEL = (".xlsx", ".xlsm")
SUPPORTED_CSV = (".csv", ".tsv", ".txt")


class DataLoadError(Exception):
    """Raised with a user-readable message when a file cannot be read."""


# --------------------------------------------------------------------------- values
def is_blank_value(v: Any) -> bool:
    if v is None or v is pd.NaT:
        return True
    if isinstance(v, float) and math.isnan(v):
        return True
    if isinstance(v, str) and v.strip() == "":
        return True
    return False


def blank_array(values) -> np.ndarray:
    return np.fromiter((is_blank_value(v) for v in values), dtype=bool, count=len(values))


def canon_value(v: Any, trim: bool = True, ignore_case: bool = False) -> str:
    """Canonical text used for matching/comparing.  101, 101.0 and "101" are equal;
    "00123" and 123 are NOT (leading zeros in IDs are meaningful)."""
    if is_blank_value(v):
        return ""
    if isinstance(v, (bool, np.bool_)):
        s = str(bool(v))
    elif isinstance(v, (int, np.integer)):
        s = str(int(v))
    elif isinstance(v, (float, np.floating)):
        f = float(v)
        s = str(int(f)) if f.is_integer() and abs(f) < 1e15 else format(f, ".15g")
    elif isinstance(v, datetime):  # includes pd.Timestamp
        midnight = not (v.hour or v.minute or v.second or v.microsecond)
        s = v.date().isoformat() if midnight else v.isoformat()
    elif isinstance(v, (date, time)):
        s = v.isoformat()
    else:
        s = str(v)
    if trim:
        s = s.strip()
    if ignore_case:
        s = s.casefold()
    return s


def canon_series(s: pd.Series, trim: bool = True, ignore_case: bool = False) -> pd.Series:
    return pd.Series([canon_value(v, trim, ignore_case) for v in s.to_numpy(dtype=object)],
                     index=s.index, dtype=object)


def display_value(v: Any) -> str:
    return "(blank)" if is_blank_value(v) else canon_value(v, trim=False)


# --------------------------------------------------------------------------- table
@dataclass
class Table:
    name: str
    sheet: Optional[str]
    header_row: int                  # 1-based row number of the header in the file
    df: pd.DataFrame                 # object dtype, unique column labels
    original_headers: list           # header text exactly as in the file (same order as df.columns)
    col_idx: list                    # 1-based sheet column of each df column
    preamble: list                   # rows above the header (kept for template structure)
    warnings: list = field(default_factory=list)
    is_excel: bool = True

    @property
    def n_rows(self) -> int:
        return len(self.df)

    @property
    def n_cols(self) -> int:
        return self.df.shape[1]

    def source_row(self, i: int) -> int:
        """Row number in the original file of data record i (0-based)."""
        return self.header_row + 1 + int(i)


def _ext(name: str) -> str:
    return "." + name.lower().rsplit(".", 1)[-1] if "." in name else ""


def is_excel_name(name: str) -> bool:
    return _ext(name) in SUPPORTED_EXCEL


def list_sheets(data: bytes, name: str) -> list:
    if is_excel_name(name):
        try:
            with pd.ExcelFile(io.BytesIO(data), engine="openpyxl") as xf:
                return list(xf.sheet_names)
        except Exception as e:  # noqa: BLE001
            raise DataLoadError(f"'{name}' could not be opened as an Excel workbook: {e}") from e
    if _ext(name) in SUPPORTED_CSV:
        return ["(CSV)"]
    raise DataLoadError(f"'{name}': unsupported file type. Use .xlsx, .xlsm, .csv or .tsv.")


def _csv_kwargs(data: bytes) -> dict:
    head = data[:65536].decode("utf-8", errors="replace")
    try:
        sep = csv.Sniffer().sniff(head, delimiters=",;\t|").delimiter
    except csv.Error:
        sep = ","
    return {"sep": sep}


def _read_excel_raw(data: bytes, sheet: Optional[str], nrows: Optional[int]) -> pd.DataFrame:
    """Read via openpyxl directly (pandas would silently turn #REF!/#N/A cells into blanks)."""
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet in wb.sheetnames else wb.worksheets[0]
        ws.reset_dimensions()  # some exporters write a wrong <dimension>; recompute from the data
        rows, width = [], 0
        for r in ws.iter_rows(min_row=1, values_only=True):
            rows.append(r)
            width = max(width, len(r))
            if nrows is not None and len(rows) >= nrows:
                break
    finally:
        wb.close()
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame([tuple(r) + (None,) * (width - len(r)) for r in rows], dtype=object)


def read_raw(data: bytes, name: str, sheet: Optional[str], nrows: Optional[int] = None,
             chunksize: int = 200_000) -> pd.DataFrame:
    """Read the whole sheet/CSV with no header interpretation, every cell kept as a raw object."""
    try:
        if is_excel_name(name):
            return _read_excel_raw(data, sheet, nrows)
        kw = _csv_kwargs(data)
        for enc in ("utf-8-sig", "latin-1"):
            try:
                reader = pd.read_csv(io.BytesIO(data), header=None, dtype=object, na_filter=False,
                                     encoding=enc, chunksize=chunksize, nrows=nrows, **kw)
                parts = list(reader)  # chunked parse keeps peak memory low for large CSVs
                return pd.concat(parts, ignore_index=True) if parts else pd.DataFrame()
            except UnicodeDecodeError:
                continue
        raise DataLoadError(f"'{name}': text encoding could not be determined.")
    except DataLoadError:
        raise
    except Exception as e:  # noqa: BLE001
        raise DataLoadError(f"'{name}' could not be read: {e}") from e


def detect_header_row(raw_head: pd.DataFrame) -> int:
    """1-based header row: first row that is nearly as full as the fullest row and mostly text."""
    if raw_head.empty:
        return 1
    rows = raw_head.to_numpy(dtype=object)
    filled = np.array([sum(not is_blank_value(v) for v in r) for r in rows])
    top = filled.max()
    if top == 0:
        return 1
    for i, r in enumerate(rows):
        if filled[i] < 0.6 * top:
            continue
        vals = [v for v in r if not is_blank_value(v)]
        text = sum(isinstance(v, str) for v in vals)
        if text / max(len(vals), 1) >= 0.7:
            return i + 1
    return 1


def build_table(raw: pd.DataFrame, header_row: int, name: str, sheet: Optional[str]) -> Table:
    if raw.empty or header_row > len(raw):
        raise DataLoadError(f"'{name}': header row {header_row} is beyond the end of the data.")
    warnings = []
    hdr = raw.iloc[header_row - 1].tolist()
    labels, seen = [], {}
    for j, h in enumerate(hdr):
        lab = "" if is_blank_value(h) else str(h).strip()
        if lab == "":
            lab = f"Unnamed_{j + 1}"
        if lab in seen:
            seen[lab] += 1
            new = f"{lab}.{seen[lab]}"
            warnings.append(f"Duplicate column name '{lab}' renamed to '{new}' for selection.")
            lab = new
        else:
            seen[lab] = 0
        labels.append(lab)
    data = raw.iloc[header_row:].reset_index(drop=True)
    data.columns = labels
    # drop columns that are completely empty AND have no header
    keep = [j for j, lab in enumerate(labels)
            if not (lab.startswith("Unnamed_") and is_blank_value(hdr[j])
                    and all(is_blank_value(v) for v in data.iloc[:, j].to_numpy(dtype=object)))]
    data = data.iloc[:, keep]
    # trim trailing blank rows only (they are not records)
    n = len(data)
    arr = data.to_numpy(dtype=object)
    while n > 0 and all(is_blank_value(v) for v in arr[n - 1]):
        n -= 1
    data = data.iloc[:n].reset_index(drop=True)
    blank_mid = int(sum(all(is_blank_value(v) for v in r) for r in data.to_numpy(dtype=object)))
    if blank_mid:
        warnings.append(f"{blank_mid} completely blank row(s) inside the data were kept in place.")
    pre = [[raw.iat[r, j] for j in keep] for r in range(header_row - 1)]
    return Table(name=name, sheet=sheet, header_row=header_row, df=data,
                 original_headers=[hdr[j] for j in keep], col_idx=[j + 1 for j in keep],
                 preamble=pre, warnings=warnings, is_excel=is_excel_name(name))


def load_table(data: bytes, name: str, sheet: Optional[str], header_row: Optional[int] = None) -> Table:
    raw = read_raw(data, name, sheet)
    if header_row is None:
        header_row = detect_header_row(raw.head(PEEK_ROWS))
    return build_table(raw, header_row, name, sheet)


def peek(data: bytes, name: str, sheet: Optional[str]) -> tuple:
    """(first rows as raw frame, detected header row) - cheap, used for the header-row picker."""
    head = read_raw(data, name, sheet, nrows=PEEK_ROWS)
    return head, detect_header_row(head)


# --------------------------------------------------------------------------- result
@dataclass
class Result:
    model: str
    files: dict = field(default_factory=dict)      # label -> path
    stats: dict = field(default_factory=dict)
    metrics: dict = field(default_factory=dict)
    checks: list = field(default_factory=list)     # (description, ok, detail)
    warnings: list = field(default_factory=list)
    preview: dict = field(default_factory=dict)    # name -> small DataFrame

    @property
    def verified(self) -> bool:
        return bool(self.checks) and all(ok for _, ok, _ in self.checks)

    def check(self, desc: str, ok: bool, detail: str = "") -> None:
        self.checks.append((desc, bool(ok), detail))


# --------------------------------------------------------------------------- file names
_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}


def safe_filename(name: str, default: str) -> str:
    """User-typed file name (without extension) -> a name that is valid on Windows/macOS/Linux.
    A typed .xlsx/.csv extension is dropped (the real extension is added by the caller)."""
    n = (name or "").strip()
    for ext in (".xlsx", ".xlsm", ".csv"):
        if n.lower().endswith(ext):
            n = n[: -len(ext)]
    n = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", n).strip(" .")
    if n.upper() in _RESERVED:
        n += "_file"
    return n[:120] or default
