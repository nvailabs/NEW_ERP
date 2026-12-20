"""Output writing + verification.

Two write paths:
  * template-preserving: opens the user's template/ERP workbook and writes values into it,
    so styles, column widths, validations and other sheets survive;
  * streaming (write-only): used automatically for big outputs - fast, low memory, plain styling.

If an output would exceed Excel's 1,048,576-row limit it is written as CSV instead of being
truncated (the actual file name is returned so the UI shows the truth).
"""
from __future__ import annotations

import csv
import io
import os
import zipfile
from collections import defaultdict
from typing import Callable, Iterable, Optional

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill

from .common import Table, canon_value, is_blank_value

EXCEL_MAX_ROWS = 1_048_576
CHUNK = 50_000


class TemplateMismatch(Exception):
    pass


def clean(v):
    """Convert a raw cell to something openpyxl accepts without altering its meaning."""
    if v is None or v is pd.NaT:
        return None
    if isinstance(v, str):
        if v == "":
            return None
        return ILLEGAL_CHARACTERS_RE.sub("", v)
    if isinstance(v, np.bool_):
        return bool(v)
    if isinstance(v, np.integer):
        return int(v)
    if isinstance(v, np.floating):
        return None if np.isnan(v) else float(v)
    if isinstance(v, float) and v != v:
        return None
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    return v


def _cell(ws, v):
    v = clean(v)
    if isinstance(v, str) and v.startswith("="):  # keep text that looks like a formula as text
        c = WriteOnlyCell(ws, value=v)
        c.data_type = "s"
        return c
    return v


def _iter_rows(df: pd.DataFrame, progress: Optional[Callable[[float], None]] = None) -> Iterable[list]:
    n = len(df)
    for a in range(0, n, CHUNK):
        for row in df.iloc[a:a + CHUNK].to_numpy(dtype=object):
            yield row.tolist()
        if progress:
            progress(min(1.0, (a + CHUNK) / max(n, 1)))


# --------------------------------------------------------------------------- full writes
def write_full(path: str, headers: list, df: pd.DataFrame, preamble: Optional[list] = None,
               progress: Optional[Callable[[float], None]] = None, sheet_title: str = "Sheet1") -> str:
    """Write preamble + header + all rows. Returns the real path (may become .csv)."""
    preamble = preamble or []
    if len(preamble) + 1 + len(df) > EXCEL_MAX_ROWS:
        path = os.path.splitext(path)[0] + ".csv"
        with open(path, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh)
            for r in preamble:
                w.writerow(["" if is_blank_value(v) else v for v in r])
            w.writerow(["" if is_blank_value(h) else h for h in headers])
            for r in _iter_rows(df, progress):
                w.writerow(["" if is_blank_value(v) else v for v in r])
        return path
    wb = Workbook(write_only=True)
    ws = wb.create_sheet(sheet_title)
    for r in preamble:
        ws.append([_cell(ws, v) for v in r])
    ws.append([_cell(ws, h) for h in headers])
    for r in _iter_rows(df, progress):
        ws.append([_cell(ws, v) for v in r])
    wb.save(path)
    return path


# --------------------------------------------------------------------------- template writes
def open_template(data: bytes, table: Table):
    wb = load_workbook(io.BytesIO(data))
    ws = wb[table.sheet] if table.sheet in wb.sheetnames else wb.worksheets[0]
    for lab, orig, ci in zip(table.df.columns, table.original_headers, table.col_idx):
        have = canon_value(ws.cell(row=table.header_row, column=ci).value)
        if have != canon_value(orig):
            raise TemplateMismatch(
                f"Template header mismatch at row {table.header_row}, column {ci}: "
                f"expected '{canon_value(orig)}', found '{have}'.")
    return wb, ws


def _set(ws, row, col, v):
    v = clean(v)
    c = ws.cell(row=row, column=col)
    c.value = v
    if isinstance(v, str) and v.startswith("="):
        c.data_type = "s"


def write_into_template(path: str, template_bytes: bytes, table: Table, df: pd.DataFrame,
                        progress: Optional[Callable[[float], None]] = None) -> str:
    """Model 1: put `df` (same columns as the template) below the template header."""
    if table.header_row + len(df) > EXCEL_MAX_ROWS:
        return write_full(path, table.original_headers, df, table.preamble, progress)
    wb, ws = open_template(template_bytes, table)
    if ws.max_row > table.header_row:
        ws.delete_rows(table.header_row + 1, ws.max_row - table.header_row)
    n = len(df)
    for i, row in enumerate(_iter_rows(df)):
        r = table.header_row + 1 + i
        for v, ci in zip(row, table.col_idx):
            if not is_blank_value(v):
                _set(ws, r, ci, v)
        if progress and i % 5000 == 0:
            progress(i / max(n, 1))
    wb.save(path)
    return path


def patch_workbook(path: str, data: bytes, table: Table, changes: dict) -> str:
    """Model 2: change only the cells that were filled; everything else is left untouched.
    changes: {df_column_label: (row_positions ndarray, values ndarray)}"""
    wb, ws = open_template(data, table)
    pos = {lab: ci for lab, ci in zip(table.df.columns, table.col_idx)}
    for lab, (rows, vals) in changes.items():
        ci = pos[lab]
        for p, v in zip(rows, vals):
            _set(ws, table.header_row + 1 + int(p), ci, v)
    wb.save(path)
    return path


# --------------------------------------------------------------------------- verification
def count_data_rows(path: str, header_row: int = 1, sheet: Optional[str] = None) -> int:
    """Number of rows below the header, independent of how the file was produced."""
    if path.lower().endswith(".csv"):
        n = 0
        for ch in pd.read_csv(path, header=None, dtype=object, na_filter=False,
                              encoding="utf-8-sig", chunksize=200_000):
            n += len(ch)
        return max(n - header_row, 0)
    wb = load_workbook(path, read_only=True, data_only=False)
    ws = wb[sheet] if sheet and sheet in wb.sheetnames else wb.worksheets[0]
    last = 0
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if any(v is not None for v in row):
            last = i
    wb.close()
    return max(last - header_row, 0)


def write_report(path: str, df: pd.DataFrame, title: str = "Report") -> str:
    """Simple header+rows report (error files / mismatch files)."""
    return write_full(path, list(df.columns), df, None, None, title)


# --------------------------------------------------------------------------- multi-sheet workbooks
HEADER_FILL = PatternFill("solid", fgColor="1F5C4A")
FLAG_FILL = PatternFill("solid", fgColor="F8D7DA")


def _widths(headers, df, cap=48):
    out = []
    sample = df.head(200).to_numpy(dtype=object) if len(df) else np.empty((0, len(headers)), dtype=object)
    for j, h in enumerate(headers):
        longest = max([len(str(h))] + [len(str(v)) for v in sample[:, j] if not is_blank_value(v)])
        out.append(min(max(longest + 2, 10), cap))
    return out


def write_workbook(path: str, sheets: list, progress: Optional[Callable[[float], None]] = None) -> str:
    """sheets: [(title, headers, DataFrame, highlights)] where highlights is None or
    {column_index: iterable of 0-based row indexes} to shade (mismatching cells).
    Styled header, frozen header row, filters, sensible widths. If any sheet would exceed Excel's row
    limit nothing is truncated: a .zip with one CSV per sheet is written instead."""
    if any(len(df) + 1 > EXCEL_MAX_ROWS for _, _, df, _ in sheets):
        zpath = os.path.splitext(path)[0] + ".zip"
        with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
            for title, headers, df, _ in sheets:
                buf = io.StringIO()
                w = csv.writer(buf)
                w.writerow(headers)
                for r in _iter_rows(df):
                    w.writerow(["" if is_blank_value(v) else v for v in r])
                z.writestr(f"{title}.csv", "\ufeff" + buf.getvalue())
        return zpath
    wb = Workbook(write_only=True)
    total = max(sum(len(df) for _, _, df, _ in sheets), 1)
    done = 0
    for title, headers, df, flags in sheets:
        ws = wb.create_sheet(title[:31])
        for j, w_ in enumerate(_widths(headers, df), start=1):
            ws.column_dimensions[openpyxl_col(j)].width = w_
        ws.freeze_panes = "A2"
        hdr = []
        for h in headers:
            c = WriteOnlyCell(ws, value=str(h))
            c.font, c.fill = Font(bold=True, color="FFFFFF"), HEADER_FILL
            c.alignment = Alignment(vertical="center")
            hdr.append(c)
        ws.append(hdr)
        by_row = defaultdict(list)
        for col, rows in (flags or {}).items():
            for r in rows:
                by_row[int(r)].append(int(col))
        for i, row in enumerate(_iter_rows(df)):
            if i in by_row:
                cells = []
                for j, v in enumerate(row):
                    v = clean(v)
                    if j in by_row[i]:
                        c = WriteOnlyCell(ws, value=v)
                        c.fill = FLAG_FILL
                        if isinstance(v, str) and v.startswith("="):
                            c.data_type = "s"
                        cells.append(c)
                    else:
                        cells.append(_cell(ws, v))
                ws.append(cells)
            else:
                ws.append([_cell(ws, v) for v in row])
            if progress and i % 20000 == 0:
                progress(min(1.0, (done + i) / total))
        done += len(df)
        if len(df):
            ws.auto_filter.ref = f"A1:{openpyxl_col(len(headers))}{len(df) + 1}"
    wb.save(path)
    return path


def openpyxl_col(n: int) -> str:
    from openpyxl.utils import get_column_letter
    return get_column_letter(n)


def count_rows_any(path: str, sheet: str) -> int:
    """Data rows (below the header) of one sheet of an .xlsx, or of one CSV inside a .zip."""
    if path.lower().endswith(".zip"):
        n = 0
        with zipfile.ZipFile(path) as z, z.open(f"{sheet}.csv") as fh:
            for ch in pd.read_csv(fh, header=None, dtype=object, na_filter=False,
                                  encoding="utf-8-sig", chunksize=200_000):
                n += len(ch)
        return max(n - 1, 0)
    return count_data_rows(path, 1, sheet)
