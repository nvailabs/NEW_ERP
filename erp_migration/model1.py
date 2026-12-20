"""Model 1 - General Migration: old data -> ERP template using a column mapping.

Every source record is written in original order. A bad mapping or a suspicious cell is
recorded in the error report; it never stops the run and never removes a record.
"""
from __future__ import annotations

import os
import re
from typing import Optional

import numpy as np
import pandas as pd

from .common import EXCEL_ERRORS, Result, Table, is_blank_value
from .perf import PerfTracker, choose_strategy
from . import writer

OUT_NAME = "ERPNext_Migration_Output.xlsx"
ERR_NAME = "ERPNext_Migration_Errors.xlsx"
ERR_COLS = ["Source Row", "Source Column", "Target Column", "Value", "Reason"]


def parse_static(text):
    """Text typed/loaded for a static value -> number if it is a plain number, else unchanged text.
    '1' -> 1, '2.5' -> 2.5, but '00123' and 'ABC' stay text (leading zeros are preserved)."""
    if not isinstance(text, str):
        return text
    t = text.strip()
    if re.fullmatch(r"-?(0|[1-9]\d*)", t):
        return int(t)
    if re.fullmatch(r"-?(0|[1-9]\d*)\.\d*[1-9]", t):
        return float(t)
    return text


def validate_mapping(source: Table, template: Table, mapping: list) -> tuple:
    """Validate once, before processing.

    Each mapping item is (old_column, new_column) [= type "map"] or
    (old_column_or_static_value, new_column, type) with type "map" or "static".
    Returns (valid_maps [(old,new)], valid_statics [(value,new)], mapping_errors [dict]).
    """
    maps, statics, errors, used_targets = [], [], [], {}
    for item in mapping:
        item = tuple(item)
        first, new = item[0], item[1]
        typ = item[2] if len(item) > 2 else "map"
        first_s = "" if is_blank_value(first) else str(first)
        new_s = "" if is_blank_value(new) else str(new)
        typ_s = "" if is_blank_value(typ) else str(typ).strip().lower()
        if not first_s and not new_s and not typ_s:
            continue                                   # completely empty row
        shown_first = first_s if typ_s != "static" else f"(static value) {first_s}"
        reason = None
        if typ_s not in ("map", "static"):
            reason = f"Type '{typ_s}' is not valid - it must be 'map' or 'static'."
        elif not new_s or new_s not in template.df.columns:
            reason = f"Target column '{new_s}' does not exist in the ERP template."
        elif new_s in used_targets:
            reason = (f"Target column '{new_s}' is already filled from {used_targets[new_s]}; "
                      f"this extra mapping was ignored (no data overwritten).")
        elif typ_s == "map" and (not first_s or first_s not in source.df.columns):
            reason = f"Source column '{first_s}' does not exist in the old data file."
        elif typ_s == "static" and is_blank_value(first):
            reason = "Static value is empty - type the value to put in every row."
        if reason:
            errors.append({"Source Row": "(mapping)", "Source Column": shown_first, "Target Column": new_s,
                           "Value": "", "Reason": reason})
            continue
        if typ_s == "map":
            maps.append((first_s, new_s))
            used_targets[new_s] = f"column '{first_s}'"
        else:
            statics.append((first, new_s))
            used_targets[new_s] = f"static value '{first_s}'"
    return maps, statics, errors


def run_model1(source: Table, template: Table, template_bytes: Optional[bytes], mapping: list,
               out_dir: str, tracker: Optional[PerfTracker] = None, file_bytes: int = 0,
               force_streaming: bool = False) -> Result:
    res = Result("General Migration")
    tracker = tracker or PerfTracker(source.n_rows, source.n_cols)
    n = source.n_rows

    tracker.set_stage("Validating mapping", 0.02)
    valid, statics, map_errors = validate_mapping(source, template, mapping)
    res.warnings += source.warnings + template.warnings

    # ---- apply all mappings column-wise (vectorised; original order is untouched)
    tracker.set_stage("Applying column mappings", 0.1)
    out_cols = {c: np.full(n, "", dtype=object) for c in template.df.columns}
    cell_errs = []
    for k, (old, new) in enumerate(valid):
        arr = source.df[old].to_numpy(dtype=object)
        out_cols[new] = arr
        bad = np.flatnonzero(source.df[old].isin(EXCEL_ERRORS).to_numpy())
        if len(bad):
            cell_errs.append(pd.DataFrame({
                "Source Row": [source.source_row(i) for i in bad], "Source Column": old,
                "Target Column": new, "Value": arr[bad],
                "Reason": "Source cell contains an Excel error value (copied unchanged, please review)."}))
        tracker.set_fraction(0.1 + 0.4 * (k + 1) / max(len(valid), 1))
    for value, new in statics:                         # static: same value on every record
        col = np.empty(n, dtype=object)
        col[:] = [value] * n
        out_cols[new] = col
    out_df = pd.DataFrame(out_cols, columns=list(template.df.columns))
    out_df.index = source.df.index

    # ---- error report
    err_df = pd.concat([pd.DataFrame(map_errors, columns=ERR_COLS)] + cell_errs, ignore_index=True) \
        if (map_errors or cell_errs) else pd.DataFrame(columns=ERR_COLS)
    err_rows = err_df.loc[err_df["Source Row"] != "(mapping)", "Source Row"].nunique() if len(err_df) else 0
    tracker.set_errors(err_rows)

    # ---- write output (adaptive)
    strat = choose_strategy(n, template.n_cols, file_bytes)
    use_template = template.is_excel and template_bytes is not None and strat["styled"] and not force_streaming
    tracker.set_stage("Writing output (" + ("template-preserving" if use_template else "streaming") + ")", 0.5)
    out_path = os.path.join(out_dir, OUT_NAME)
    prog = lambda f: tracker.set_fraction(0.5 + 0.4 * f)  # noqa: E731
    if use_template:
        out_path = writer.write_into_template(out_path, template_bytes, template, out_df, prog)
    else:
        out_path = writer.write_full(out_path, template.original_headers, out_df, template.preamble, prog)
    tracker.set_stage("Writing error report", 0.92)
    err_path = writer.write_report(os.path.join(out_dir, ERR_NAME), err_df, "Errors")
    res.files = {"ERPNext Migration Output": out_path, "ERPNext Migration Errors": err_path}

    # ---- verification
    tracker.set_stage("Verifying outputs", 0.96)
    got = writer.count_data_rows(out_path, template.header_row, template.sheet if use_template else None)
    res.check("Output record count equals source record count", got == n, f"source={n}, output={got}")
    got_e = writer.count_data_rows(err_path, 1)
    res.check("Error report row count matches recorded errors", got_e == len(err_df),
              f"recorded={len(err_df)}, file={got_e}")
    if out_path.endswith(".csv"):
        res.warnings.append("Output exceeds Excel's 1,048,576-row limit, so it was written as CSV "
                            "instead of being truncated.")

    unmapped_src = [c for c in source.df.columns if c not in {o for o, _ in valid}]
    filled = {nw for _, nw in valid} | {nw for _, nw in statics}
    unmapped_tpl = [c for c in template.df.columns if c not in filled]
    res.stats = {
        "Source records": n, "Output records": got, "Mapped columns": len(valid),
        "Static-value columns": len(statics),
        "Mapping errors": len(map_errors), "Cell-level errors": int(sum(len(c) for c in cell_errs)),
        "Records with errors": int(err_rows), "Unmapped source columns": len(unmapped_src),
        "Unmapped template columns": len(unmapped_tpl), "Write mode": strat["write_mode"] if use_template
        else "streaming (write-only)",
    }
    res.preview = {"Output (first rows)": out_df.head(200), "Errors": err_df.head(200)}
    res.metrics = tracker.finish()
    return res
