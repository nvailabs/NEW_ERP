"""Model 1 - General Migration: old data -> ERP template using a column mapping.

Every source record is written in original order. A bad mapping or a suspicious cell is
recorded in the error report; it never stops the run and never removes a record.
"""
from __future__ import annotations

import os
from typing import Optional

import numpy as np
import pandas as pd

from .common import EXCEL_ERRORS, Result, Table
from .perf import PerfTracker, choose_strategy
from . import writer

OUT_NAME = "ERPNext_Migration_Output.xlsx"
ERR_NAME = "ERPNext_Migration_Errors.xlsx"
ERR_COLS = ["Source Row", "Source Column", "Target Column", "Value", "Reason"]


def validate_mapping(source: Table, template: Table, mapping: list) -> tuple:
    """Returns (valid [(old,new)], mapping_errors [dict]). Validated once, before processing."""
    valid, errors, used_targets = [], [], {}
    for old, new in mapping:
        old = None if old is None else str(old)
        new = None if new is None else str(new)
        if not old and not new:
            continue
        reason = None
        if not old or old not in source.df.columns:
            reason = f"Source column '{old}' does not exist in the old data file."
        elif not new or new not in template.df.columns:
            reason = f"Target column '{new}' does not exist in the ERP template."
        elif new in used_targets:
            reason = (f"Target column '{new}' is already mapped from '{used_targets[new]}'; "
                      f"this extra mapping was ignored (no data overwritten).")
        if reason:
            errors.append({"Source Row": "(mapping)", "Source Column": old or "", "Target Column": new or "",
                           "Value": "", "Reason": reason})
        else:
            valid.append((old, new))
            used_targets[new] = old
    return valid, errors


def run_model1(source: Table, template: Table, template_bytes: Optional[bytes], mapping: list,
               out_dir: str, tracker: Optional[PerfTracker] = None, file_bytes: int = 0,
               force_streaming: bool = False) -> Result:
    res = Result("General Migration")
    tracker = tracker or PerfTracker(source.n_rows, source.n_cols)
    n = source.n_rows

    tracker.set_stage("Validating mapping", 0.02)
    valid, map_errors = validate_mapping(source, template, mapping)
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
    unmapped_tpl = [c for c in template.df.columns if c not in {nw for _, nw in valid}]
    res.stats = {
        "Source records": n, "Output records": got, "Valid mappings": len(valid),
        "Mapping errors": len(map_errors), "Cell-level errors": int(sum(len(c) for c in cell_errs)),
        "Records with errors": int(err_rows), "Unmapped source columns": len(unmapped_src),
        "Unmapped template columns": len(unmapped_tpl), "Write mode": strat["write_mode"] if use_template
        else "streaming (write-only)",
    }
    res.preview = {"Output (first rows)": out_df.head(200), "Errors": err_df.head(200)}
    res.metrics = tracker.finish()
    return res
