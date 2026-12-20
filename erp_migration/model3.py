"""Model 3 - Comparison: verify old data against new ERP data and produce two mismatch files.

Indexed primary-key matching (one hash lookup per record), vectorised column comparison.
Ambiguous primary IDs (duplicates / empty) are flagged on both sides and never treated as matched.
"""
from __future__ import annotations

import os
from collections import defaultdict
from typing import Optional

import numpy as np
import pandas as pd

from .common import Result, Table, canon_series, display_value
from .perf import PerfTracker
from . import writer

OLD_NAME = "Old_Mismatched_Records.xlsx"
NEW_NAME = "New_Mismatched_Records.xlsx"


def validate_comparison(old: Table, new: Table, p_old: str, p_new: str, mapping: list) -> tuple:
    """(errors, warnings). Errors block the run: they would make us compare the wrong columns."""
    errors, warnings = [], []
    if p_old not in old.df.columns:
        errors.append(f"Old primary column '{p_old}' not found.")
    if p_new not in new.df.columns:
        errors.append(f"New primary column '{p_new}' not found.")
    seen = set()
    for o, n in mapping:
        if o not in old.df.columns:
            errors.append(f"Mapping: old column '{o}' not found in the old file.")
        if n not in new.df.columns:
            errors.append(f"Mapping: new column '{n}' not found in the new file.")
        if o == p_old and n != p_new:
            errors.append(f"Primary column '{p_old}' is mapped to '{n}' in the comparison mapping, "
                          f"but '{p_new}' was selected as the new primary column.")
        if n == p_new and o != p_old:
            errors.append(f"New primary column '{p_new}' is mapped from '{o}', "
                          f"but '{p_old}' was selected as the old primary column.")
        if (o, n) in seen:
            warnings.append(f"Mapping pair '{o}' -> '{n}' is listed twice; compared once.")
        seen.add((o, n))
    if (p_old, p_new) not in seen:
        warnings.append("The primary ID pair is not listed in the comparison mapping (it is still used for matching).")
    if not [m for m in seen if m != (p_old, p_new)]:
        warnings.append("No additional columns to compare - only presence of IDs will be checked.")
    return errors, warnings


def _join(parts: dict, n: int) -> np.ndarray:
    out = np.full(n, "", dtype=object)
    for i, p in parts.items():
        out[i] = "; ".join(p)
    return out


def run_model3(old: Table, new: Table, p_old: str, p_new: str, mapping: list, out_dir: str,
               ignore_case: bool = False, trim: bool = True,
               tracker: Optional[PerfTracker] = None) -> Result:
    res = Result("Comparison")
    errors, warns = validate_comparison(old, new, p_old, p_new, mapping)
    if errors:
        raise ValueError(" ".join(errors))
    res.warnings += old.warnings + new.warnings + warns
    tracker = tracker or PerfTracker(old.n_rows + new.n_rows, max(old.n_cols, new.n_cols))
    n_old, n_new = old.n_rows, new.n_rows

    tracker.set_stage("Building primary-key indexes", 0.05)
    ok_ = canon_series(old.df[p_old], trim, ignore_case)
    nk_ = canon_series(new.df[p_new], trim, ignore_case)
    ok, nk = ok_.to_numpy(dtype=object), nk_.to_numpy(dtype=object)
    o_blank, n_blank = ok == "", nk == ""
    o_cnt, n_cnt = ok_.map(ok_.value_counts()).to_numpy(), nk_.map(nk_.value_counts()).to_numpy()
    o_dup, n_dup = (o_cnt > 1) & ~o_blank, (n_cnt > 1) & ~n_blank
    old_keys = set(ok[~o_blank])
    new_keys = set(nk[~n_blank])
    o_dupkeys, n_dupkeys = set(ok[o_dup]), set(nk[n_dup])

    # ---- classify every record on both sides (first applicable status wins)
    tracker.set_stage("Classifying records", 0.15)
    o_in_new = np.fromiter((k in new_keys for k in ok), bool, n_old)
    o_amb_new = np.fromiter((k in n_dupkeys for k in ok), bool, n_old)
    n_in_old = np.fromiter((k in old_keys for k in nk), bool, n_new)
    n_amb_old = np.fromiter((k in o_dupkeys for k in nk), bool, n_new)

    old_reason = np.full(n_old, "", dtype=object)
    new_reason = np.full(n_new, "", dtype=object)
    old_status = np.full(n_old, "", dtype=object)
    new_status = np.full(n_new, "", dtype=object)

    def setmask(arr_r, arr_s, mask, status, text):
        m = mask & (arr_s == "")
        arr_s[m] = status
        arr_r[m] = text if isinstance(text, list) else text

    m = o_blank & (old_status == "")
    old_status[m], old_reason[m] = "Primary ID empty", "Primary ID is empty - record cannot be matched."
    m = o_dup & (old_status == "")
    old_status[m] = "Duplicate ID"
    old_reason[m] = [f"Duplicate primary ID in old file ({c} occurrences): ambiguous, not compared." for c in o_cnt[m]]
    m = ~o_in_new & (old_status == "")
    old_status[m], old_reason[m] = "Missing in New", "Missing in new file"
    m = o_amb_new & (old_status == "")
    old_status[m] = "Duplicate ID"
    old_reason[m] = [f"Primary ID appears {c} times in the new file: ambiguous, not compared."
                     for c in ok_[m].map(nk_.value_counts()).to_numpy()]

    m = n_blank & (new_status == "")
    new_status[m], new_reason[m] = "Primary ID empty", "Primary ID is empty - record cannot be matched."
    m = n_dup & (new_status == "")
    new_status[m] = "Duplicate ID"
    new_reason[m] = [f"Duplicate primary ID in new file ({c} occurrences): ambiguous, not compared." for c in n_cnt[m]]
    m = ~n_in_old & (new_status == "")
    new_status[m], new_reason[m] = "Extra in New", "Extra in new file"
    m = n_amb_old & (new_status == "")
    new_status[m] = "Duplicate ID"
    new_reason[m] = [f"Primary ID appears {c} times in the old file: ambiguous, not compared."
                     for c in nk_[m].map(ok_.value_counts()).to_numpy()]

    # ---- compare mapped columns for the unambiguous 1-to-1 pairs
    comparable_old = np.flatnonzero(old_status == "")
    lookup = pd.Series(np.flatnonzero(new_status == ""), index=nk[new_status == ""])
    comparable_new = lookup.reindex(ok[comparable_old]).to_numpy().astype(np.int64)
    pairs = []
    for o, n in mapping:
        if (o, n) != (p_old, p_new) and (o, n) not in pairs:
            pairs.append((o, n))
    o_parts, n_parts = defaultdict(list), defaultdict(list)
    col_mismatch = {}
    for k, (o, n) in enumerate(pairs):
        tracker.set_stage(f"Comparing '{o}' with '{n}'", 0.2 + 0.6 * k / max(len(pairs), 1))
        ov_raw = old.df[o].to_numpy(dtype=object)[comparable_old]
        nv_raw = new.df[n].to_numpy(dtype=object)[comparable_new]
        ov = canon_series(pd.Series(ov_raw), trim, ignore_case).to_numpy(dtype=object)
        nv = canon_series(pd.Series(nv_raw), trim, ignore_case).to_numpy(dtype=object)
        bad = np.flatnonzero(ov != nv)
        col_mismatch[f"{o} -> {n}"] = int(len(bad))
        for j in bad:
            o_parts[comparable_old[j]].append(f"{o} mismatch: New value = {display_value(nv_raw[j])}")
            n_parts[comparable_new[j]].append(f"{o} mismatch: Old value = {display_value(ov_raw[j])}")
    o_txt, n_txt = _join(o_parts, n_old), _join(n_parts, n_new)
    m = o_txt != ""
    old_status[m], old_reason[m] = "Mismatch", o_txt[m]
    m = n_txt != ""
    new_status[m], new_reason[m] = "Mismatch", n_txt[m]
    old_status[old_status == ""] = "Fully Matched"
    new_status[new_status == ""] = "Fully Matched"
    tracker.set_stage("Building mismatch files", 0.82)

    old_bad = np.flatnonzero(old_status != "Fully Matched")
    new_bad = np.flatnonzero(new_status != "Fully Matched")
    tracker.set_errors(len(old_bad) + len(new_bad))

    def mismatch_frame(t: Table, idx, reasons):
        col = "Reason" if "Reason" not in t.df.columns else "Reason (comparison)"
        f = t.df.iloc[idx].copy()
        f[col] = reasons[idx]
        return f, t.original_headers + [col]

    old_df, old_hdr = mismatch_frame(old, old_bad, old_reason)
    new_df, new_hdr = mismatch_frame(new, new_bad, new_reason)
    old_path = writer.write_full(os.path.join(out_dir, OLD_NAME), old_hdr, old_df, None, None, "Old mismatches")
    new_path = writer.write_full(os.path.join(out_dir, NEW_NAME), new_hdr, new_df, None, None, "New mismatches")
    res.files = {"Old Mismatched Records": old_path, "New Mismatched Records": new_path}

    # ---- verification
    tracker.set_stage("Verifying outputs", 0.95)
    got_o, got_n = writer.count_data_rows(old_path, 1), writer.count_data_rows(new_path, 1)
    res.check("Old mismatch file holds every flagged old record", got_o == len(old_bad),
              f"expected={len(old_bad)}, file={got_o}")
    res.check("New mismatch file holds every flagged new record", got_n == len(new_bad),
              f"expected={len(new_bad)}, file={got_n}")
    ok_old = int((old_status == "Fully Matched").sum())
    ok_new = int((new_status == "Fully Matched").sum())
    res.check("Old file reconciles (matched + flagged = total)", ok_old + len(old_bad) == n_old,
              f"{ok_old} + {len(old_bad)} = {ok_old + len(old_bad)} of {n_old}")
    res.check("New file reconciles (matched + flagged = total)", ok_new + len(new_bad) == n_new,
              f"{ok_new} + {len(new_bad)} = {ok_new + len(new_bad)} of {n_new}")
    res.check("Fully-matched counts agree on both sides", ok_old == ok_new, f"old={ok_old}, new={ok_new}")

    so = pd.Series(old_status).value_counts().to_dict()
    sn = pd.Series(new_status).value_counts().to_dict()
    res.stats = {"Old records": n_old, "New records": n_new, "Fully matched": ok_old,
                 "Records with value mismatches": so.get("Mismatch", 0),
                 "Missing in new": so.get("Missing in New", 0), "Extra in new": sn.get("Extra in New", 0),
                 "Ambiguous (duplicate) IDs - old": so.get("Duplicate ID", 0),
                 "Ambiguous (duplicate) IDs - new": sn.get("Duplicate ID", 0),
                 "Empty primary IDs": so.get("Primary ID empty", 0) + sn.get("Primary ID empty", 0)}
    res.stats["Mismatches per column"] = col_mismatch
    results = pd.DataFrame({"Primary ID (old)": old.df[p_old].to_numpy(dtype=object), "Result": old_status}).head(500)
    res.preview = {"Old file results": results, "Old mismatches": old_df.head(200),
                   "New mismatches": new_df.head(200)}
    res.metrics = tracker.finish()
    return res
