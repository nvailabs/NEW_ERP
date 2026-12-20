"""Model 2 - VLOOKUP Migration: pull values from the old file into the new ERP file.

Works like Excel VLOOKUP, for the whole file at once: EVERY ROW OF THE NEW FILE looks up its
matching value in the OLD file (the lookup table) and receives the retrieved values.
A supplier that appears on 50 rows of the new file therefore gets the same code on all 50 rows.

  1. direct match of the new row's value against the old file;
  2. if that fails and a value-mapping file was supplied (old value -> new value), the new value is
     translated back to the old value through the mapping and the old file is searched again.

Ambiguity is only dangerous on the LOOKUP side: if a key appears several times in the OLD file
we cannot know which record is right, so those rows are never filled automatically.
Repeated keys in the NEW file are normal and are all filled.
"""
from __future__ import annotations

import os
from typing import Optional

import numpy as np
import pandas as pd

from .common import Result, Table, blank_array, canon_series, canon_value, display_value
from .perf import PerfTracker, choose_strategy
from . import writer

OUT_NAME = "VLOOKUP_Migration_Output.xlsx"
ERR_NAME = "VLOOKUP_Migration_Errors.xlsx"
ERR_COLS = ["Old Record Number", "New Record Number", "Matching Value", "Matching Method Attempted",
            "Reason", "Source Column", "Target Column"]


def validate_selection(old: Table, new: Table, key_old: str, key_new: str, retrievals: list) -> list:
    problems = []
    if key_old not in old.df.columns:
        problems.append(f"Old matching column '{key_old}' not found.")
    if key_new not in new.df.columns:
        problems.append(f"New matching column '{key_new}' not found.")
    if not retrievals:
        problems.append("Select at least one retrieve/target column pair.")
    for o, n in retrievals:
        if o not in old.df.columns:
            problems.append(f"Old retrieve column '{o}' not found.")
        if n not in new.df.columns:
            problems.append(f"New target column '{n}' not found.")
        if n == key_new:
            problems.append(f"Target column '{n}' is the matching column - it cannot be overwritten.")
    tgts = [n for _, n in retrievals]
    for n in set(tgts):
        if tgts.count(n) > 1:
            problems.append(f"Target column '{n}' is selected more than once.")
    return problems


def _reverse_value_map(mapping_df: pd.DataFrame, c_old: str, c_new: str, ci: bool) -> tuple:
    """new value -> old value. A new value claimed by several DIFFERENT old values is ambiguous."""
    m = pd.DataFrame({"o": canon_series(mapping_df[c_old], ignore_case=ci),
                      "n": canon_series(mapping_df[c_new], ignore_case=ci)})
    m = m[(m["o"] != "") & (m["n"] != "")].drop_duplicates()
    amb = set(m.loc[m["n"].duplicated(keep=False), "n"])
    m = m[~m["n"].isin(amb)]
    return dict(zip(m["n"], m["o"])), amb


def run_model2(old: Table, new: Table, new_bytes: Optional[bytes], key_old: str, key_new: str,
               retrievals: list, out_dir: str, mapping_df: Optional[pd.DataFrame] = None,
               map_cols: Optional[tuple] = None, overwrite: bool = False, ignore_case: bool = False,
               tracker: Optional[PerfTracker] = None, file_bytes: int = 0,
               force_streaming: bool = False) -> Result:
    res = Result("VLOOKUP Migration")
    probs = validate_selection(old, new, key_old, key_new, retrievals)
    if probs:
        raise ValueError(" ".join(probs))
    n_old, n_new = old.n_rows, new.n_rows
    tracker = tracker or PerfTracker(n_new, new.n_cols)
    res.warnings += old.warnings + new.warnings
    have_map = mapping_df is not None and map_cols is not None

    # ---- index the OLD file (the lookup table) once; reused for every retrieval column
    tracker.set_stage("Building lookup index", 0.05)
    old_k = canon_series(old.df[key_old], ignore_case=ignore_case)
    new_k = canon_series(new.df[key_new], ignore_case=ignore_case)
    old_blank = (old_k == "").to_numpy()
    old_dup = (old_k.duplicated(keep=False) & (old_k != "")).to_numpy()
    old_cnt = old_k.map(old_k.value_counts())
    uniq = ~old_blank & ~old_dup
    old_lookup = pd.Series(np.arange(n_old)[uniq], index=old_k[uniq].to_numpy())
    old_dupkeys = set(old_k[old_dup])
    old_cnt_by_key = old_k.value_counts()

    # ---- resolve every NEW row to at most one OLD record
    tracker.set_stage("Matching records", 0.2)
    new_blank = (new_k == "").to_numpy()
    pos = new_k.map(old_lookup).to_numpy(dtype="float64", na_value=np.nan).copy()
    method = np.full(n_new, "Direct match" if not have_map else "Direct match -> value-mapping file", dtype=object)
    reason = np.full(n_new, "", dtype=object)
    reason[new_blank] = "Matching value is empty in the new file."

    hit_dup = new_k.isin(old_dupkeys).to_numpy() & ~new_blank
    reason[hit_dup & (reason == "")] = [
        f"Ambiguous: matching value appears {c} times in the old file."
        for c in new_k[hit_dup & (reason == "")].map(old_cnt_by_key).to_numpy()]
    pos[hit_dup | new_blank] = np.nan

    if have_map:
        rev, amb_new_vals = _reverse_value_map(mapping_df, map_cols[0], map_cols[1], ignore_case)
        todo = np.isnan(pos) & (reason == "")
        mapped_old = new_k.map(rev)
        amb_map = todo & new_k.isin(amb_new_vals).to_numpy()
        reason[amb_map] = "Ambiguous: the mapping file links this value to several different old values."
        todo &= ~amb_map
        m_has = todo & mapped_old.notna().to_numpy()
        m_dup = m_has & mapped_old.isin(old_dupkeys).to_numpy()
        reason[m_dup] = [f"Ambiguous: the mapped old value appears {c} times in the old file."
                         for c in mapped_old[m_dup].map(old_cnt_by_key).to_numpy()]
        m_has &= ~m_dup
        pos_map = mapped_old.where(m_has).map(old_lookup).to_numpy(dtype="float64", na_value=np.nan)
        got = m_has & ~np.isnan(pos_map)
        pos[got] = pos_map[got]
        method[got] = "Value-mapping file"
    else:
        method[:] = "Direct match (no mapping file supplied)"

    resolved = ~np.isnan(pos) & (reason == "")
    reason[~resolved & (reason == "")] = (
        "Not found in the old file" + (" (neither directly nor through the mapping file)." if have_map
                                      else "; no mapping file supplied."))
    ni = np.flatnonzero(resolved)                 # new rows that will be filled
    oi = pos[ni].astype(np.int64)                 # the old record each of them uses
    tracker.set_fraction(0.5)

    # ---- retrieve every selected column using the same resolved positions
    tracker.set_stage("Retrieving values", 0.5)
    arrays, changes = {}, {}
    stat = {"Values inserted": 0, "Existing values preserved": 0, "Existing values overwritten": 0,
            "Old value empty (nothing to insert)": 0, "Preserved values that differ from old": 0}
    for k, (o_col, n_col) in enumerate(retrievals):
        tgt = new.df[n_col].to_numpy(dtype=object).copy()
        ov = old.df[o_col].to_numpy(dtype=object)[oi]
        tv = tgt[ni]
        ob, tb = blank_array(ov), blank_array(tv)
        put = ~ob & (tb | overwrite)
        tgt[ni[put]] = ov[put]
        keep = ~ob & ~tb & (not overwrite)
        stat["Values inserted"] += int((put & tb).sum())
        stat["Existing values overwritten"] += int((put & ~tb).sum())
        stat["Existing values preserved"] += int(keep.sum())
        stat["Old value empty (nothing to insert)"] += int(ob.sum())
        if keep.any():
            stat["Preserved values that differ from old"] += int(sum(
                canon_value(a) != canon_value(b) for a, b in zip(ov[keep], tv[keep])))
        arrays[n_col] = tgt
        changes[n_col] = (ni[put], ov[put])
        tracker.set_fraction(0.5 + 0.3 * (k + 1) / len(retrievals))

    # ---- error report (old records that could not be used + new rows that could not be filled)
    tracker.set_stage("Building error report", 0.8)
    used = np.zeros(n_old, dtype=bool)
    used[oi] = True
    o_reason = np.full(n_old, "", dtype=object)
    o_reason[old_blank] = "Matching value is empty in the old file."
    o_reason[old_dup] = [f"Ambiguous: matching value appears {c} times in the old file."
                         for c in old_cnt.to_numpy()[old_dup]]
    nf = ~used & (o_reason == "")
    o_reason[nf] = ("Not found in the new file" + (" (neither directly nor through the mapping file)."
                                                    if have_map else "; no mapping file supplied."))
    old_bad = np.flatnonzero(o_reason != "")
    new_bad = np.flatnonzero(~resolved)
    tracker.set_errors(len(old_bad) + len(new_bad))
    rows = []
    ok_raw, nk_raw = old.df[key_old].to_numpy(dtype=object), new.df[key_new].to_numpy(dtype=object)
    for i in old_bad:
        for o_col, n_col in retrievals:
            rows.append((old.source_row(i), "", display_value(ok_raw[i]),
                         "Direct match" + (" -> value-mapping file" if have_map else ""), o_reason[i], o_col, n_col))
    for j in new_bad:
        for o_col, n_col in retrievals:
            rows.append(("", new.source_row(j), display_value(nk_raw[j]), method[j], reason[j], o_col, n_col))
    err_df = pd.DataFrame(rows, columns=ERR_COLS)

    # ---- write outputs
    strat = choose_strategy(n_new, new.n_cols, file_bytes)
    use_template = new.is_excel and new_bytes is not None and strat["styled"] and not force_streaming
    tracker.set_stage("Writing output (" + ("patching ERP workbook" if use_template else "streaming") + ")", 0.82)
    out_path = os.path.join(out_dir, OUT_NAME)
    if use_template:
        out_path = writer.patch_workbook(out_path, new_bytes, new, changes)
    else:
        out_df = new.df.copy()
        for c, a in arrays.items():
            out_df[c] = a
        out_path = writer.write_full(out_path, new.original_headers, out_df, new.preamble,
                                     lambda f: tracker.set_fraction(0.82 + 0.1 * f))
    err_path = writer.write_report(os.path.join(out_dir, ERR_NAME), err_df, "Errors")
    res.files = {"VLOOKUP Migration Output": out_path, "VLOOKUP Migration Errors": err_path}

    # ---- verification
    tracker.set_stage("Verifying outputs", 0.95)
    got = writer.count_data_rows(out_path, new.header_row, new.sheet if use_template else None)
    res.check("Output keeps every record of the new ERP file", got == n_new, f"new file={n_new}, output={got}")
    res.check("Every new record is either matched or in the error report",
              len(ni) + len(new_bad) == n_new, f"new={n_new}, matched={len(ni)}, failed={len(new_bad)}")
    res.check("Every old record is either used or in the error report",
              int(used.sum()) + len(old_bad) == n_old,
              f"old={n_old}, used={int(used.sum())}, flagged={len(old_bad)}")
    got_e = writer.count_data_rows(err_path, 1)
    res.check("Error report row count matches recorded errors", got_e == len(err_df),
              f"recorded={len(err_df)}, file={got_e}")
    if out_path.endswith(".csv"):
        res.warnings.append("Output exceeds Excel's row limit, so it was written as CSV (nothing truncated).")

    res.stats = {"Old records": n_old, "New records": n_new, "New records matched": len(ni),
                 "New records not matched": len(new_bad), "Old records used": int(used.sum()),
                 "Old records not used / flagged": len(old_bad), "Retrieve pairs": len(retrievals),
                 "Overwrite existing values": "ON" if overwrite else "OFF (default)", **stat}
    out_preview = new.df.head(200).copy()
    for c, a in arrays.items():
        out_preview[c] = a[:200]
    res.preview = {"Output (first rows)": out_preview, "Errors": err_df.head(200)}
    res.metrics = tracker.finish()
    return res


def check_mapping_direction(old_keys: pd.Series, new_keys: pd.Series, mapping_df: pd.DataFrame,
                            c_left: str, c_right: str, ignore_case: bool = False) -> dict:
    """Does the mapping read old-file value -> new-file value, or the other way round?
    Counts how many mapping rows fit each direction."""
    ok = set(canon_series(old_keys, ignore_case=ignore_case)) - {""}
    nk = set(canon_series(new_keys, ignore_case=ignore_case)) - {""}
    left = canon_series(mapping_df[c_left], ignore_case=ignore_case)
    right = canon_series(mapping_df[c_right], ignore_case=ignore_case)
    as_selected = int((left.isin(ok) & right.isin(nk)).sum())
    swapped = int((right.isin(ok) & left.isin(nk)).sum())
    return {"rows": len(mapping_df), "as_selected": as_selected, "swapped": swapped}
