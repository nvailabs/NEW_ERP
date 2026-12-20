"""Model 3 - Comparison: verify old data against new ERP data.

Outputs (three files):
  * Old_Mismatched_Records.xlsx - sheets: Overall Mismatch | Missing in New | Missing Values in New |
                                   Value Mismatch | Ambiguous IDs      (complete original old rows + Reason)
  * New_Mismatched_Records.xlsx - sheets: Overall Mismatch | Extra in New   | Missing Values in New |
                                   Value Mismatch | Ambiguous IDs      (complete original new rows + Reason)
  * Master_Comparison_Report.xlsx - Summary + Master Comparison (old and new side by side: Old ID, New ID,
                                   Old Name, New Name, ...) + Matched Master | Mismatch Master | Missing in New |
                                   Extra in New | Missing Values in New | Ambiguous IDs; mismatching cells shaded.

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
MASTER_NAME = "Master_Comparison_Report.xlsx"

S_OVERALL, S_MISSING_VALUES, S_VALUE, S_AMBIG = "Overall Mismatch", "Missing Values in New", "Value Mismatch", "Ambiguous IDs"
S_MISSING_REC, S_EXTRA_REC = "Missing in New", "Extra in New"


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


def _unique(names: list) -> list:
    seen, out = {}, []
    for nm in names:
        if nm in seen:
            seen[nm] += 1
            nm = f"{nm} ({seen[nm] + 1})"
        else:
            seen[nm] = 0
        out.append(nm)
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
    o_all, n_all = defaultdict(list), defaultdict(list)       # every mismatch (Overall Mismatch sheet)
    o_miss, n_miss = defaultdict(list), defaultdict(list)     # new cell blank, old has a value
    o_diff, n_diff = defaultdict(list), defaultdict(list)     # both filled but different (or old blank, new filled)
    col_mismatch, flagged = {}, {}
    for k, (o, n) in enumerate(pairs):
        tracker.set_stage(f"Comparing '{o}' with '{n}'", 0.2 + 0.5 * k / max(len(pairs), 1))
        ov_raw = old.df[o].to_numpy(dtype=object)[comparable_old]
        nv_raw = new.df[n].to_numpy(dtype=object)[comparable_new]
        ov = canon_series(pd.Series(ov_raw), trim, ignore_case).to_numpy(dtype=object)
        nv = canon_series(pd.Series(nv_raw), trim, ignore_case).to_numpy(dtype=object)
        bad = np.flatnonzero(ov != nv)
        col_mismatch[f"{o} -> {n}"] = int(len(bad))
        flagged[k] = comparable_old[bad]
        for j in bad:
            orow, nrow = comparable_old[j], comparable_new[j]
            ovd, nvd = display_value(ov_raw[j]), display_value(nv_raw[j])
            o_all[orow].append(f"{o} mismatch: New value = {nvd}")
            n_all[nrow].append(f"{o} mismatch: Old value = {ovd}")
            if nv[j] == "" and ov[j] != "":
                o_miss[orow].append(f"{o} missing in new: Old value = {ovd}")
                n_miss[nrow].append(f"{o} missing in new: Old value = {ovd}")
            else:
                o_diff[orow].append(f"{o} mismatch: New value = {nvd}")
                n_diff[nrow].append(f"{o} mismatch: Old value = {ovd}")
    o_txt, n_txt = _join(o_all, n_old), _join(n_all, n_new)
    o_miss_txt, n_miss_txt = _join(o_miss, n_old), _join(n_miss, n_new)
    o_diff_txt, n_diff_txt = _join(o_diff, n_old), _join(n_diff, n_new)
    m = o_txt != ""
    old_status[m], old_reason[m] = "Mismatch", o_txt[m]
    m = n_txt != ""
    new_status[m], new_reason[m] = "Mismatch", n_txt[m]
    old_status[old_status == ""] = "Fully Matched"
    new_status[new_status == ""] = "Fully Matched"

    # ---- the mismatch workbooks (several sheets each)
    tracker.set_stage("Building mismatch files", 0.75)

    def side_sheets(t: Table, status, reason, miss_txt, diff_txt, record_sheet, record_status):
        col = "Reason" if "Reason" not in t.df.columns else "Reason (comparison)"
        hdr = t.original_headers + [col]
        idx = {
            S_OVERALL: np.flatnonzero(status != "Fully Matched"),
            record_sheet: np.flatnonzero(status == record_status),
            S_MISSING_VALUES: np.flatnonzero(miss_txt != ""),
            S_VALUE: np.flatnonzero(diff_txt != ""),
            S_AMBIG: np.flatnonzero((status == "Duplicate ID") | (status == "Primary ID empty")),
        }
        texts = {S_OVERALL: reason, record_sheet: reason, S_MISSING_VALUES: miss_txt, S_VALUE: diff_txt, S_AMBIG: reason}
        sheets, counts = [], {}
        for name, ix in idx.items():
            f = t.df.iloc[ix].copy()
            f[col] = texts[name][ix]
            sheets.append((name, hdr, f, None))
            counts[name] = len(ix)
        return sheets, counts

    old_sheets, old_counts = side_sheets(old, old_status, old_reason, o_miss_txt, o_diff_txt, S_MISSING_REC, "Missing in New")
    new_sheets, new_counts = side_sheets(new, new_status, new_reason, n_miss_txt, n_diff_txt, S_EXTRA_REC, "Extra in New")
    old_path = writer.write_workbook(os.path.join(out_dir, OLD_NAME), old_sheets)
    new_path = writer.write_workbook(os.path.join(out_dir, NEW_NAME), new_sheets)

    # ---- master report: old and new side by side
    tracker.set_stage("Building master comparison report", 0.85)
    new_paired = np.zeros(n_new, dtype=bool)
    new_paired[comparable_new] = True
    extra_idx = np.flatnonzero(~new_paired)          # new records with no old partner (extra / ambiguous / empty)
    n_master = n_old + len(extra_idx)
    pairs_all = [(p_old, p_new)] + pairs
    heads, cols = [], []
    for o, n in pairs_all:
        oc = np.full(n_master, "", dtype=object)
        oc[:n_old] = old.df[o].to_numpy(dtype=object)
        nc = np.full(n_master, "", dtype=object)
        nvals = new.df[n].to_numpy(dtype=object)
        nc[comparable_old] = nvals[comparable_new]
        nc[n_old:] = nvals[extra_idx]
        heads += [f"Old {o}", f"New {n}"]
        cols += [oc, nc]
    heads = _unique(heads)
    result_col = np.concatenate([old_status, new_status[extra_idx]])
    reason_col = np.concatenate([old_reason, new_reason[extra_idx]])
    old_rowno = np.concatenate([np.arange(n_old) + old.header_row + 1, np.full(len(extra_idx), "", dtype=object)])
    new_rowno = np.full(n_master, "", dtype=object)
    new_rowno[comparable_old] = comparable_new + new.header_row + 1
    new_rowno[n_old:] = extra_idx + new.header_row + 1
    heads += ["Result", "Reason", "Old Row No.", "New Row No."]
    master = pd.DataFrame({h: c for h, c in zip(heads, cols + [result_col, reason_col, old_rowno, new_rowno])})
    shade = {}
    for k in range(len(pairs)):
        shade[2 * (k + 1)] = flagged[k]              # old cell of pair k
        shade[2 * (k + 1) + 1] = flagged[k]          # new cell of pair k
    so = pd.Series(old_status).value_counts().to_dict()
    sn = pd.Series(new_status).value_counts().to_dict()
    ok_old = int((old_status == "Fully Matched").sum())
    ok_new = int((new_status == "Fully Matched").sum())
    summary_rows = [("Old records", n_old), ("New records", n_new), ("Fully matched", ok_old),
                    ("Records with value mismatches", so.get("Mismatch", 0)),
                    ("Old records missing in new", so.get("Missing in New", 0)),
                    ("New records extra (not in old)", sn.get("Extra in New", 0)),
                    ("Ambiguous / empty IDs - old", so.get("Duplicate ID", 0) + so.get("Primary ID empty", 0)),
                    ("Ambiguous / empty IDs - new", sn.get("Duplicate ID", 0) + sn.get("Primary ID empty", 0)),
                    ("", ""), ("Mismatches per compared column", "")] + [(k, v) for k, v in col_mismatch.items()]
    summary = pd.DataFrame(summary_rows, columns=["Item", "Count"])
    # one master sheet per outcome, same side-by-side layout (mismatching cells stay shaded)
    outcome_ix = {
        "Matched Master": np.flatnonzero(result_col == "Fully Matched"),
        "Mismatch Master": np.flatnonzero(result_col == "Mismatch"),
        "Missing in New": np.flatnonzero(result_col == "Missing in New"),
        "Extra in New": np.flatnonzero(result_col == "Extra in New"),
        "Missing Values in New": np.flatnonzero(np.concatenate([o_miss_txt != "", np.zeros(len(extra_idx), bool)])),
        "Ambiguous IDs": np.flatnonzero((result_col == "Duplicate ID") | (result_col == "Primary ID empty")),
    }

    def master_subset(name, ix):
        pm = np.full(n_master, -1, dtype=np.int64)
        pm[ix] = np.arange(len(ix))
        sub_shade = {c: pm[r][pm[r] >= 0] for c, r in shade.items()}
        sub = master.iloc[ix].copy()
        if name == "Missing Values in New":
            sub["Reason"] = o_miss_txt[ix]            # only the blank-in-new columns are named here
        return sub, sub_shade

    master_sheets = [("Summary", ["Item", "Count"], summary, None),
                     ("Master Comparison", heads, master, shade)]
    for name, ix in outcome_ix.items():
        sub, sub_shade = master_subset(name, ix)
        master_sheets.append((name, heads, sub, sub_shade))
    master_path = writer.write_workbook(os.path.join(out_dir, MASTER_NAME), master_sheets)
    tracker.set_errors(int((old_status != "Fully Matched").sum()) + int((new_status != "Fully Matched").sum()))
    res.files = {"Old Mismatched Records": old_path, "New Mismatched Records": new_path,
                 "Master Comparison Report": master_path}

    # ---- verification (every sheet is re-read from the saved file)
    tracker.set_stage("Verifying outputs", 0.95)
    for label, path, counts in (("Old", old_path, old_counts), ("New", new_path, new_counts)):
        for sheet, expected in counts.items():
            got = writer.count_rows_any(path, sheet)
            res.check(f"{label} file - sheet '{sheet}' holds every flagged record", got == expected,
                      f"expected={expected}, file={got}")
    got_master = writer.count_rows_any(master_path, "Master Comparison")
    res.check("Master report has every old record plus the unpaired new records", got_master == n_master,
              f"expected={n_master}, file={got_master}")
    for name, ix in outcome_ix.items():
        got_s = writer.count_rows_any(master_path, name)
        res.check(f"Master report - sheet '{name}' holds every matching record", got_s == len(ix),
                  f"expected={len(ix)}, file={got_s}")
    outcomes = sum(len(outcome_ix[k]) for k in ("Matched Master", "Mismatch Master", "Missing in New", "Extra in New", "Ambiguous IDs"))
    res.check("Master report: matched + mismatch + missing + extra + ambiguous = all master rows", outcomes == n_master,
              f"{outcomes} of {n_master}")
    res.check("Old file reconciles (matched + flagged = total)", ok_old + old_counts[S_OVERALL] == n_old,
              f"{ok_old} + {old_counts[S_OVERALL]} = {ok_old + old_counts[S_OVERALL]} of {n_old}")
    res.check("New file reconciles (matched + flagged = total)", ok_new + new_counts[S_OVERALL] == n_new,
              f"{ok_new} + {new_counts[S_OVERALL]} = {ok_new + new_counts[S_OVERALL]} of {n_new}")
    res.check("Fully-matched counts agree on both sides", ok_old == ok_new, f"old={ok_old}, new={ok_new}")
    res.check("Every new record appears in the master report once",
              len(comparable_new) + len(extra_idx) == n_new, f"paired={len(comparable_new)}, appended={len(extra_idx)}, new={n_new}")

    res.stats = {"Old records": n_old, "New records": n_new, "Fully matched": ok_old,
                 "Records with value mismatches": so.get("Mismatch", 0),
                 "Old records with missing values in new": old_counts[S_MISSING_VALUES],
                 "Old records with different values": old_counts[S_VALUE],
                 "Missing in new": so.get("Missing in New", 0), "Extra in new": sn.get("Extra in New", 0),
                 "Ambiguous (duplicate) IDs - old": so.get("Duplicate ID", 0),
                 "Ambiguous (duplicate) IDs - new": sn.get("Duplicate ID", 0),
                 "Empty primary IDs": so.get("Primary ID empty", 0) + sn.get("Primary ID empty", 0)}
    res.stats["Mismatches per column"] = col_mismatch
    res.preview = {"Master comparison (first rows)": master.head(200),
                   "Old - Overall Mismatch": old_sheets[0][2].head(200),
                   "New - Overall Mismatch": new_sheets[0][2].head(200)}
    res.metrics = tracker.finish()
    return res