"""Universal ERP Data Migration Assistant - Streamlit UI.

Run:  streamlit run app.py
"""
from __future__ import annotations

import hashlib
import json
import os
import tempfile
from datetime import datetime

import pandas as pd
import streamlit as st

from erp_migration.common import (DataLoadError, Result, build_table, display_value, is_blank_value, list_sheets,
                                  peek, read_raw)
from erp_migration.model1 import parse_static, run_model1, validate_mapping
from erp_migration.model2 import check_mapping_direction, run_model2, validate_selection
from erp_migration.model3 import run_model3, validate_comparison
from erp_migration.perf import PerfTracker, available_memory_mb, choose_strategy

HISTORY_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "migration_history.json")
PREVIEW_ROWS = 25

st.set_page_config(page_title="Universal ERP Migration Assistant", page_icon="🔁", layout="wide")


# ----------------------------------------------------------------------------- caching
@st.cache_data(show_spinner=False, max_entries=16)
def cached_sheets(data: bytes, name: str):
    return list_sheets(data, name)


@st.cache_data(show_spinner=False, max_entries=16)
def cached_peek(data: bytes, name: str, sheet: str):
    return peek(data, name, sheet)


@st.cache_resource(show_spinner="Reading file...", max_entries=6)
def cached_table(data: bytes, name: str, sheet: str, header_row: int):
    """Each uploaded sheet is parsed once and reused across Streamlit reruns.
    Engines never modify the cached Table."""
    return build_table(read_raw(data, name, sheet), header_row, name, sheet)


# ----------------------------------------------------------------------------- helpers
def fingerprint(data: bytes) -> str:
    return hashlib.md5(data[:1_000_000] + len(data).to_bytes(8, "little")).hexdigest()[:8]


def file_input(label: str, key: str, help_: str = ""):
    """Upload + sheet + header-row selection + preview. Returns (Table, bytes) or (None, None)."""
    up = st.file_uploader(label, type=["xlsx", "xlsm", "csv", "tsv", "txt"], key=f"up_{key}", help=help_)
    if up is None:
        return None, None
    data = up.getvalue()
    try:
        sheets = cached_sheets(data, up.name)
        c1, c2 = st.columns([2, 1])
        sheet = c1.selectbox("Sheet", sheets, key=f"sh_{key}") if len(sheets) > 1 else sheets[0]
        head, auto = cached_peek(data, up.name, sheet)
        hdr = c2.number_input("Header row", min_value=1, value=int(auto), step=1, key=f"hr_{key}_{fingerprint(data)}_{sheet}",
                              help=f"Auto-detected: row {auto}. Change it if your headers are elsewhere.")
        table = cached_table(data, up.name, sheet, int(hdr))
    except (DataLoadError, ValueError) as e:
        st.error(str(e))
        return None, None
    st.caption(f"**{table.n_rows:,}** records  |  **{table.n_cols}** columns  |  "
               f"**{table.n_rows * table.n_cols:,}** cells  |  header at row {table.header_row}  |  {len(data) / 1_048_576:.1f} MB")
    for w in table.warnings:
        st.warning(w)
    with st.expander("Preview"):
        st.dataframe(table.df.head(PREVIEW_ROWS).astype(str), use_container_width=True)
    return table, data


def perf_ui(total_records: int, total_columns: int):
    """Progress bar + stage text + performance dashboard, driven by the shared PerfTracker."""
    bar, stage_box, dash = st.progress(0.0), st.empty(), st.empty()

    def render(m: dict, stage: str):
        bar.progress(min(m["Completion (%)"] / 100, 1.0))
        stage_box.info(f"**Stage:** {stage}   |   **ETA:** {m['ETA (s)']} s")
        with dash.container():
            keys = list(m.keys())[:10]
            for row in (keys[:5], keys[5:]):
                for col, k in zip(st.columns(5), row):
                    col.metric(k, f"{m[k]:,}" if isinstance(m[k], int) else m[k])

    return PerfTracker(total_records, total_columns, callback=render, min_interval=0.25)


def show_result(res: Result, key: str):
    """Statistics, verification checks and downloads (enabled only once everything verified)."""
    st.subheader("Summary")
    simple = {k: v for k, v in res.stats.items() if not isinstance(v, dict)}
    cols = st.columns(4)
    for i, (k, v) in enumerate(simple.items()):
        cols[i % 4].metric(k, f"{v:,}" if isinstance(v, int) else v)
    for k, v in res.stats.items():
        if isinstance(v, dict) and v:
            st.write(f"**{k}**")
            st.dataframe(pd.DataFrame({"Column pair": list(v), "Mismatches": list(v.values())}), hide_index=True)
    for w in res.warnings:
        st.warning(w)
    st.subheader("Verification")
    for desc, ok, detail in res.checks:
        (st.success if ok else st.error)(f"{'PASS' if ok else 'FAIL'} - {desc}  ({detail})")
    st.subheader("Downloads")
    if not res.verified:
        st.error("Downloads are disabled because at least one verification check failed. "
                 "Nothing was silently dropped - review the checks above.")
    cols = st.columns(len(res.files))
    for col, (label, path) in zip(cols, res.files.items()):
        with open(path, "rb") as fh:
            col.download_button(f"Download {os.path.basename(path)}", fh.read(), file_name=os.path.basename(path),
                                disabled=not res.verified, key=f"dl_{key}_{label}", use_container_width=True)
    for name, df in res.preview.items():
        with st.expander(name):
            st.dataframe(df.astype(str), use_container_width=True)


def store(model_key: str, res: Result, inputs: list):
    st.session_state.setdefault("results", {})[model_key] = res
    entry = {"time": datetime.now().isoformat(timespec="seconds"), "model": res.model, "inputs": inputs,
             "verified": res.verified, "stats": {k: v for k, v in res.stats.items() if not isinstance(v, dict)},
             "seconds": res.metrics.get("Processing Time (s)"), "files": [os.path.basename(p) for p in res.files.values()]}
    try:
        hist = json.load(open(HISTORY_FILE)) if os.path.exists(HISTORY_FILE) else []
        hist.append(entry)
        json.dump(hist, open(HISTORY_FILE, "w"), indent=1, default=str)
    except OSError:
        pass


def mapping_from_file(mp: pd.DataFrame, cols_old, cols_new) -> pd.DataFrame:
    return pd.DataFrame({"Old Column": mp.iloc[:, 0].astype(str), "New Column": mp.iloc[:, 1].astype(str)})


def advanced_options():
    with st.expander("Advanced"):
        return st.checkbox("Force streaming (write-only) output - fastest, plain styling", value=False)


# ----------------------------------------------------------------------------- pages
def page_dashboard():
    st.title("Universal ERP Data Migration Assistant")
    st.write("Three independent engines sharing one high-speed performance engine. "
             "No row/column/cell limits are imposed by this application - only the actual file-format limits "
             "(Excel: 1,048,576 rows x 16,384 columns) and your machine's memory apply. "
             "Outputs that exceed Excel's row limit are written as CSV instead of being truncated.")
    c1, c2, c3 = st.columns(3)
    c1.markdown("### Model 1 - General Migration\nMap old columns into the ERPNext template. Every source record, in order.")
    c2.markdown("### Model 2 - VLOOKUP Migration\nRetrieve values from the old file into the new ERP file. Empty targets only, by default.")
    c3.markdown("### Model 3 - Comparison\nVerify old vs new. Two mismatch files with complete original rows and reasons.")
    avail = available_memory_mb()
    st.caption(f"Available memory: {avail:,.0f} MB" if avail else "Available memory: unknown (install psutil)")
    st.caption("Large uploads: raise `server.maxUploadSize` in `.streamlit/config.toml` (preset to 5000 MB).")


def page_model1():
    st.header("Model 1 - General Migration")
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("1. Old data file")
        src, _ = file_input("Old ERP data", "m1_src")
    with c2:
        st.subheader("2. ERPNext template")
        tpl, tpl_bytes = file_input("New ERPNext template", "m1_tpl")
    st.subheader("3. Column mapping")
    static_mode = st.checkbox(
        "Include static values (3-column mapping: Old Column / Static Value, New Column, Type)", value=False, key="m1_static",
        help="Leave unticked for the normal 2-column mapping (old column -> new column). "
             "Tick it to also fill a template column with one fixed value on every row.")
    if static_mode:
        st.info("**3-column mapping file**  -  column 1: old column name (type = map) or the fixed value (type = static)  |  "
                "column 2: new template column  |  column 3: type = `map` or `static`.\n\n"
                "Example:  `Employee ID | employee_id | map`   and   `1 | company_id | static`  "
                "(every record gets company_id = 1).")
    else:
        st.caption("Normal mode: 2-column mapping file (old column, new column).")
    mfile = st.file_uploader("Mapping file (optional)", type=["xlsx", "csv"], key="m1_map")
    if not (src and tpl):
        st.info("Upload the old data file and the template to continue.")
        return
    base = None
    first_col = "Old Column / Static Value" if static_mode else "Old Column"
    if mfile is not None:
        try:
            md = mfile.getvalue()
            mraw = cached_table(md, mfile.name, cached_sheets(md, mfile.name)[0], 1)
            if static_mode and mraw.n_cols < 3:
                st.error("Static mode needs a mapping file with 3 columns (old column / value, new column, type). "
                         f"This file has {mraw.n_cols}.")
            elif static_mode:
                base = pd.DataFrame({first_col: [display_value(v) if not is_blank_value(v) else "" for v in mraw.df.iloc[:, 0]],
                                     "New Column": mraw.df.iloc[:, 1].astype(str),
                                     "Type": mraw.df.iloc[:, 2].astype(str).str.strip().str.lower()})
            else:
                base = mapping_from_file(mraw.df, None, None)
                if mraw.n_cols >= 3:
                    st.info("This mapping file has 3 columns. Tick **Include static values** to use its Type column; "
                            "otherwise only the first two columns are used and every row is treated as a normal map.")
        except (DataLoadError, ValueError) as e:
            st.error(str(e))
    if base is None:
        norm = lambda c: c.lower().replace(" ", "").replace("_", "")  # noqa: E731
        lower = {norm(c): c for c in tpl.df.columns}
        rows = [(c, lower[norm(c)]) for c in src.df.columns if norm(c) in lower]
        base = pd.DataFrame(rows, columns=["Old Column", "New Column"])
        if static_mode:
            base = base.rename(columns={"Old Column": first_col})
            base["Type"] = "map"
        st.caption("No mapping file: showing auto-suggested matches by column name. Edit freely"
                   + (" - add rows with Type = static for fixed values." if static_mode else "."))
    if static_mode:
        cfg = {first_col: st.column_config.TextColumn(help="Old column name (map) or the fixed value (static)"),
               "New Column": st.column_config.SelectboxColumn(options=list(tpl.df.columns)),
               "Type": st.column_config.SelectboxColumn(options=["map", "static"])}
    else:
        cfg = {"Old Column": st.column_config.SelectboxColumn(options=list(src.df.columns)),
               "New Column": st.column_config.SelectboxColumn(options=list(tpl.df.columns))}
    edited = st.data_editor(base, num_rows="dynamic", use_container_width=True, column_config=cfg,
                            key=f"m1_editor_{static_mode}_{len(base)}_{mfile.name if mfile else ''}")
    if static_mode:
        mapping = [(parse_static(r[first_col]) if str(r["Type"]).strip().lower() == "static" else r[first_col],
                    r["New Column"], r["Type"]) for _, r in edited.iterrows()]
    else:
        mapping = [(r["Old Column"], r["New Column"]) for _, r in edited.iterrows()]
    _, statics, map_errs = validate_mapping(src, tpl, mapping)
    if map_errs:
        st.warning(f"{len(map_errs)} mapping line(s) have problems. They will be skipped and listed in the error report:")
        st.dataframe(pd.DataFrame(map_errs)[["Source Column", "Target Column", "Reason"]], hide_index=True)
    if statics:
        st.caption("Static values: " + ", ".join(f"{display_value(v)} -> {n}" for v, n in statics))
    force = advanced_options()
    if st.button("Start migration", type="primary", key="m1_go"):
        tracker = perf_ui(src.n_rows, src.n_cols)
        res = run_model1(src, tpl, tpl_bytes, mapping, tempfile.mkdtemp(), tracker, force_streaming=force)
        store("m1", res, [src.name, tpl.name])
    if "m1" in st.session_state.get("results", {}):
        show_result(st.session_state["results"]["m1"], "m1")


def page_model2():
    st.header("Model 2 - VLOOKUP Migration")
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Old file")
        old, _ = file_input("Old ERP data", "m2_old")
    with c2:
        st.subheader("New ERP file")
        new, new_bytes = file_input("New ERP file", "m2_new")
    mfile = st.file_uploader("Value-mapping file (optional, secondary matching: old value -> new value)",
                             type=["xlsx", "csv"], key="m2_map")
    if not (old and new):
        st.info("Upload both files to continue.")
        return
    st.subheader("Matching")
    a, b = st.columns(2)
    key_old = a.selectbox("Old matching column", list(old.df.columns), key="m2_ko")
    key_new = b.selectbox("New matching column", list(new.df.columns), key="m2_kn")
    st.subheader("Retrieval (old column -> new target column)")
    n_pairs = st.number_input("Number of retrieval pairs", 1, 200, 1, key="m2_np")
    retrievals = []
    for i in range(int(n_pairs)):
        x, y = st.columns(2)
        o = x.selectbox(f"Old retrieve column #{i + 1}", list(old.df.columns), key=f"m2_ro{i}")
        n = y.selectbox(f"New target column #{i + 1}", list(new.df.columns), key=f"m2_rn{i}")
        retrievals.append((o, n))
    mapping_df, map_cols = None, None
    if mfile is not None:
        try:
            mdata = mfile.getvalue()
            mt = cached_table(mdata, mfile.name, cached_sheets(mdata, mfile.name)[0], 1)
            mapping_df = mt.df
            p, q = st.columns(2)
            map_cols = (p.selectbox("Mapping: old value column", list(mt.df.columns), key="m2_mc0"),
                        q.selectbox("Mapping: new value column", list(mt.df.columns), index=min(1, mt.n_cols - 1), key="m2_mc1"))
            chk = check_mapping_direction(old.df[key_old], new.df[key_new], mt.df, map_cols[0], map_cols[1],
                                          st.session_state.get("m2_ic", False))
            if chk["swapped"] > chk["as_selected"]:
                st.warning(f"The mapping looks REVERSED: {chk['swapped']} of {chk['rows']} rows fit when the "
                           f"columns are swapped, but only {chk['as_selected']} as selected. The first mapping column "
                           f"must hold values as they appear in the OLD file, the second as they appear in the NEW file. "
                           f"Swap the two dropdowns above.")
            elif chk["as_selected"] == 0:
                st.warning("None of the mapping rows match values in either file - check the selected columns and spelling.")
            else:
                st.success(f"Mapping direction OK: {chk['as_selected']} of {chk['rows']} rows connect old and new values.")
        except (DataLoadError, ValueError) as e:
            st.error(str(e))
    o1, o2 = st.columns(2)
    overwrite = o1.checkbox("Overwrite existing values in the new file", value=False,
                            help="Default OFF: populated target cells are preserved; only empty ones are filled.")
    ic = o2.checkbox("Ignore letter case when matching", value=False, key="m2_ic")
    force = advanced_options()
    problems = validate_selection(old, new, key_old, key_new, retrievals)
    for p_ in problems:
        st.error(p_)
    if st.button("Start VLOOKUP engine", type="primary", disabled=bool(problems), key="m2_go"):
        tracker = perf_ui(old.n_rows, old.n_cols)
        res = run_model2(old, new, new_bytes, key_old, key_new, retrievals, tempfile.mkdtemp(), mapping_df, map_cols,
                         overwrite, ic, tracker, force_streaming=force)
        store("m2", res, [old.name, new.name])
    if "m2" in st.session_state.get("results", {}):
        show_result(st.session_state["results"]["m2"], "m2")


def page_model3():
    st.header("Model 3 - Comparison")
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Old file")
        old, _ = file_input("Old data", "m3_old")
    with c2:
        st.subheader("New file")
        new, _ = file_input("New ERP data", "m3_new")
    mfile = st.file_uploader("Comparison mapping file (optional: first column = old column name, second = new column name)",
                             type=["xlsx", "csv"], key="m3_map")
    if not (old and new):
        st.info("Upload both files to continue.")
        return
    a, b = st.columns(2)
    p_old = a.selectbox("Old primary matching column", list(old.df.columns), key="m3_po")
    p_new = b.selectbox("New primary matching column", list(new.df.columns), key="m3_pn")
    base = None
    if mfile is not None:
        try:
            md = mfile.getvalue()
            base = mapping_from_file(cached_table(md, mfile.name, cached_sheets(md, mfile.name)[0], 1).df, None, None)
        except (DataLoadError, ValueError) as e:
            st.error(str(e))
    if base is None:
        lower = {c.lower().replace(" ", "").replace("_", ""): c for c in new.df.columns}
        base = pd.DataFrame([(c, lower[c.lower().replace(" ", "").replace("_", "")]) for c in old.df.columns
                             if c.lower().replace(" ", "").replace("_", "") in lower], columns=["Old Column", "New Column"])
        st.caption("No mapping file: auto-suggested by column name. Edit freely.")
    st.write("**Columns to compare**")
    edited = st.data_editor(
        base, num_rows="dynamic", use_container_width=True, key=f"m3_editor_{len(base)}",
        column_config={"Old Column": st.column_config.SelectboxColumn(options=list(old.df.columns)),
                       "New Column": st.column_config.SelectboxColumn(options=list(new.df.columns))})
    mapping = [(r["Old Column"], r["New Column"]) for _, r in edited.iterrows() if r["Old Column"] and r["New Column"]]
    o1, o2 = st.columns(2)
    ic = o1.checkbox("Ignore letter case", value=False, key="m3_ic")
    trim = o2.checkbox("Ignore leading/trailing spaces", value=True, key="m3_tr")
    errs, warns = validate_comparison(old, new, p_old, p_new, mapping)
    for e in errs:
        st.error(e)
    for w in warns:
        st.warning(w)
    if st.button("Start comparison", type="primary", disabled=bool(errs), key="m3_go"):
        tracker = perf_ui(old.n_rows + new.n_rows, max(old.n_cols, new.n_cols))
        res = run_model3(old, new, p_old, p_new, mapping, tempfile.mkdtemp(), ic, trim, tracker)
        store("m3", res, [old.name, new.name])
    if "m3" in st.session_state.get("results", {}):
        show_result(st.session_state["results"]["m3"], "m3")


def page_reports():
    st.header("Reports")
    results = st.session_state.get("results", {})
    if not results:
        st.info("No migrations have been run in this session yet.")
        return
    for k, res in results.items():
        with st.expander(f"{res.model} - {'verified' if res.verified else 'NOT verified'}", expanded=True):
            show_result(res, f"rep_{k}")


def page_history():
    st.header("Migration History")
    if os.path.exists(HISTORY_FILE):
        hist = json.load(open(HISTORY_FILE))
        st.dataframe(pd.DataFrame(hist[::-1]).astype(str), use_container_width=True)
    else:
        st.info("No history yet.")


PAGES = {"Main Dashboard": page_dashboard, "Model 1 - General Migration": page_model1,
         "Model 2 - VLOOKUP Migration": page_model2, "Model 3 - Comparison": page_model3,
         "Reports": page_reports, "Migration History": page_history}
choice = st.sidebar.radio("Navigate", list(PAGES))
PAGES[choice]()
