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
                                  peek, read_raw, safe_filename)
from erp_migration.model1 import parse_static, run_model1, validate_mapping
from erp_migration.model2 import check_mapping_direction, run_model2, validate_selection
from erp_migration.model3 import run_model3, validate_comparison
from erp_migration.perf import PerfTracker, available_memory_mb, choose_strategy

HISTORY_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "migration_history.json")
PREVIEW_ROWS = 25
MAX_HISTORY = 20          # only the latest runs are kept in migration_history.json

st.set_page_config(page_title="ERP Migration Assistant", layout="wide")

APP_VERSION = "1.2"
ACCENT = {"m1": "#1F5C4A", "m2": "#2D5F8B", "m3": "#8A5A12", "home": "#1F5C4A"}

CSS = """<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600&family=Newsreader:opsz,wght@6..72,500;6..72,600&display=swap');
html, body, .stApp, [data-testid="stSidebar"], button, input, textarea { font-family: 'IBM Plex Sans', 'Segoe UI', sans-serif; }
h1, h2, h3, .page-title, .brand-name, .model-card h3 { font-family: 'Newsreader', Georgia, serif !important; letter-spacing: -0.01em; }
h2, h3 { font-weight: 600 !important; color: #17211D; }
.block-container { padding-top: 2.2rem; max-width: 1280px; }
header[data-testid="stHeader"] { background: transparent; }
section[data-testid="stSidebar"] { background: #123B31; }
section[data-testid="stSidebar"] * { color: #E6EFEA; }
section[data-testid="stSidebar"] hr { border-color: #2E5A4E; }
section[data-testid="stSidebar"] div[role="radiogroup"] label { padding: .45rem .6rem; border-radius: 6px; width: 100%; }
section[data-testid="stSidebar"] div[role="radiogroup"] label:hover { background: rgba(255,255,255,.09); }
.brand-name { font-size: 1.5rem; line-height: 1.15; color: #FFFFFF !important; font-weight: 600; margin: .2rem 0 .15rem; }
.brand-sub { font-size: .82rem; color: #A9C4B9 !important; margin-bottom: .6rem; }
.side-foot { font-size: .75rem; color: #86A89B !important; margin-top: 1.2rem; }
.page-head { border-left: 5px solid var(--accent); padding: .1rem 0 .1rem 1rem; margin-bottom: 1.1rem; }
.page-title { font-size: 2.1rem; font-weight: 600; color: #17211D; margin: 0; line-height: 1.15; }
.page-blurb { color: #4A5A53; margin: .3rem 0 0; max-width: 72ch; }
.step { display: flex; align-items: center; gap: .6rem; margin: 1.5rem 0 .35rem; font-weight: 600; font-size: 1.08rem; color: #17211D; }
.step .n { display: inline-flex; align-items: center; justify-content: center; width: 1.65rem; height: 1.65rem; border-radius: 50%; background: var(--accent); color: #FFFFFF; font-size: .85rem; }
.step .hint { font-weight: 400; font-size: .88rem; color: #5B6B64; }
.model-card { background: #FFFFFF; border: 1px solid #D5DED9; border-left: 5px solid var(--c); border-radius: 6px; padding: 1rem 1.15rem 1.05rem; height: 100%; }
.model-card h3 { margin: 0 0 .35rem; font-size: 1.3rem; }
.model-card p { margin: .3rem 0; font-size: .92rem; color: #33433C; }
.model-card .k { font-weight: 600; color: #17211D; }
.flow { display: flex; gap: .5rem; flex-wrap: wrap; margin: .5rem 0 1.2rem; }
.flow span { background: #E4ECE8; border-radius: 999px; padding: .3rem .85rem; font-size: .88rem; color: #1E2D27; }
.flow b { color: #1F5C4A; margin-right: .3rem; }
.promise { background: #FFFFFF; border: 1px solid #D5DED9; border-radius: 6px; padding: .8rem 1.1rem; margin-top: 1rem; font-size: .92rem; color: #33433C; }
[data-testid="stMetric"] { background: #FFFFFF; border: 1px solid #D5DED9; border-radius: 6px; padding: .6rem .85rem; }
[data-testid="stMetricLabel"] p { font-size: .8rem; color: #4A5A53; }
[data-testid="stMetricValue"] { font-size: 1.5rem; font-weight: 600; }
.stButton > button, .stDownloadButton > button { border-radius: 6px; font-weight: 600; }
[data-testid="stExpander"] { border: 1px solid #D5DED9; border-radius: 6px; background: #FFFFFF; }
[data-testid="stFileUploader"] section { background: #FFFFFF; border: 1px dashed #9DB5AA; border-radius: 6px; }
[data-testid="stDataFrame"] { border: 1px solid #D5DED9; border-radius: 6px; }
[data-testid="stAlert"] { border-radius: 6px; }
.stDownloadButton > button { background: #1F5C4A; border: 0; }
.stDownloadButton > button p { color: #FFFFFF; }
.stDownloadButton > button:hover { filter: brightness(1.15); }
[class*="st-key-dlbtn-master"] button { background: #1F5C4A !important; }
[class*="st-key-dlbtn-old"] button { background: #8A5A12 !important; }
[class*="st-key-dlbtn-new"] button { background: #2D5F8B !important; }
[class*="st-key-dlbtn-err"] button { background: #A63D40 !important; }
[class*="st-key-dlbtn"] button:disabled { background: #C9D3CE !important; }
[class*="st-key-dlbtn"] button:disabled p { color: #6F7F77 !important; }
[class*="st-key-dlbtn"] button:disabled:hover { filter: none; }
.dl-legend { font-size: .82rem; color: #4A5A53; margin: .2rem 0 .6rem; }
.dl-legend i { display: inline-block; width: .7rem; height: .7rem; border-radius: 2px; margin: 0 .3rem 0 .8rem; vertical-align: -1px; }
</style>"""
st.markdown(CSS, unsafe_allow_html=True)


def page_header(title: str, blurb: str, key: str):
    st.markdown(f"<style>:root {{ --accent: {ACCENT[key]}; }}</style>"
                f'<div class="page-head"><p class="page-title">{title}</p><p class="page-blurb">{blurb}</p></div>',
                unsafe_allow_html=True)


def step(n: int, text: str, hint: str = ""):
    h = f' <span class="hint">{hint}</span>' if hint else ""
    st.markdown(f'<div class="step"><span class="n">{n}</span><span>{text}{h}</span></div>', unsafe_allow_html=True)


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


def _role(label: str) -> str:
    """Colour role of a download button: errors red, old amber, new blue, everything else green."""
    low = label.lower()
    if "error" in low:
        return "err"
    if "master" in low:
        return "master"
    if low.startswith("old"):
        return "old"
    if low.startswith("new"):
        return "new"
    return "master"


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
    st.subheader("Downloads")
    n_ok = sum(1 for _, ok, _ in res.checks if ok)
    if res.verified:
        st.success(f"Verified: all {len(res.checks)} checks passed. Details are below the download buttons.")
    else:
        st.error(f"Downloads are disabled: {len(res.checks) - n_ok} of {len(res.checks)} verification checks failed. "
                 "Nothing was silently dropped - see the verification details below the download buttons.")
    st.caption("Each file has a default name. Type a different name if you want - the extension is added for you.")
    cols = st.columns(len(res.files))
    chosen = {}
    for col, (label, path) in zip(cols, res.files.items()):
        stem, ext = os.path.splitext(os.path.basename(path))
        with col:
            typed = st.text_input(f"{label} - file name", value=stem, key=f"fn_{key}_{id(res)}_{label}")
            chosen[label] = safe_filename(typed, stem) + ext
            if chosen[label] != typed + ext:
                st.caption(f"Will be saved as: {chosen[label]}")
    clash = len({n.lower() for n in chosen.values()}) < len(chosen)
    if clash:
        st.error("The files need different names. Change one of them to enable the downloads.")
    for col, (label, path) in zip(cols, res.files.items()):
        with col, open(path, "rb") as fh:
            st.download_button(f"Download {chosen[label]}", fh.read(), file_name=chosen[label],
                               disabled=(not res.verified) or clash,
                               key=f"dlbtn-{_role(label)}-{key}-{id(res)}-{label.replace(' ', '')}",
                               use_container_width=True)
    n_ok = sum(1 for _, ok, _ in res.checks if ok)
    with st.expander(f"Verification details ({n_ok} of {len(res.checks)} checks passed)", expanded=not res.verified):
        for desc, ok, detail in res.checks:
            (st.success if ok else st.error)(f"{'PASS' if ok else 'FAIL'} - {desc}  ({detail})")
    for name, df in res.preview.items():
        with st.expander(name):
            st.dataframe(df.astype(str), use_container_width=True)


def read_history() -> list:
    """Saved run log; an unreadable or damaged file is treated as empty instead of crashing the app."""
    if not os.path.exists(HISTORY_FILE):
        return []
    try:
        with open(HISTORY_FILE, encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, list) else []
    except (OSError, ValueError):
        return []


def store(model_key: str, res: Result, inputs: list):
    st.session_state.setdefault("results", {})[model_key] = res
    entry = {"time": datetime.now().isoformat(timespec="seconds"), "model": res.model, "inputs": inputs,
             "verified": res.verified, "stats": {k: v for k, v in res.stats.items() if not isinstance(v, dict)},
             "seconds": res.metrics.get("Processing Time (s)"), "files": [os.path.basename(p) for p in res.files.values()]}
    try:
        hist = read_history()
        hist.append(entry)
        hist = hist[-MAX_HISTORY:]                       # drop the oldest runs
        with open(HISTORY_FILE, "w", encoding="utf-8") as fh:
            json.dump(hist, fh, indent=1, default=str)
    except OSError:
        pass


def mapping_from_file(mp: pd.DataFrame, cols_old, cols_new) -> pd.DataFrame:
    return pd.DataFrame({"Old Column": mp.iloc[:, 0].astype(str), "New Column": mp.iloc[:, 1].astype(str)})


def advanced_options():
    with st.expander("Advanced"):
        return st.checkbox("Force streaming (write-only) output - fastest, plain styling", value=False)


# ----------------------------------------------------------------------------- pages
def _model_card(color: str, name: str, what: str, give: str, get: str) -> str:
    return (f'<div class="model-card" style="--c:{color}"><h3>{name}</h3><p>{what}</p>'
            f'<p><span class="k">You provide:</span> {give}</p><p><span class="k">You get:</span> {get}</p></div>')


def page_dashboard():
    page_header("ERP Migration Assistant",
                "Move supplier, employee and transaction data from your old ERP into ERPNext, and prove it arrived correctly. "
                "Pick a model in the sidebar to begin.", "home")
    c1, c2, c3 = st.columns(3)
    c1.markdown(_model_card(ACCENT["m1"], "General Migration",
                            "Copy old columns into the ERPNext template, or fill a column with one fixed value.",
                            "old data, ERPNext template, optional mapping file.",
                            "the filled template and an error report."), unsafe_allow_html=True)
    c2.markdown(_model_card(ACCENT["m2"], "VLOOKUP Migration",
                            "Fill empty cells in the new ERP file with values looked up from the old file.",
                            "old file, new ERP file, optional name-mapping file.",
                            "the updated ERP file and an error report."), unsafe_allow_html=True)
    c3.markdown(_model_card(ACCENT["m3"], "Comparison",
                            "Check old data against new data, record by record.",
                            "old file, new file, the columns to compare.",
                            "an old-side and a new-side mismatch file, each with the reason."), unsafe_allow_html=True)
    st.markdown('<div class="flow"><span><b>1</b>Upload files</span><span><b>2</b>Choose columns</span>'
                '<span><b>3</b>Run</span><span><b>4</b>Verify counts</span><span><b>5</b>Download</span></div>',
                unsafe_allow_html=True)
    st.markdown('<div class="promise">Nothing is dropped silently: every record ends up in the output or in an error report, '
                'and downloads unlock only after the saved files are re-read and the counts match. '
                'Row, column and cell limits come only from the Excel format (1,048,576 rows) and your computer\'s memory.</div>',
                unsafe_allow_html=True)
    avail = available_memory_mb()
    st.caption((f"Available memory: {avail:,.0f} MB. " if avail else "") +
               "For very large uploads, raise server.maxUploadSize in .streamlit/config.toml (set to 5000 MB).")


def page_model1():
    page_header("General Migration", "Copy old columns into the ERPNext template. Every source record is kept, in its original order.", "m1")
    c1, c2 = st.columns(2)
    with c1:
        step(1, "Old data file")
        src, _ = file_input("Old ERP data", "m1_src")
    with c2:
        step(2, "ERPNext template")
        tpl, tpl_bytes = file_input("New ERPNext template", "m1_tpl")
    step(3, "Column mapping", "which old column fills which template column")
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
    step(4, "Run, verify and download")
    force = advanced_options()
    if st.button("Start migration", type="primary", key="m1_go"):
        tracker = perf_ui(src.n_rows, src.n_cols)
        res = run_model1(src, tpl, tpl_bytes, mapping, tempfile.mkdtemp(), tracker, force_streaming=force)
        store("m1", res, [src.name, tpl.name])
    if "m1" in st.session_state.get("results", {}):
        show_result(st.session_state["results"]["m1"], "m1")


def page_model2():
    page_header("VLOOKUP Migration", "Every row of the new ERP file looks up its value in the old file. A supplier on 30 rows gets the same code on all 30.", "m2")
    step(1, "Files", "the old file holds the values, the new ERP file receives them")
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Old file** (source of values)")
        old, _ = file_input("Old ERP data", "m2_old")
    with c2:
        st.markdown("**New ERP file** (to be filled)")
        new, new_bytes = file_input("New ERP file", "m2_new")
    mfile = st.file_uploader("Value-mapping file (optional, secondary matching: old value -> new value)",
                             type=["xlsx", "csv"], key="m2_map")
    if not (old and new):
        st.info("Upload both files to continue.")
        return
    step(2, "Matching", "the column that identifies the same record in both files")
    a, b = st.columns(2)
    key_old = a.selectbox("Old matching column", list(old.df.columns), key="m2_ko")
    key_new = b.selectbox("New matching column", list(new.df.columns), key="m2_kn")
    step(3, "Values to copy", "old column on the left, new target column on the right")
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
    step(4, "Options, run and download")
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
    page_header("Comparison", "Check old data against new data. Two mismatch files list every difference with its reason.", "m3")
    step(1, "Files")
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Old file**")
        old, _ = file_input("Old data", "m3_old")
    with c2:
        st.markdown("**New file**")
        new, _ = file_input("New ERP data", "m3_new")
    mfile = st.file_uploader("Comparison mapping file (optional: first column = old column name, second = new column name)",
                             type=["xlsx", "csv"], key="m3_map")
    if not (old and new):
        st.info("Upload both files to continue.")
        return
    step(2, "Primary ID and columns to compare", "the ID finds the same record on both sides")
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
    step(3, "Run, verify and download")
    if st.button("Start comparison", type="primary", disabled=bool(errs), key="m3_go"):
        tracker = perf_ui(old.n_rows + new.n_rows, max(old.n_cols, new.n_cols))
        res = run_model3(old, new, p_old, p_new, mapping, tempfile.mkdtemp(), ic, trim, tracker)
        store("m3", res, [old.name, new.name])
    if "m3" in st.session_state.get("results", {}):
        show_result(st.session_state["results"]["m3"], "m3")


def page_reports():
    page_header("Reports", "Results of the runs made in this session, with their verification checks and downloads.", "home")
    results = st.session_state.get("results", {})
    if not results:
        st.info("No migrations have been run in this session yet.")
        return
    for k, res in results.items():
        with st.expander(f"{res.model} - {'verified' if res.verified else 'NOT verified'}", expanded=True):
            show_result(res, f"rep_{k}")


def page_history():
    page_header("Migration History", "The latest 20 runs on this computer, newest first.", "home")
    hist = read_history()
    if hist:
        st.caption(f"Showing the latest {len(hist)} run(s). Only the last {MAX_HISTORY} are kept.")
        st.dataframe(pd.DataFrame(hist[::-1]).astype(str), use_container_width=True)
    else:
        st.info("No history yet.")


PAGES = {"Main Dashboard": page_dashboard, "Model 1 - General Migration": page_model1,
         "Model 2 - VLOOKUP Migration": page_model2, "Model 3 - Comparison": page_model3,
         "Reports": page_reports, "Migration History": page_history}
st.sidebar.markdown('<div class="brand-name">ERP Migration<br>Assistant</div>'
                    '<div class="brand-sub">Move data to ERPNext and prove it arrived intact.</div>', unsafe_allow_html=True)
choice = st.sidebar.radio("Navigate", list(PAGES), label_visibility="collapsed")
st.sidebar.markdown(f'<div class="side-foot">Version {APP_VERSION}</div>', unsafe_allow_html=True)
PAGES[choice]()