"""
SE Intel Dashboard — Python / Streamlit (optimised)
pip install streamlit pandas openpyxl xlrd pyarrow plotly pycountry
python -m streamlit run se_intel_app.py
"""

import io
import re
import hashlib
import numpy as np
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots

st.set_page_config(
    page_title="SE Intel Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────────────────────────────────────
# ACCESS CONTROL
# ─────────────────────────────────────────────────────────────────────────────
def _hash(s: str) -> str:
    return hashlib.sha256(s.encode()).hexdigest()

def _check_launch_key() -> bool:
    try:
        stored = st.secrets["auth"]["launch_key"]
        return bool(stored)
    except Exception:
        st.error("⛔ Launch key not found. Please create `.streamlit/secrets.toml`.")
        st.code("""[auth]\nlaunch_key = "YOUR_KEY"\nadmin_key = "YOUR_ADMIN_KEY"\n\n[users]\nusername = "sha256_hash"
""", language="toml")
        st.stop()

def _login_screen():
    st.markdown("""
    <div style='max-width:400px;margin:80px auto 0;padding:2rem 2.5rem;
    background:white;border-radius:12px;box-shadow:0 4px 24px rgba(31,56,100,.12);'>
    <h2 style='color:#1F3864;margin-bottom:1.5rem;text-align:center;font-size:1.4rem'>
    🔐 SE Intel Dashboard</h2>
    </div>
    """, unsafe_allow_html=True)

    tab_user, tab_admin = st.tabs(["👤 User Login", "🔑 Admin"])

    with tab_user:
        with st.form("login_form"):
            username  = st.text_input("Username", placeholder="Enter your username")
            password  = st.text_input("Password", type="password", placeholder="Enter your password")
            login_btn = st.form_submit_button("Login", use_container_width=True, type="primary")
        if login_btn:
            try:
                users = dict(st.secrets["users"])
            except Exception:
                users = {}
            if username in users and users[username] == _hash(password):
                st.session_state["authenticated"] = True
                st.session_state["username"] = username
                st.rerun()
            else:
                st.error("❌ Invalid username or password.")

    with tab_admin:
        with st.form("admin_form"):
            admin_input = st.text_input("Admin Key", type="password", placeholder="Enter admin key")
            admin_btn   = st.form_submit_button("Enter", use_container_width=True, type="primary")
        if admin_btn:
            try:
                admin_key_stored = st.secrets["auth"].get("admin_key", "")
                if admin_key_stored and admin_input == admin_key_stored:
                    st.session_state["authenticated"] = True
                    st.session_state["username"] = "Admin"
                    st.rerun()
                else:
                    st.error("❌ Invalid admin key.")
            except Exception:
                st.error("❌ Admin key not configured.")

def _check_auth():
    _check_launch_key()
    if not st.session_state.get("authenticated", False):
        _login_screen()
        st.stop()

_check_auth()

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:wght@300;400;600;700&display=swap');
html, body, [class*="css"] { font-family: 'IBM Plex Sans', sans-serif; }
section[data-testid="stSidebar"] { background: #1F3864; }
section[data-testid="stSidebar"] * { color: #e8edf5 !important; }
section[data-testid="stSidebar"] div[data-baseweb="select"] > div { background-color: #e8edf5 !important; border: none; }
section[data-testid="stSidebar"] div[data-baseweb="select"] * { color: #1F3864 !important; font-weight: 600; }
section[data-testid="stSidebar"] .stMultiSelect [data-baseweb="tag"] { background-color: #2E75B6 !important; }
section[data-testid="stSidebar"] label { font-weight:600; font-size:.78rem; letter-spacing:.05em; }
section[data-testid="stSidebar"] h3 {
    color:#BDD7EE !important; font-size:.7rem; font-weight:700;
    letter-spacing:.12em; text-transform:uppercase; margin-top:1.2rem;
    border-bottom:1px solid rgba(255,255,255,.15); padding-bottom:.3rem;
}
.main { background:#F5F7FB; }
h1 { color:#1F3864; font-size:1.5rem; font-weight:700; }
thead tr th { background-color:#1F3864 !important; color:white !important; font-size:.78rem; font-family:'IBM Plex Mono',monospace; }
tbody tr:nth-child(odd)  td { background-color:#F2F2F2; }
tbody tr:nth-child(even) td { background-color:#FFFFFF; }
td { font-size:.80rem; }
.section-title {
    background:#1F3864; color:white; font-weight:700;
    padding:.35rem .8rem; border-radius:4px 4px 0 0;
    font-size:.82rem; letter-spacing:.04em; margin-bottom:0;
}
div[data-testid="metric-container"] {
    background:white; border:1px solid #D6E4F0; border-radius:8px;
    padding:.6rem .9rem; box-shadow:0 1px 4px rgba(31,56,100,.08);
}
div[data-testid="metric-container"] label { color:#2E75B6 !important; font-size:.72rem !important; font-weight:700; }
div[data-testid="stFileUploader"] { border:2px dashed #2E75B6; border-radius:8px; padding:1rem; }
.source-badge { display:inline-block; padding:.25rem .75rem; border-radius:4px; font-size:.75rem; font-weight:700; }
.source-order { background:#1F3864; color:#fff; }
.source-sales { background:#9DC3E6; color:#1F3864; }
.stProgress > div > div { background-color: #2E75B6; }
/* Tabs: wrap onto extra rows instead of scrolling sideways when they exceed the page width */
.stTabs [data-baseweb="tab-list"] { flex-wrap: wrap; row-gap: .25rem; overflow-x: visible; }
.stTabs [data-baseweb="tab-highlight"] { display: none; }
.stTabs [data-baseweb="tab-list"] button[role="tab"] { border-bottom: 3px solid transparent; }
.stTabs [data-baseweb="tab-list"] button[role="tab"][aria-selected="true"] { border-bottom-color: #1F3864; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────────────────────────────────────
SERIES_COL    = "Product Name Series"
SUBSERIES_COL = "Product Name Sub-Series"

TARGET_HEADERS = [
    "Year-Month", "Year", "Month", "Quarter", "Half",
    "Strategic Product Family", SERIES_COL, SUBSERIES_COL, "Commercial Reference", "Comm Ref Code",
    "Family", "PLC", "Product Line Label", "Country", "Cluster",
    "Zone", "Area", "Operations", "Market Segment", "Quantity", "Value (EUR)"
]
SOURCE_MAP = {
    "Year-Month":               "year month",
    "Strategic Product Family": "strategic product family",
    "Commercial Reference":     "commercial reference",
    "Comm Ref Code":            "commercial reference code",
    "Family":                   "family",
    "PLC":                      "product line code",
    "Product Line Label":       "product line label",
    "Country":                  "country (country perf.)",
    "Cluster":                  "cluster (country perf.)",
    "Zone":                     "zone (country perf.)",
    "Area":                     "area (country perf.)",
    "Operations":               "operations (country perf.)",
    "Market Segment":           "market segment",
    "Quantity":                 "medium quantity",
    "Value (EUR)":              "medium value",
}
DERIVED   = {"Year", "Month", "Quarter", "Half", SERIES_COL, SUBSERIES_COL}

# Product Name Series rules, applied to Comm Ref Code (first match wins).
# group(1) = series, group(1)+group(2) = sub-series (e.g. LXM18PDU04M2X → LXM18** / LXM18P**).
SERIES_OTHERS = ("EMSLTBDRIVE", "PREPAYMENT", "UNASSIGNED", "TEXTO", "EAV", "SER", "TME", "VP")
SERIES_RULES = [
    re.compile(r"^(ATVM)(GI|GR|INV|RC|IS)?"),                       # Altivar Multidrives
    re.compile(r"^(HMIET|HMIFT|HMIGXU|HMIGXO|PFXET)(\d)?"),         # HMI panels by generation
    re.compile(r"^(HMIPS)(OS|PS)?"),                                # Panel PC
    re.compile(r"^(HMIEP|HMIY|PFXGP|PFXES|PFXPU|TMAR|XALB|XALJ|ZBY|ZBE|ZBV|ZBPA|HUA|RXZ|RGZE|KD|XVGZ|XVMZ)()"),
    re.compile(r"^([A-Z]+\d{1,4})([A-Z])?"),                        # generic: letters+digits, then variant letter
]
STR_COLS  = [
    "Zone", "Country", "Cluster", "Area", "Operations",
    "PLC", "Strategic Product Family", "Family",
    "Comm Ref Code", "Commercial Reference", "Market Segment",
    "Year", "Month", "Quarter", "Half",
]

# Unified palette (navy / light blue / orange family, matching the Target tab).
# Blue vs orange + light vs dark keeps colours distinguishable for red-green colour weakness.
CHART_COLORS = [
    "#1F3864","#D55E00","#9DC3E6","#7F7F7F","#F4B183",
    "#2E75B6","#843C0C","#000000","#BFBFBF","#5B9BD5",
]

# Ranking tables are computed once up to TABLE_CAP rows; each tab then shows the user-selected Top N
TABLE_CAP    = 500
TOPN_OPTIONS = [5, 10, 15, 20, 30, 50, 100, "All"]

# ─────────────────────────────────────────────────────────────────────────────
# ENGINE 1 — LOAD & ALIGN
# ─────────────────────────────────────────────────────────────────────────────
def _clean_col(c: str) -> str:
    """Strip, lowercase, remove non-breaking spaces from column names."""
    return c.strip().lower().replace("\xa0", " ").replace("  ", " ")

def _series_of(code: str) -> tuple[str, str]:
    code = str(code).strip().upper()
    if not code: return "", ""
    if code.startswith(SERIES_OTHERS): return "Others", ""
    for rx in SERIES_RULES:
        m = rx.match(code)
        if m: return m.group(1), (m.group(1) + m.group(2)) if m.group(2) else ""
    return "Others", ""

def add_series_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Derive Product Name Series / Sub-Series from Comm Ref Code (mapped once per unique code)."""
    codes = pd.Index(df["Comm Ref Code"].unique())
    pairs = [_series_of(c) for c in codes]
    main = pd.Series([p[0] for p in pairs], index=codes)
    sub  = pd.Series([p[1] for p in pairs], index=codes)
    # A sub-series is only meaningful when its series has at least two of them
    n_sub = sub[sub != ""].groupby(main[sub != ""]).nunique()
    sub[main.map(n_sub).fillna(0) < 2] = ""
    main_lbl = main.where(main.isin(["", "Others"]), main + "**")
    sub_lbl  = sub.where(sub == "", sub + "**")
    df[SERIES_COL]    = df["Comm Ref Code"].map(main_lbl).fillna("")
    df[SUBSERIES_COL] = df["Comm Ref Code"].map(sub_lbl).fillna("")
    return df

def load_and_align(file_bytes: bytes, file_name: str) -> pd.DataFrame:
    """No @st.cache_data — caller stores in session_state once, avoids double-copy."""
    import gc
    buf = io.BytesIO(file_bytes)
    if file_name.lower().endswith(".csv"):
        src = pd.read_csv(buf, dtype=str)
    else:
        src = pd.read_excel(buf, sheet_name=0, dtype=str)
    src.columns = [_clean_col(c) for c in src.columns]
    needed_cols = {_clean_col(v) for v in SOURCE_MAP.values() if v}
    drop_cols   = [c for c in src.columns if c not in needed_cols]
    if drop_cols:
        src.drop(columns=drop_cols, inplace=True)
    out = {}
    for tgt in TARGET_HEADERS:
        if tgt in DERIVED:
            out[tgt] = ""
            continue
        src_col = _clean_col(SOURCE_MAP.get(tgt, tgt.lower()))
        out[tgt] = src[src_col].values if src_col in src.columns else ""
    df = pd.DataFrame(out)
    del src; gc.collect()
    ym     = df["Year-Month"].astype(str).str.strip()
    mask   = ym.str.len() >= 6
    mo_int = pd.to_numeric(ym.str[4:6], errors="coerce").fillna(0).astype(int)
    df["Year"]    = ym.str[:4].where(mask, "")
    df["Month"]   = mo_int.astype(str).where(mask, "")
    df["Quarter"] = ((mo_int - 1) // 3 + 1).astype(str).where(mask, "")
    df["Half"]    = mo_int.apply(lambda m: "1" if 1 <= m <= 6 else ("2" if m > 6 else "")).where(mask, "")
    df["Value (EUR)"] = pd.to_numeric(df["Value (EUR)"], errors="coerce").fillna(0.0)
    df["Quantity"]    = pd.to_numeric(df["Quantity"],    errors="coerce").fillna(0.0)
    for c in STR_COLS:
        if c in df.columns:
            df[c] = df[c].fillna("").astype(str).str.strip()
    add_series_columns(df)
    gc.collect()
    return df

def detect_source(file_name: str):
    """Return 'Order' / 'Sales' from the file name, or None if it can't be told apart."""
    n = file_name.lower()
    is_order = "order" in n or "訂單" in n
    is_sales = "sales" in n or "銷售" in n
    if is_order == is_sales:
        return None
    return "Order" if is_order else "Sales"

def _source_info(df: pd.DataFrame, name: str) -> dict:
    ym = df["Year-Month"].astype(str)
    ym = ym[ym.str.len() == 6]
    period = f"{ym.min()[:4]}/{ym.min()[4:]} – {ym.max()[:4]}/{ym.max()[4:]}" if not ym.empty else "no Year-Month"
    return {"name": name, "rows": len(df), "period": period}

def load_file_with_progress(uploaded_file):
    import gc, time
    bar_area = st.empty(); info_area = st.empty()
    with bar_area.container():
        bar = st.progress(0, text="📂 Reading file…")
    raw_bytes = uploaded_file.read()
    bar.progress(25, text="📂 File received, parsing columns…")
    info_area.caption(f"Processing **{uploaded_file.name}** ({len(raw_bytes)/1024/1024:.1f} MB)…")
    df = load_and_align(raw_bytes, uploaded_file.name)
    del raw_bytes; gc.collect()
    bar.progress(95, text="✅ Finalising…")
    bar.progress(100, text=f"✅ Done — {len(df):,} rows loaded")
    time.sleep(0.4)
    bar_area.empty(); info_area.empty()
    return df

# ─────────────────────────────────────────────────────────────────────────────
# ENGINE 2 — FILTER
# ─────────────────────────────────────────────────────────────────────────────
_FILTER_MEMO: dict = {}   # re-created on every script run, so it only lives for one rerun

def apply_filters(df: pd.DataFrame, fmap: dict) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()
    # Reuse results for the loaded source DataFrames (many sections filter them identically in one run)
    memo_ok = any(df is st.session_state.get(k) for k in ("order_df", "sales_df"))
    if memo_ok:
        memo_key = (id(df), tuple(sorted((k, tuple(sorted(map(str, v)))) for k, v in fmap.items() if v)))
        hit = _FILTER_MEMO.get(memo_key)
        if hit is not None:
            return hit
    mask = None
    for col, sel in fmap.items():
        if not sel or col not in df.columns:
            continue
        sel_set = {str(s) for s in sel}
        col_data = df[col]
        if col == SERIES_COL and SUBSERIES_COL in df.columns:
            # Series filter accepts both series (LXM18**) and sub-series (LXM18P**) values
            col_mask = col_data.isin(sel_set) | df[SUBSERIES_COL].isin(sel_set)
        else:
            col_mask = col_data.astype(str).isin(sel_set) if hasattr(col_data, "cat") else col_data.isin(sel_set)
        mask = col_mask if mask is None else (mask & col_mask)
    res = df if mask is None else df.loc[mask]
    if memo_ok:
        _FILTER_MEMO[memo_key] = res
    return res

# ─────────────────────────────────────────────────────────────────────────────
# ENGINE 3 — TABLE COMPUTATION (cached per filter state)
# ─────────────────────────────────────────────────────────────────────────────
def fmt_pct(v) -> str:
    if v is None: return "—"
    try:    return f"{float(v):+.1%}"
    except: return "—"

def fmt_val(v: float) -> str:
    if abs(v) >= 1_000_000: return f"{v/1_000_000:,.2f}M"
    if abs(v) >= 1_000:     return f"{v/1_000:,.1f}K"
    return f"{v:,.0f}"

MIN_BASE = 1.0   # |prior value| below 1 EUR (e.g. +x/-x rounding residue) = no meaningful base for growth %

def growth(curr, prev):
    if prev is None or pd.isna(prev) or abs(prev) < MIN_BASE: return None
    return (curr - prev) / abs(prev)

def compute_tables(
    df_c: pd.DataFrame, df_py: pd.DataFrame,
    df_pq: pd.DataFrame, df_pm: pd.DataFrame,
    df_cq: pd.DataFrame, df_cm: pd.DataFrame,
    geo_all: bool, flag_yoy: bool, flag_qoq: bool, flag_mom: bool,
):
    """Compute ranking tables directly from DataFrames — no parquet serialisation."""

    g_total = df_c["Value (EUR)"].sum() if not df_c.empty else 0.0
    if g_total == 0:
        return None, 0.0

    def safe_agg(df: pd.DataFrame, col: str) -> pd.DataFrame:
        if df.empty or col not in df.columns:
            return pd.DataFrame(columns=["Value (EUR)", "Quantity"])
        return df.groupby(col)[["Value (EUR)", "Quantity"]].sum()

    def safe_composite(df: pd.DataFrame) -> pd.DataFrame:
        if df.empty or "Commercial Reference" not in df.columns or "Country" not in df.columns:
            return pd.DataFrame(columns=["Value (EUR)", "Quantity"])
        ck = (df["Commercial Reference"] + "|" + df["Country"]).rename("_ck")
        return df.groupby(ck)[["Value (EUR)", "Quantity"]].sum()

    def build(group_col, parent_col=None, country_col=None, top_n=20, composite=False):
        if composite and not geo_all:
            curr_df = safe_composite(df_c)
            py_df   = safe_composite(df_py)
            cq_df   = safe_composite(df_cq)
            pq_df   = safe_composite(df_pq)
            cm_df   = safe_composite(df_cm)
            pm_df   = safe_composite(df_pm)
            if not df_c.empty and "Commercial Reference" in df_c.columns:
                ck = (df_c["Commercial Reference"] + "|" + df_c["Country"]).rename("_ck")
                par_map = df_c.groupby(ck)["Comm Ref Code"].first() if parent_col else None
                cty_map = df_c.groupby(ck)["Country"].first()
            else:
                par_map = None; cty_map = None
        else:
            curr_df = safe_agg(df_c,  group_col)
            py_df   = safe_agg(df_py, group_col)
            cq_df   = safe_agg(df_cq, group_col)
            pq_df   = safe_agg(df_pq, group_col)
            cm_df   = safe_agg(df_cm, group_col)
            pm_df   = safe_agg(df_pm, group_col)
            par_map = df_c.groupby(group_col)[parent_col].first() if (parent_col and not df_c.empty and parent_col in df_c.columns) else None
            cty_map = df_c.groupby(group_col)[country_col].first() if (country_col and not df_c.empty and country_col in df_c.columns) else None

        if curr_df.empty:
            return pd.DataFrame()

        top = curr_df.nlargest(top_n, "Value (EUR)")
        idx = top.index

        def aligned(df_in):
            if df_in.empty: return pd.Series(0.0, index=idx)
            return df_in["Value (EUR)"].reindex(idx).fillna(0.0)

        val = top["Value (EUR)"]
        py_v, cq_v, pq_v, cm_v, pm_v = (aligned(d) for d in (py_df, cq_df, pq_df, cm_df, pm_df))
        out = pd.DataFrame({
            "Rank":        range(1, len(top) + 1),
            "Name":        [k.split("|")[0] if "|" in str(k) else k for k in idx],
            "Value (EUR)": val.values,
            "QTY":         top["Quantity"].values,
            "% Total":     [f"{v/g_total:.1%}" for v in val],
            "YoY %":       [fmt_pct(growth(c, p)) for c, p in zip(val, py_v)] if flag_yoy else "—",
            "QoQ %":       [fmt_pct(growth(c, p)) for c, p in zip(cq_v, pq_v)] if flag_qoq else "—",
            "MoM %":       [fmt_pct(growth(c, p)) for c, p in zip(cm_v, pm_v)] if flag_mom else "—",
        })
        if par_map is not None:
            out["Parent"] = par_map.reindex(idx).values
        if cty_map is not None and not geo_all:
            out["Country"] = cty_map.reindex(idx).values
        return out

    tables = {
        "zone":    build("Zone",                  top_n=TABLE_CAP),
        "country": build("Country",               parent_col="Zone",          country_col="Cluster", top_n=TABLE_CAP),
        "plc":     build("PLC",                   top_n=TABLE_CAP),
        "family":  build("Family",                parent_col="PLC",           top_n=TABLE_CAP),
        "crc":     build("Comm Ref Code",         parent_col="Family",        top_n=TABLE_CAP),
        "cr":      build("Commercial Reference",  parent_col="Comm Ref Code", top_n=TABLE_CAP, composite=True),
    }
    return tables, g_total

# ─────────────────────────────────────────────────────────────────────────────
# CHART HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def make_pie(df_table: pd.DataFrame, name_col: str, top_n: int, title: str):
    if df_table is None or df_table.empty:
        st.caption("— No data for chart —")
        return
    d = df_table.head(top_n).copy()
    fig = px.pie(
        d, names=name_col, values="Value (EUR)", title=title,
        color_discrete_sequence=CHART_COLORS, hole=0.35,
    )
    fig.update_traces(textposition="outside", textinfo="percent+label")
    fig.update_layout(
        margin=dict(t=40, b=10, l=10, r=10), legend=dict(orientation="v", x=1.02, y=0.5),
        showlegend=True, height=380, font=dict(family="IBM Plex Sans"),
        title_font=dict(size=13, color="#1F3864"),
    )
    st.plotly_chart(fig, use_container_width=True)

def make_bar_trend(df_raw: pd.DataFrame, group_col: str, top_n: int, title: str, has_month: bool):
    if df_raw is None or df_raw.empty:
        st.caption("— No data for trend chart —")
        return
    top_items = df_raw.groupby(group_col)["Value (EUR)"].sum().nlargest(top_n).index.tolist()
    d = df_raw[df_raw[group_col].isin(top_items)].copy()
    if has_month:
        d["YM_sort"] = d["Year"] + "-" + d["Month"].str.zfill(2)
        agg = d.groupby([group_col, "YM_sort"])["Value (EUR)"].sum().reset_index().sort_values("YM_sort")
        fig = px.bar(agg, x="YM_sort", y="Value (EUR)", color=group_col, barmode="group",
                     title=f"{title} — Monthly Trend", color_discrete_sequence=CHART_COLORS)
        fig.update_xaxes(tickangle=-45, title="Year-Month")
    else:
        agg = d.groupby([group_col, "Year"])["Value (EUR)"].sum().reset_index().sort_values("Year")
        fig = px.bar(agg, x="Year", y="Value (EUR)", color=group_col, barmode="group",
                     title=f"{title} — Annual Trend", color_discrete_sequence=CHART_COLORS)
        fig.update_xaxes(title="Year")
    fig.update_yaxes(title="Value (EUR)")
    fig.update_layout(
        height=380, margin=dict(t=40, b=50, l=10, r=10), font=dict(family="IBM Plex Sans"),
        title_font=dict(size=13, color="#1F3864"), legend=dict(orientation="h", y=-0.25),
    )
    st.plotly_chart(fig, use_container_width=True)

def chart_controls(tab_key: str, max_n: int = 20) -> tuple[int, bool]:
    c1, c2 = st.columns([3, 1])
    with c1:
        real_max = max(max_n, 1)
        real_min = min(3, real_max)
        if real_min >= real_max:
            top_n = real_max
            st.caption(f"Top N: {top_n} (only {top_n} item{'s' if top_n>1 else ''} available)")
        else:
            top_n = st.slider("Top N items in charts", min_value=real_min, max_value=real_max, value=min(10, real_max), key=f"topn_{tab_key}")
    with c2:
        show_month = st.checkbox("Monthly breakdown", value=False, key=f"month_{tab_key}")
    return top_n, show_month

def render_tab_charts(df_raw: pd.DataFrame, df_table: pd.DataFrame, name_col: str, group_col: str, tab_key: str, label: str, max_n: int = 20, src_name: str = ""):
    with st.expander(f"📈 Charts — {src_name}" if src_name else "📈 Charts", expanded=True):
        top_n, show_month = chart_controls(tab_key, max_n=min(max_n, len(df_table) if df_table is not None and not df_table.empty else max_n))
        col_pie, col_bar = st.columns([1, 1])
        with col_pie: make_pie(df_table, name_col, top_n, f"Top {top_n} {label} — Value Share")
        with col_bar:
            has_month_data = show_month and not df_raw["Month"].replace("", pd.NA).dropna().empty
            make_bar_trend(df_raw, group_col, top_n, f"Top {top_n} {label}", has_month=has_month_data)

# ─────────────────────────────────────────────────────────────────────────────
# PRICE ANALYSIS — ENGINE
# ─────────────────────────────────────────────────────────────────────────────
def _price_agg_annual(df: pd.DataFrame, cr_filter_tuple: tuple) -> pd.DataFrame:
    if df is None or df.empty: return pd.DataFrame()
    cr_filter = list(cr_filter_tuple)
    d = df[df["Quantity"] > 0].copy()
    if cr_filter:
        d = d[d["Commercial Reference"].isin(cr_filter)]
    if d.empty: return pd.DataFrame()
    agg = d.groupby(["Commercial Reference","Comm Ref Code","Family",
                     "Strategic Product Family","Year","Country"], as_index=False
    ).agg(Value=("Value (EUR)","sum"), Quantity=("Quantity","sum"))
    agg["Unit Price (EUR)"] = agg["Value"] / agg["Quantity"]
    agg = agg.rename(columns={"Value":"Value (EUR)","Quantity":"Total Qty"})
    return agg.sort_values(["Commercial Reference","Country","Year"])

def _price_agg_monthly(df: pd.DataFrame, cr_filter_tuple: tuple) -> pd.DataFrame:
    if df is None or df.empty: return pd.DataFrame()
    cr_filter = list(cr_filter_tuple)
    d = df[(df["Quantity"] > 0) & df["Month"].replace("", pd.NA).notna()].copy()
    if cr_filter:
        d = d[d["Commercial Reference"].isin(cr_filter)]
    if d.empty: return pd.DataFrame()
    d["YM"] = d["Year"] + "-" + d["Month"].str.zfill(2)
    agg = d.groupby(["Commercial Reference","Comm Ref Code","Family",
                     "Strategic Product Family","YM","Year","Country"], as_index=False
    ).agg(Value=("Value (EUR)","sum"), Quantity=("Quantity","sum"))
    agg = agg[agg["Quantity"] > 0].copy()
    agg["Unit Price (EUR)"] = agg["Value"] / agg["Quantity"]
    agg = agg.rename(columns={"Value":"Value (EUR)","Quantity":"Total Qty"})
    return agg.sort_values(["Commercial Reference","Country","YM"])

def compute_price_analysis_direct(df: pd.DataFrame, cr_filter_tuple: tuple) -> pd.DataFrame:
    return _price_agg_annual(df, cr_filter_tuple)

def compute_price_monthly_direct(df: pd.DataFrame, cr_filter_tuple: tuple) -> pd.DataFrame:
    return _price_agg_monthly(df, cr_filter_tuple)


_CHART_H = 380
_LAYOUT  = dict(font=dict(family="IBM Plex Sans"), title_font=dict(size=13, color="#1F3864"), legend=dict(orientation="h", y=-0.35))
def _fig(f, h=_CHART_H): f.update_layout(height=h, **_LAYOUT); return f
def _yoy_pct(df, x_col, y_col="Unit Price (EUR)", group_col="Country"):
    rows = []
    for g, grp in df.groupby(group_col):
        grp = grp.sort_values(x_col).copy()
        grp["YoY %"] = grp[y_col].pct_change() * 100
        rows.append(grp)
    return pd.concat(rows).dropna(subset=["YoY %"]) if rows else pd.DataFrame()

def _mom_pct(df, y_col="Unit Price (EUR)", group_col="Country"):
    rows = []
    for g, grp in df.groupby(group_col):
        grp = grp.sort_values("YM").copy()
        grp["MoM %"] = grp[y_col].pct_change() * 100
        rows.append(grp)
    return pd.concat(rows).dropna(subset=["MoM %"]) if rows else pd.DataFrame()

def price_trend_chart(df, x, color, title, is_bar=False):
    fn, kw = (px.bar, dict(barmode="group")) if is_bar else (px.line, dict(markers=True))
    fig = fn(df, x=x, y="Unit Price (EUR)", color=color, title=title, color_discrete_sequence=CHART_COLORS, **kw)
    fig.update_xaxes(tickangle=-40 if x == "YM" else 0)
    return _fig(fig)

def qty_trend_chart(df, x, color, title):
    fig = px.bar(df, x=x, y="Total Qty", color=color, barmode="group", title=title, color_discrete_sequence=CHART_COLORS)
    fig.update_xaxes(tickangle=-40 if x == "YM" else 0)
    return _fig(fig)

def pct_chart(df, x, y, color, title):
    fig = px.bar(df, x=x, y=y, color=color, barmode="group", title=title, color_discrete_sequence=CHART_COLORS)
    fig.add_hline(y=0, line_dash="dash", line_color="gray", line_width=1)
    fig.update_xaxes(tickangle=-40 if x == "YM" else 0)
    return _fig(fig, h=320)

def dual_axis_chart(df, x, title):
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    fig.add_trace(go.Bar(x=df[x], y=df["Total Qty"], name="Volume (Qty)", marker_color="#BDD7EE", opacity=0.85), secondary_y=False)
    fig.add_trace(go.Scatter(x=df[x], y=df["Unit Price (EUR)"], name="Unit Price (EUR)", mode="lines+markers", line=dict(color="#D55E00", width=2.5), marker=dict(size=7)), secondary_y=True)
    fig.update_layout(title=title, height=_CHART_H, **_LAYOUT)
    fig.update_yaxes(title_text="Volume (Qty)", secondary_y=False)
    fig.update_yaxes(title_text="Unit Price (EUR)", secondary_y=True)
    return fig

def show2(fig_l, fig_r):
    c1, c2 = st.columns(2)
    with c1: st.plotly_chart(fig_l, use_container_width=True)
    with c2: st.plotly_chart(fig_r, use_container_width=True)

def section(title): st.markdown(f"#### {title}"); st.markdown("---")

def render_price_tab(df_curr: pd.DataFrame, fmap: dict, kp: str = ""):
    st.markdown("#### 💶 Price vs Sales Analysis")
    st.caption("Implied unit price = Value (EUR) ÷ Quantity per row.")
    if df_curr.empty: st.warning("No data in current filter selection."); return
    df_q = df_curr[df_curr["Quantity"] > 0].copy()
    if df_q.empty: st.warning("No rows with Quantity > 0 found."); return

    def _pv(col, df=df_q): return sorted(df[col].replace("", pd.NA).dropna().unique().tolist())
    st.markdown("**🔍 Filter Selection** *(cascade: each level narrows the next)*")
    _p = df_q
    fc1, fc2 = st.columns(2)
    with fc1: sel_plc = st.multiselect("Product Line Code", _pv("PLC"), placeholder="All PLCs…", key=f"{kp}pr_plc")
    if sel_plc: _p = _p[_p["PLC"].isin(sel_plc)]
    with fc2: sel_fam = st.multiselect("Family", _pv("Family", _p), placeholder="All Families…", key=f"{kp}pr_fam")
    if sel_fam: _p = _p[_p["Family"].isin(sel_fam)]
    fc3, fc4 = st.columns(2)
    with fc3: sel_spf = st.multiselect("Strategic Product Family", _pv("Strategic Product Family", _p), placeholder="All SPF…", key=f"{kp}pr_spf")
    if sel_spf: _p = _p[_p["Strategic Product Family"].isin(sel_spf)]
    series_opts = sorted({v for c in (SERIES_COL, SUBSERIES_COL) for v in _p[c].unique() if v})
    with fc4: sel_series = st.multiselect("Product Name Series", series_opts, placeholder="All Series…", key=f"{kp}pr_series",
                                          help="XXX** = whole series (e.g. LXM18**); XXXY** = sub-series (e.g. LXM18P**).")
    if sel_series: _p = apply_filters(_p, {SERIES_COL: sel_series})
    fc5, fc6 = st.columns(2)
    with fc5: sel_crc = st.multiselect("Comm Ref Code", _pv("Comm Ref Code", _p), placeholder="All CRCs…", key=f"{kp}pr_crc")
    if sel_crc: _p = _p[_p["Comm Ref Code"].isin(sel_crc)]
    with fc6: sel_cr = st.multiselect("Comm Ref (optional)", _pv("Commercial Reference", _p), placeholder="Leave empty for family-level view…", key=f"{kp}pr_cr")

    fc7, fc8 = st.columns(2)
    with fc7: avail_years = _pv("Year", df_q); sel_years = st.multiselect("Years", avail_years, default=avail_years, key=f"{kp}pr_yr")
    avail_countries = _pv("Country", _p)
    with fc8: sel_countries = st.multiselect("Countries", avail_countries, default=avail_countries[:15] if len(avail_countries)>15 else avail_countries, key=f"{kp}pr_cty")
    update_price_btn = st.button("▶ UPDATE PLOTS", use_container_width=True, type="primary", key=f"{kp}pr_update_btn")

    if update_price_btn:
        st.session_state[f"{kp}price_committed"] = {"cr": sel_cr, "years": sel_years, "countries": sel_countries, "fam": sel_fam, "spf": sel_spf, "series": sel_series, "crc": sel_crc, "plc": sel_plc}
        st.rerun()

    if f"{kp}price_committed" not in st.session_state or st.session_state[f"{kp}price_committed"] is None:
        st.info("👆 Set your filters above and press **▶ UPDATE PLOTS** to render charts.")
        return
    pc = st.session_state[f"{kp}price_committed"]

    df_base = df_q.copy()
    if pc["plc"]: df_base = df_base[df_base["PLC"].isin(pc["plc"])]
    if pc["fam"]: df_base = df_base[df_base["Family"].isin(pc["fam"])]
    if pc["spf"]: df_base = df_base[df_base["Strategic Product Family"].isin(pc["spf"])]
    if pc.get("series"): df_base = apply_filters(df_base, {SERIES_COL: pc["series"]})
    if pc["crc"]: df_base = df_base[df_base["Comm Ref Code"].isin(pc["crc"])]
    if pc["years"]: df_base = df_base[df_base["Year"].isin(pc["years"])]
    if pc["countries"]: df_base = df_base[df_base["Country"].isin(pc["countries"])]
    if df_base.empty: st.warning("No data matches the committed filter."); return

    has_cr_filter = bool(pc["cr"])
    all_cr_in_scope = sorted(df_base["Commercial Reference"].unique().tolist())
    annual_price_df  = compute_price_analysis_direct(df_base, tuple(all_cr_in_scope))
    monthly_price_df = compute_price_monthly_direct(df_base, tuple(all_cr_in_scope))

    # ── Sub-Product Selector: derive group from filter selection ────────────────
    # If Comm Refs are selected, auto-detect their Family for Sub-Product Selector
    fam_selected = pc["fam"]
    spf_selected = pc["spf"]
    cr_selected  = pc["cr"]

    # If CR selected, derive Family from those CRs in df_base
    if cr_selected and not fam_selected:
        fam_from_cr = df_base[df_base["Commercial Reference"].isin(cr_selected)]["Family"].replace("", pd.NA).dropna().unique().tolist()
        fam_selected = sorted(fam_from_cr) if fam_from_cr else fam_selected

    if fam_selected and not spf_selected:   group_dim, group_vals = "Family", fam_selected
    elif spf_selected and not fam_selected: group_dim, group_vals = "Strategic Product Family", spf_selected
    elif fam_selected and spf_selected:     group_dim, group_vals = "Family", fam_selected
    else: group_dim, group_vals = "Family", sorted(df_base["Family"].replace("", pd.NA).dropna().unique().tolist())

    st.markdown("---"); section("🗂 Sub-Product Selector")
    if len(group_vals) > 1:
        focus_group = st.selectbox(f"Select {group_dim} to explore", group_vals, key=f"{kp}pr_focus_group")
    elif group_vals:
        focus_group = group_vals[0]
        st.info(f"Auto-selected: **{group_dim}** = {focus_group}")
    else:
        st.warning("No product group found."); return

    df_grp = df_base[df_base[group_dim] == focus_group]
    ap_grp = annual_price_df[annual_price_df[group_dim] == focus_group] if not annual_price_df.empty else pd.DataFrame()
    mp_grp = monthly_price_df[monthly_price_df[group_dim] == focus_group] if not monthly_price_df.empty else pd.DataFrame()
    crc_in_group = sorted(df_grp["Comm Ref Code"].replace("", pd.NA).dropna().unique().tolist())
    cr_in_group  = sorted(df_grp["Commercial Reference"].replace("", pd.NA).dropna().unique().tolist())

    # ── Section 3: Family / SPF Level ────────────────────────────────────────
    section(f"📦 {group_dim} Level — {focus_group}")
    if not ap_grp.empty:
        grp_annual = ap_grp.groupby(["Year","Country"], as_index=False).agg(Value=("Value (EUR)", "sum"), Qty=("Total Qty", "sum"))
        grp_annual = grp_annual[grp_annual["Qty"] > 0].copy()
        grp_annual["Unit Price (EUR)"] = grp_annual["Value"] / grp_annual["Qty"]
        grp_annual.rename(columns={"Qty":"Total Qty","Value":"Value (EUR)"}, inplace=True)
        show2(price_trend_chart(grp_annual.sort_values(["Country","Year"]), "Year", "Country", f"{focus_group} — Avg Unit Price by Year & Country"),
              qty_trend_chart(grp_annual.sort_values(["Country","Year"]), "Year", "Country", f"{focus_group} — Total Volume by Year & Country"))
        yoy = _yoy_pct(grp_annual, "Year")
        if not yoy.empty: st.plotly_chart(pct_chart(yoy, "Year", "YoY %", "Country", f"{focus_group} — YoY Price Change %"), use_container_width=True)

    if not mp_grp.empty:
        grp_monthly = mp_grp.groupby(["YM","Country"], as_index=False).agg(Value=("Value (EUR)", "sum"), Qty=("Total Qty", "sum"))
        grp_monthly = grp_monthly[grp_monthly["Qty"] > 0].copy()
        grp_monthly["Unit Price (EUR)"] = grp_monthly["Value"] / grp_monthly["Qty"]
        grp_monthly.rename(columns={"Qty":"Total Qty","Value":"Value (EUR)"}, inplace=True)
        show2(price_trend_chart(grp_monthly.sort_values("YM"), "YM", "Country", f"{focus_group} — Monthly Avg Price"),
              pct_chart(_mom_pct(grp_monthly), "YM", "MoM %", "Country", f"{focus_group} — MoM Price Change %"))

    # ── Section 4: Comm Ref Code Level ───────────────────────────────────────
    if crc_in_group:
        section(f"🔖 Comm Ref Code Level — within {focus_group}")
        s4c1, s4c2, s4c3 = st.columns(3)
        with s4c1:
            all_countries_grp = sorted(df_grp["Country"].replace("", pd.NA).dropna().unique().tolist())
            sel_s4_country = st.multiselect("Country", all_countries_grp,
                default=all_countries_grp[:5] if len(all_countries_grp) > 5 else all_countries_grp,
                key=f"{kp}pr_s4_country")
        with s4c2:
            s4_period = st.radio("Period", ["Year", "Month"], horizontal=True, key=f"{kp}pr_s4_period")
        with s4c3:
            if s4_period == "Year":
                all_years_grp = sorted(df_grp["Year"].replace("", pd.NA).dropna().unique().tolist())
                sel_s4_years = st.multiselect("Years to compare", all_years_grp, default=all_years_grp, key=f"{kp}pr_s4_years")
                sel_s4_periods = sel_s4_years
            else:
                all_ym = sorted(mp_grp["YM"].unique().tolist()) if not mp_grp.empty else []
                sel_s4_periods = st.multiselect("Select Year-Months", all_ym,
                    default=all_ym[-12:] if len(all_ym) >= 12 else all_ym, key=f"{kp}pr_s4_ym")
                sel_s4_years = sorted({ym[:4] for ym in sel_s4_periods}) if sel_s4_periods else []

        period_col = "Year" if s4_period == "Year" else "YM"
        src = ap_grp if s4_period == "Year" else mp_grp
        s4_agg = pd.DataFrame()
        if not src.empty:
            s4_src = src.copy()
            if sel_s4_country:  s4_src = s4_src[s4_src["Country"].isin(sel_s4_country)]
            if sel_s4_periods:  s4_src = s4_src[s4_src[period_col].isin(sel_s4_periods)]
            agg = s4_src.groupby(["Comm Ref Code", period_col, "Country"], as_index=False).agg(
                Value=("Value (EUR)", "sum"), Qty=("Total Qty", "sum"))
            agg = agg[agg["Qty"] > 0].copy()
            agg["Unit Price (EUR)"] = agg["Value"] / agg["Qty"]
            agg["Total Qty"] = agg["Qty"]
            s4_agg = agg

        if not s4_agg.empty:
            periods_selected = sorted(s4_agg[period_col].unique().tolist())
            ctry_label = ", ".join(sel_s4_country) if sel_s4_country else "All Countries"

            # ── Avg Unit Price: X=CRC, colour=Country×Year (same country=same hue, different year=different shade)
            st.markdown(f"**📊 Avg Unit Price by Model — All Selected {period_col}s | {ctry_label}**")
            st.caption("Same country = same colour family; different years = light→dark shading.")

            # Build colour map: country→base colour, year→shade
            all_ctries = sorted(s4_agg["Country"].unique().tolist())
            n_ctry = len(all_ctries)
            base_palette = CHART_COLORS * ((n_ctry // len(CHART_COLORS)) + 1)
            ctry_base = {c: base_palette[i] for i, c in enumerate(all_ctries)}

            def _shade(hex_color: str, factor: float) -> str:
                """Blend toward white: factor 1.0 = original colour, lower = lighter (works for black too)."""
                h = hex_color.lstrip("#")
                rgb = [int(h[i:i+2], 16) for i in (0, 2, 4)]
                r, g, b = (int(c + (255 - c) * (1 - factor)) for c in rgb)
                return f"#{r:02x}{g:02x}{b:02x}"

            n_years = len(periods_selected) if s4_period == "Year" else max(1, len({ym[:4] for ym in periods_selected}))
            shade_factors = [0.55 + 0.45 * i / max(n_years - 1, 1) for i in range(n_years)]  # light→dark
            period_keys = periods_selected if s4_period == "Year" else sorted({ym[:4] for ym in periods_selected})
            year_shade  = {yr: shade_factors[i] for i, yr in enumerate(period_keys)}

            # Build series label and colour map
            s4_agg["yr_key"] = s4_agg[period_col].apply(lambda x: x[:4] if s4_period != "Year" else x)
            s4_agg["Series"] = s4_agg["Country"] + " (" + s4_agg[period_col] + ")"
            color_map_s4 = {}
            for _, row in s4_agg.iterrows():
                base_c = ctry_base.get(row["Country"], "#2E75B6")
                shade  = year_shade.get(row["yr_key"], 0.7)
                color_map_s4[row["Series"]] = _shade(base_c, shade)

            fig_multi_price = px.bar(
                s4_agg.sort_values(["Comm Ref Code", "Country", period_col]),
                x="Comm Ref Code", y="Unit Price (EUR)", color="Series",
                barmode="group",
                title=f"Avg Unit Price by Model — {focus_group} | {ctry_label} | {', '.join(periods_selected[:5])}{'…' if len(periods_selected)>5 else ''}",
                color_discrete_map=color_map_s4, text_auto=".2s",
            )
            fig_multi_price.update_xaxes(tickangle=-35, title="Comm Ref Code (Model)")
            fig_multi_price.update_yaxes(title="Avg Unit Price (EUR)")
            fig_multi_price.update_layout(height=460, font=dict(family="IBM Plex Sans"),
                title_font=dict(size=13, color="#1F3864"), legend=dict(orientation="h", y=-0.35), bargap=0.12)
            st.plotly_chart(fig_multi_price, use_container_width=True)

            # Volume chart
            fig_multi_qty = px.bar(
                s4_agg.sort_values(["Comm Ref Code", "Country", period_col]),
                x="Comm Ref Code", y="Total Qty", color="Series",
                barmode="group", title=f"Sales Volume by Model — {focus_group} | {ctry_label}",
                color_discrete_map=color_map_s4,
            )
            fig_multi_qty.update_xaxes(tickangle=-35); fig_multi_qty.update_yaxes(title="Volume (Qty)")
            fig_multi_qty.update_layout(height=400, font=dict(family="IBM Plex Sans"),
                title_font=dict(size=13, color="#1F3864"), legend=dict(orientation="h", y=-0.35))
            st.plotly_chart(fig_multi_qty, use_container_width=True)

            # ── Price Trend Over Time — all models, multiselect connected to s4_agg
            if len(periods_selected) > 1:
                st.markdown("**📈 Price Trend Over Time — per Model**")
                all_models_s4 = sorted(s4_agg["Comm Ref Code"].unique().tolist())
                # Default: if CR filter active, pre-select matching CRCs
                default_models = []
                if cr_selected:
                    cr_crcs = sorted(df_base[df_base["Commercial Reference"].isin(cr_selected)]["Comm Ref Code"].unique().tolist())
                    default_models = [m for m in cr_crcs if m in all_models_s4]
                if not default_models:
                    default_models = all_models_s4[:min(4, len(all_models_s4))]

                sel_trend_models = st.multiselect(
                    "Select models for trend chart (leave empty = all)",
                    all_models_s4, default=default_models, key=f"{kp}pr_s4_trend_models"
                )
                trend_df = s4_agg[s4_agg["Comm Ref Code"].isin(sel_trend_models)] if sel_trend_models else s4_agg
                models_to_plot = sorted(trend_df["Comm Ref Code"].unique().tolist())

                if models_to_plot:
                    if len(models_to_plot) <= 4:
                        for model in models_to_plot:
                            mdf = trend_df[trend_df["Comm Ref Code"] == model].sort_values([period_col, "Country"])
                            c_l, c_r = st.columns(2)
                            with c_l:
                                fig_tr = px.line(mdf, x=period_col, y="Unit Price (EUR)", color="Country",
                                    markers=True, title=f"{model} — Price Trend", color_discrete_sequence=CHART_COLORS)
                                fig_tr.update_layout(height=320, font=dict(family="IBM Plex Sans"),
                                    title_font=dict(size=12, color="#1F3864"), legend=dict(orientation="h", y=-0.4))
                                st.plotly_chart(fig_tr, use_container_width=True)
                            with c_r:
                                fig_qr = px.bar(mdf, x=period_col, y="Total Qty", color="Country",
                                    barmode="group", title=f"{model} — Volume Trend", color_discrete_sequence=CHART_COLORS)
                                fig_qr.update_layout(height=320, font=dict(family="IBM Plex Sans"),
                                    title_font=dict(size=12, color="#1F3864"), legend=dict(orientation="h", y=-0.4))
                                st.plotly_chart(fig_qr, use_container_width=True)
                    else:
                        trend_df = trend_df.copy()
                        trend_df["Label"] = trend_df["Comm Ref Code"] + " | " + trend_df["Country"]
                        fig_all = px.line(trend_df.sort_values([period_col, "Label"]),
                            x=period_col, y="Unit Price (EUR)", color="Label",
                            markers=True, title="Price Trend — selected models",
                            color_discrete_sequence=CHART_COLORS)
                        fig_all.update_layout(height=420, font=dict(family="IBM Plex Sans"),
                            title_font=dict(size=13, color="#1F3864"), legend=dict(orientation="h", y=-0.4))
                        st.plotly_chart(fig_all, use_container_width=True)

            # YoY / MoM % change
            yoy_rows = []
            for (model, cty), grp in s4_agg.groupby(["Comm Ref Code","Country"]):
                grp = grp.sort_values(period_col).copy()
                grp["Chg %"] = grp["Unit Price (EUR)"].pct_change() * 100
                yoy_rows.append(grp)
            df_chg = pd.concat(yoy_rows).dropna(subset=["Chg %"]) if yoy_rows else pd.DataFrame()
            chg_label = "YoY" if s4_period == "Year" else "MoM"
            if not df_chg.empty:
                fig_chg = px.bar(df_chg.sort_values("Comm Ref Code"), x="Comm Ref Code", y="Chg %",
                    color="Series", barmode="group",
                    title=f"{chg_label} Price Change % by Model",
                    color_discrete_map=color_map_s4)
                fig_chg.add_hline(y=0, line_dash="dash", line_color="gray", line_width=1)
                fig_chg.update_layout(height=340, font=dict(family="IBM Plex Sans"),
                    title_font=dict(size=13, color="#1F3864"), legend=dict(orientation="h", y=-0.35))
                st.plotly_chart(fig_chg, use_container_width=True)

    if has_cr_filter:
        cr_to_detail = [c for c in pc["cr"] if c in cr_in_group] or pc["cr"]
        section("🏷 Individual Comm Ref Detail")
        sel_detail_cr = st.selectbox("Select Comm Ref", cr_to_detail, key=f"{kp}pr_detail_cr")
        ap_cr = annual_price_df[annual_price_df["Commercial Reference"] == sel_detail_cr] if not annual_price_df.empty else pd.DataFrame()
        mp_cr = monthly_price_df[monthly_price_df["Commercial Reference"] == sel_detail_cr] if not monthly_price_df.empty else pd.DataFrame()

        if not ap_cr.empty:
            show2(price_trend_chart(ap_cr.sort_values(["Country","Year"]), "Year", "Country", f"{sel_detail_cr} — Annual Unit Price"), qty_trend_chart(ap_cr.sort_values(["Country","Year"]), "Year", "Country", f"{sel_detail_cr} — Annual Volume"))
            yoy_cr = _yoy_pct(ap_cr, "Year")
            if not yoy_cr.empty: st.plotly_chart(pct_chart(yoy_cr, "Year", "YoY %", "Country", f"{sel_detail_cr} — YoY Price Change %"), use_container_width=True)
            sel_ov_cty = st.selectbox("Country for Price vs Volume overlay", ap_cr["Country"].unique().tolist(), key=f"{kp}pr_ov_cty")
            d_ov = ap_cr[ap_cr["Country"] == sel_ov_cty].sort_values("Year")
            if not d_ov.empty: st.plotly_chart(dual_axis_chart(d_ov, "Year", f"{sel_detail_cr} — {sel_ov_cty}: Price vs Volume"), use_container_width=True)

        if not mp_cr.empty:
            st.markdown("##### Monthly Detail")
            show2(price_trend_chart(mp_cr.sort_values(["Country","YM"]), "YM", "Country", f"{sel_detail_cr} — Monthly Unit Price"), qty_trend_chart(mp_cr.sort_values(["Country","YM"]), "YM", "Country", f"{sel_detail_cr} — Monthly Volume"))
            mom_cr = _mom_pct(mp_cr)
            if not mom_cr.empty: st.plotly_chart(pct_chart(mom_cr, "YM", "MoM %", "Country", f"{sel_detail_cr} — MoM Price Change %"), use_container_width=True)
            sel_m_cty = st.selectbox("Country for monthly overlay", mp_cr["Country"].unique().tolist(), key=f"{kp}pr_m_ov_cty")
            d_mvo = mp_cr[mp_cr["Country"] == sel_m_cty].sort_values("YM")
            if not d_mvo.empty: st.plotly_chart(dual_axis_chart(d_mvo, "YM", f"{sel_detail_cr} — {sel_m_cty}: Price vs Volume"), use_container_width=True)

# ─────────────────────────────────────────────────────────────────────────────
# SESSION STATE INIT
# ─────────────────────────────────────────────────────────────────────────────
defaults = {
    "order_df":    None,
    "sales_df":    None,
    "committed":   None,
    "tables":      None,
    "g_total":     0.0,
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v

# Backfill derived columns for data loaded before they existed
for _k in ("order_df", "sales_df"):
    _df = st.session_state.get(_k)
    if _df is not None and SERIES_COL not in _df.columns:
        add_series_columns(_df)

# ─────────────────────────────────────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("# 📊 SE Intel")
    uname = st.session_state.get("username", "")
    st.caption(f"👤 Logged in as **{uname}**")
    if st.button("🚪 Logout", use_container_width=True):
        st.session_state["authenticated"] = False
        st.session_state["username"] = ""
        st.rerun()
    st.markdown("---")
    st.markdown("### 📁 Data Sources")

    files = st.file_uploader(
        "Order / Sales files", type=["xlsx","xls","xlsm","csv"], accept_multiple_files=True, key="up_files",
        help="Select one or both files at once. The type is detected from the file name (contains 'Order' or 'Sales').",
    )
    assigned = {}
    for f in files or []:
        src_type = detect_source(f.name)
        if src_type is None:
            choice = st.selectbox(f"❓ {f.name} — Order or Sales?", ["— Select —", "Order", "Sales"], key=f"assign_{f.name}_{f.size}")
            if choice == "— Select —":
                continue
            src_type = choice
        assigned.setdefault(src_type, []).append(f)

    for src_type, flist in assigned.items():
        if len(flist) > 1:
            st.error(f"{len(flist)} files detected as {src_type}: " + ", ".join(x.name for x in flist) + f". Using **{flist[-1].name}** — upload only one {src_type} file.")
        f = flist[-1]
        key = src_type.lower()
        fid = f"{f.name}_{f.size}"
        if st.session_state.get(f"{key}_file_id") != fid:
            st.session_state[f"{key}_df"] = None
            st.session_state[f"{key}_df"] = load_file_with_progress(f)
            st.session_state[f"{key}_file_id"] = fid
            st.session_state[f"{key}_info"] = _source_info(st.session_state[f"{key}_df"], f.name)

    for src_type in ("Order", "Sales"):
        key = src_type.lower()
        df_s = st.session_state.get(f"{key}_df")
        if df_s is None:
            st.caption(f"○ {src_type}: not loaded")
            continue
        if f"{key}_info" not in st.session_state:
            fid = st.session_state.get(f"{key}_file_id", "")
            st.session_state[f"{key}_info"] = _source_info(df_s, fid.rsplit("_", 1)[0] if fid else "(unknown file)")
        info = st.session_state[f"{key}_info"]
        st.success(f"✓ **{src_type}**: {info['name']}  \n{info['rows']:,} rows · {info['period']}")

    st.markdown("### ⚡ Performance Source")
    avail = [s for s in ("Order", "Sales") if st.session_state.get(f"{s.lower()}_df") is not None] or ["Order", "Sales"]
    _ps = st.selectbox("Source", avail, index=None, placeholder="Order + Sales",
                       label_visibility="collapsed", key="sb_source")
    perf_source = _ps or "Both"
    st.caption("Leave empty for Order + Sales side by side, or pick one source.")
    sel_sources = [s for s in (["Order", "Sales"] if perf_source == "Both" else [perf_source])
                   if st.session_state.get(f"{s.lower()}_df") is not None]
    sel_dfs = [st.session_state[f"{s.lower()}_df"] for s in sel_sources]
    active_df: pd.DataFrame | None = sel_dfs[0] if sel_dfs else None

    # ── Cascading filter options ───────────────────────────────────────────────
    CASCADE = {
        "sb_ops": "Operations", "sb_zone": "Zone", "sb_cluster": "Cluster",
        "sb_area": "Area", "sb_country": "Country",
        "sb_plc": "PLC", "sb_fam": "Family", "sb_spf": "Strategic Product Family",
        "sb_series": SERIES_COL,
        "sb_crc": "Comm Ref Code", "sb_cr": "Commercial Reference",
    }

    def _match(dim, key, vals):
        col = CASCADE[key]
        m = dim[col].isin(vals)
        return m | dim[SUBSERIES_COL].isin(vals) if col == SERIES_COL else m

    def _values(dim, key) -> set:
        col = CASCADE[key]
        vals = set(dim[col].unique())
        if col == SERIES_COL: vals |= set(dim[SUBSERIES_COL].unique())
        return {v for v in vals if v}

    def _filter_dims(dfs: list):
        """Distinct geography × product combinations (~15k rows) across the selected sources, cached."""
        if not dfs: return None, []
        cache_key = tuple((id(d), tuple(d.columns)) for d in dfs)
        cached = st.session_state.get("_dim_cache")
        if cached and cached[0] == cache_key: return cached[1], cached[2]
        cols = list(CASCADE.values()) + [SUBSERIES_COL]
        dim = pd.concat([d[cols] for d in dfs]).drop_duplicates().reset_index(drop=True)
        years = sorted({y for d in dfs for y in d["Year"].unique() if y})
        st.session_state["_dim_cache"] = (cache_key, dim, years)
        return dim, years

    _dim, _years = _filter_dims(sel_dfs)

    def _cascade_opts(sel: dict) -> dict:
        """Options for each filter = values that co-occur with every OTHER active selection."""
        out = {}
        for key in CASCADE:
            mask = pd.Series(True, index=_dim.index)
            for k2 in CASCADE:
                if k2 != key and sel[k2]:
                    mask &= _match(_dim, k2, sel[k2])
            out[key] = sorted(_values(_dim.loc[mask], key))
        return out

    _opts = {k: [] for k in CASCADE}
    if _dim is not None:
        # Top-down pruning: a selection is dropped only when it conflicts with filters ABOVE it
        # (Operations > … > Country > PLC > … > Comm Ref), so picking a lower level never erases a higher one.
        _sel = {k: list(st.session_state.get(k, [])) for k in CASCADE}
        _keys = list(CASCADE)
        for i, k in enumerate(_keys):
            if not _sel[k]: continue
            mask = pd.Series(True, index=_dim.index)
            for k2 in _keys[:i]:
                if _sel[k2]: mask &= _match(_dim, k2, _sel[k2])
            allowed = _values(_dim.loc[mask], k)
            valid = [v for v in _sel[k] if v in allowed]
            if valid != _sel[k]:
                _sel[k] = valid
                st.session_state[k] = valid
        _opts = _cascade_opts(_sel)
        # Keep current selections visible even if a lower-level pick has excluded them
        _opts = {k: sorted(set(_opts[k]) | set(_sel[k])) for k in CASCADE}

    def opts(col):
        if col == "Year": return _years
        return next((_opts[k] for k, c in CASCADE.items() if c == col), [])

    st.markdown("---")
    with st.form(key="filter_form", border=False):
        st.markdown("### 🕐 Time Filters")
        f_year  = st.multiselect("Year",    opts("Year"),     placeholder="Select...", key="sb_year")
        f_month = st.multiselect("Month",   [str(m) for m in range(1,13)], placeholder="Select...", key="sb_month")
        st.markdown("---")
        update_btn = st.form_submit_button("▶  UPDATE ALL TABLES", use_container_width=True, type="primary", disabled=(active_df is None))

    st.markdown("### 🌍 Geography Filters")
    st.caption("Options narrow to match other selections. Press ▶ UPDATE ALL TABLES to apply.")
    f_ops     = st.multiselect("Operations", opts("Operations"), placeholder="Select...", key="sb_ops")
    f_zone    = st.multiselect("Zone",       opts("Zone"),       placeholder="Select...", key="sb_zone")
    f_cluster = st.multiselect("Cluster",    opts("Cluster"),    placeholder="Select...", key="sb_cluster")
    f_area    = st.multiselect("Area",       opts("Area"),       placeholder="Select...", key="sb_area")
    f_country = st.multiselect("Country",    opts("Country"),    placeholder="Select...", key="sb_country")

    st.markdown("### 📦 Product Filters")
    st.caption("Options narrow to match other selections. Press ▶ UPDATE ALL TABLES to apply.")
    f_plc = st.multiselect("Product Line Code",        opts("PLC"),                        placeholder="Select...", key="sb_plc")
    f_fam = st.multiselect("Family",                   opts("Family"),                     placeholder="Select...", key="sb_fam")
    f_spf = st.multiselect("Strategic Product Family", opts("Strategic Product Family"),   placeholder="Select...", key="sb_spf")
    f_series = st.multiselect("Product Name Series",   opts(SERIES_COL),                   placeholder="Select...", key="sb_series",
                              help="XXX** = whole series (e.g. LXM18**); XXXY** = sub-series (e.g. LXM18P**).")
    f_crc = st.multiselect("Comm Ref Code",            opts("Comm Ref Code"),              placeholder="Select...", key="sb_crc")
    f_cr  = st.multiselect("Comm Ref",                 opts("Commercial Reference"),       placeholder="Select...", key="sb_cr")

    st.markdown("---")
    rst_btn = st.button("↺  RESET ALL FILTERS", use_container_width=True, disabled=(active_df is None))
    if rst_btn:
        for k in ["sb_year","sb_month","sb_ops","sb_zone","sb_cluster","sb_area","sb_country","sb_plc","sb_fam","sb_spf","sb_series","sb_crc","sb_cr"]:
            st.session_state.pop(k, None)
        st.session_state.committed = None
        st.session_state.tables = None
        for _kp in ("", "order_", "sales_"):
            st.session_state.pop(f"{_kp}price_committed", None)
        st.rerun()

    if update_btn:
        st.session_state.committed = {
            "perf_source": perf_source,
            "fmap": {
                "Year":                     f_year,
                "Month":                    f_month,
                "Operations":               f_ops,
                "Area":                     f_area,
                "Zone":                     f_zone,
                "Cluster":                  f_cluster,
                "Country":                  f_country,
                "PLC":                      f_plc,
                "Strategic Product Family": f_spf,
                "Family":                   f_fam,
                SERIES_COL:                 f_series,
                "Comm Ref Code":            f_crc,
                "Commercial Reference":     f_cr,
            }
        }

# ─────────────────────────────────────────────────────────────────────────────
# MAIN AREA
# ─────────────────────────────────────────────────────────────────────────────
committed = st.session_state.committed
shown_src = committed["perf_source"] if committed else perf_source

def _src_list(sel: str) -> list:
    return ["Order", "Sales"] if sel == "Both" else [sel]

def _badges(srcs: list) -> str:
    return " ".join(f'<span class="source-badge source-{s.lower()}">{s.upper()}</span>' for s in srcs)

col_t, col_b = st.columns([5, 2])
with col_t:
    st.markdown("# EXECUTIVE PERFORMANCE CONTROL HUB")
with col_b:
    st.markdown("<br>" + _badges(_src_list(shown_src)), unsafe_allow_html=True)

if active_df is None:
    st.info("👈  Upload an Order and/or Sales file from the sidebar to get started.")
    st.stop()

if committed is None:
    st.info("👈  Set your filters in the sidebar, then press **▶ UPDATE ALL TABLES** to run.")
    st.stop()

_SRC_NAME = {"Both": "Order + Sales"}
if perf_source != shown_src:
    st.warning(f"Source switched to **{_SRC_NAME.get(perf_source, perf_source)}** — results below still show "
               f"**{_SRC_NAME.get(shown_src, shown_src)}**. Press **▶ UPDATE ALL TABLES** to apply.")

# ─────────────────────────────────────────────────────────────────────────────
# COMPUTE (one result set per selected source)
# ─────────────────────────────────────────────────────────────────────────────
fmap = committed["fmap"]
src  = committed["perf_source"]
SOURCES = [s for s in _src_list(src) if st.session_state.get(f"{s.lower()}_df") is not None]
if not SOURCES:
    st.warning(f"Data source '{_SRC_NAME.get(src, src)}' not loaded.")
    st.stop()
SRC_DFS = {s: st.session_state[f"{s.lower()}_df"] for s in SOURCES}
missing = [s for s in _src_list(src) if s not in SOURCES]
if missing:
    st.caption(f"○ {', '.join(missing)}: not loaded — showing {', '.join(SOURCES)} only.")

geo_all = all(len(fmap.get(c, [])) == 0 for c in ["Operations", "Area", "Zone", "Cluster", "Country"])

# ─────────────────────────────────────────────────────────────────────────────
# YoY / QoQ / MoM LOGIC
# ─────────────────────────────────────────────────────────────────────────────
yr_sel = fmap.get("Year", [])
mo_sel = fmap.get("Month", [])
fmap_no_time = {k: v for k, v in fmap.items() if k not in ("Year", "Month")}

def _last_data_month(df: pd.DataFrame, yr: int) -> int:
    """Latest month with data for the given year (12 if the year is complete or absent)."""
    ym = df["Year-Month"].astype(str)
    ym = ym[(ym.str.len() == 6) & ym.str.startswith(str(yr))]
    return int(ym.max()[4:6]) if not ym.empty else 12

def _mo_span(mos) -> str:
    mos = sorted(int(m) for m in mos)
    return f"M{mos[0]}" if len(mos) == 1 else f"M{mos[0]}–{mos[-1]}"

def compute_periods(src_df: pd.DataFrame, fmap: dict) -> dict:
    """Current-period frame plus like-for-like YoY / QoQ / MoM comparison frames for one source."""
    yr_sel, mo_sel = fmap.get("Year", []), fmap.get("Month", [])
    no_time = {k: v for k, v in fmap.items() if k not in ("Year", "Month")}
    flt = lambda yr, mos: apply_filters(src_df, {**no_time, "Year": [str(yr)], "Month": mos})
    P = {"curr": apply_filters(src_df, fmap), "prev_y": pd.DataFrame(),
         "curr_q": pd.DataFrame(), "prev_q": pd.DataFrame(),
         "curr_m": pd.DataFrame(), "prev_m": pd.DataFrame(),
         "yoy": False, "qoq": False, "mom": False, "notes": {}}

    def set_mom_qoq(yr: int, mo: int):
        # MoM: month vs previous month. QoQ: quarter-to-date vs the same number of months in the previous quarter.
        pm_yr, pm_mo = (yr, mo - 1) if mo > 1 else (yr - 1, 12)
        P.update(mom=True, curr_m=flt(yr, [str(mo)]), prev_m=flt(pm_yr, [str(pm_mo)]))
        P["notes"]["MoM"] = f"{yr} M{mo} vs {pm_yr} M{pm_mo}"
        q_start = (mo - 1) // 3 * 3 + 1
        cq_mos = [str(m) for m in range(q_start, mo + 1)]
        if q_start == 1:
            pq_yr, pq_mos = yr - 1, [str(m) for m in range(10, 10 + len(cq_mos))]
        else:
            pq_yr, pq_mos = yr, [str(m) for m in range(q_start - 3, mo - 2)]
        P.update(qoq=True, curr_q=flt(yr, cq_mos), prev_q=flt(pq_yr, pq_mos))
        P["notes"]["QoQ"] = f"{yr} {_mo_span(cq_mos)} vs {pq_yr} {_mo_span(pq_mos)}"

    if len(yr_sel) == 1:
        yr = int(yr_sel[0])
        last_mo = _last_data_month(src_df, yr)
        # YoY: compare the same months only (an incomplete year is compared YTD-to-YTD)
        if mo_sel:
            cmp_mos = [m for m in mo_sel if int(m) <= last_mo]
        else:
            cmp_mos = [str(m) for m in range(1, last_mo + 1)]
        P["yoy"] = True
        if cmp_mos:
            P["prev_y"] = flt(yr - 1, cmp_mos)
            P["notes"]["YoY"] = f"{yr} {_mo_span(cmp_mos)} vs {yr - 1} {_mo_span(cmp_mos)}"
        valid_mos = [int(m) for m in mo_sel if int(m) <= last_mo]
        if valid_mos:
            set_mom_qoq(yr, max(valid_mos))

    elif not yr_sel and not mo_sel:
        # No time filter: compare the latest year YTD
        all_ym = src_df["Year-Month"].astype(str)
        all_ym = all_ym[all_ym.str.len() == 6]
        if not all_ym.empty:
            latest_ym = all_ym.max()
            cur_yr, cur_mo = int(latest_ym[:4]), int(latest_ym[4:6])
            ytd = [str(m) for m in range(1, cur_mo + 1)]
            P.update(curr=flt(cur_yr, ytd), yoy=True, prev_y=flt(cur_yr - 1, ytd))
            P["notes"]["YoY"] = f"{cur_yr} {_mo_span(ytd)} vs {cur_yr - 1} {_mo_span(ytd)}"
            set_mom_qoq(cur_yr, cur_mo)
    return P

PERIODS, TABLES = {}, {}
# Reuse results across reruns triggered by display-only widgets (Top N, chart options, …)
_memo_key = (tuple((s, id(d), len(d), st.session_state.get(f"{s.lower()}_file_id")) for s, d in SRC_DFS.items()),
             repr(sorted(fmap.items())), geo_all)
_memo = st.session_state.get("_compute_memo")
if _memo and _memo[0] == _memo_key:
    PERIODS, TABLES = _memo[1], _memo[2]
else:
    st.session_state.pop("_compute_memo", None)
    with st.spinner("Calculating tables…"):
        for _s, _d in SRC_DFS.items():
            _p = compute_periods(_d, fmap)
            PERIODS[_s] = _p
            TABLES[_s], _ = compute_tables(
                _p["curr"], _p["prev_y"], _p["prev_q"], _p["prev_m"], _p["curr_q"], _p["curr_m"],
                geo_all, _p["yoy"], _p["qoq"], _p["mom"],
            )
    st.session_state["_compute_memo"] = (_memo_key, PERIODS, TABLES)

if all(t is None for t in TABLES.values()):
    st.warning("⚠️ No data matches the current filters.")
    st.stop()

# ── Scope metrics ───────────────────────────────────────────────────────────
_all_curr = pd.concat([PERIODS[s]["curr"] for s in SOURCES])
mc1 = st.columns(len(SOURCES) + 4)
for _i, _s in enumerate(SOURCES):
    mc1[_i].metric(f"# Transactions ({_s})", f"{len(PERIODS[_s]['curr']):,}")
_j = len(SOURCES)
mc1[_j].metric("# Countries",          _all_curr["Country"].nunique())
mc1[_j + 1].metric("# Product Line Codes", _all_curr["PLC"].nunique())
mc1[_j + 2].metric("# Comm Refs",          _all_curr["Commercial Reference"].nunique())
del _all_curr
try:
    import psutil, os
    mem_mb = psutil.Process(os.getpid()).memory_info().rss / 1024 / 1024
    mc1[_j + 3].metric("🧠 Memory",
                  f"{mem_mb:.0f} MB",
                  delta=f"{mem_mb - 1024:.0f} MB vs 1GB limit" if mem_mb > 700 else "✅ OK",
                  delta_color="inverse" if mem_mb > 700 else "normal")
except Exception:
    mc1[_j + 3].metric("🧠 Memory", "N/A")

# ── Summary metrics — Row 2: growth cards for Order AND Sales (same filters) ──
# Order vs Sales chart colours — same style as the Target tab (user-adjustable via colour pickers)
SRC_COLOR_DEFAULTS = {
    ("Order", "cur"): "#1F3864", ("Sales", "cur"): "#BDD7EE",    # current-year bars: navy / light blue
    ("Order", "prev"): "#D55E00", ("Sales", "prev"): "#2E75B6",  # prior-year lines: orange dotted / blue solid
}
SRC_DASH = {"Order": "dot", "Sales": "solid"}

def _growth_metric(col, title, curr, prev, enabled, no_base):
    if enabled and growth(curr, prev) is not None:
        col.metric(title, fmt_pct(growth(curr, prev)), delta=f"{curr - prev:+,.0f} EUR")
    else:
        col.metric(title, "—", delta=no_base, delta_color="off")

def render_growth_row(src_name: str, P: dict):
    tot = lambda d: float(d["Value (EUR)"].sum()) if not d.empty else 0.0
    badge = "source-order" if src_name == "Order" else "source-sales"
    c = st.columns([1.1, 2, 2, 2, 2])
    c[0].markdown(f'<br><span class="source-badge {badge}">{src_name.upper()}</span>', unsafe_allow_html=True)
    c[1].metric(f"{src_name} Value (EUR)", fmt_val(tot(P["curr"])))
    _growth_metric(c[2], f"{src_name} YoY", tot(P["curr"]),   tot(P["prev_y"]), P["yoy"], "No Base Year")
    _growth_metric(c[3], f"{src_name} QoQ", tot(P["curr_q"]), tot(P["prev_q"]), P["qoq"], "No Base Quarter")
    _growth_metric(c[4], f"{src_name} MoM", tot(P["curr_m"]), tot(P["prev_m"]), P["mom"], "No Base Month")

def _notes_text(notes: dict) -> str:
    return " · ".join(f"**{k}**: {v}" for k, v in notes.items())

_src_dfs = SRC_DFS
_periods = PERIODS
_vs_title = " vs ".join(SOURCES)

st.markdown(f"#### 📊 {_vs_title} — Growth")
for _s in SOURCES:
    render_growth_row(_s, _periods[_s])

_notes = {s: _notes_text(p["notes"]) for s, p in _periods.items() if p["notes"]}
if len(set(_notes.values())) == 1:
    st.caption(f"Comparison periods ({' & '.join(_notes)}) — {next(iter(_notes.values()))}")
else:
    for _s, _t in _notes.items():
        st.caption(f"{_s} comparison periods — {_t}")
st.markdown("---")
_map_slot = st.container()   # world map is filled in below, once its helpers are defined

# ── Order vs Sales — monthly & cumulative combo charts (bars + lines) ─────────
def _monthly_series(src_df: pd.DataFrame, fmap_no_time: dict, yr: str, measure: str) -> list:
    """12 monthly values for one year; months after the latest data month are None (not plotted)."""
    d = apply_filters(src_df, {**fmap_no_time, "Year": [yr]})
    by_m = d.groupby("Month")[measure].sum() if not d.empty else pd.Series(dtype=float)
    last = _last_data_month(src_df, int(yr))
    return [float(by_m.get(str(m), 0.0)) if m <= last else None for m in range(1, 13)]

def _cumulate(vals: list) -> list:
    out, run = [], 0.0
    for v in vals:
        if v is None: out.append(None)
        else: run += v; out.append(run)
    return out

def render_order_sales_trend(src_dfs: dict, fmap_no_time: dict, yr_sel: list):
    """Monthly + cumulative combo charts. Returns the data needed by the YoY trend section (or None)."""
    loaded = {k: v for k, v in src_dfs.items() if v is not None}
    years = sorted(set().union(*[set(_get_avail_years(v)) for v in loaded.values()]))
    if not years: return None
    default_cur = yr_sel[0] if yr_sel and yr_sel[0] in years else years[-1]
    tc1, tc2, tc3, tc4 = st.columns([2, 2, 3, 1.4])
    with tc1: cur_yr = st.selectbox("Current year", years, index=years.index(default_cur), key="os_cur_yr")
    prev_opts = [y for y in years if y < cur_yr]
    with tc2: prev_yr = st.selectbox("vs Prior year", prev_opts, index=len(prev_opts) - 1, key="os_prev_yr") if prev_opts else None
    with tc3: measure_lbl = st.radio("Measure", ["Value (EUR)", "Quantity"], horizontal=True, key="os_measure")
    measure = "Value (EUR)" if measure_lbl == "Value (EUR)" else "Quantity"
    unit = " EUR" if measure == "Value (EUR)" else ""

    with tc4:
        st.markdown("<br>", unsafe_allow_html=True)
        pop = st.popover("🎨 Colours", use_container_width=True)
    with pop:
        colors = {}
        for s_name, kind in SRC_COLOR_DEFAULTS:
            if s_name not in loaded: continue
            lbl = f"{s_name} {cur_yr} (bars)" if kind == "cur" else f"{s_name} {prev_yr or 'prior'} (line)"
            colors[(s_name, kind)] = st.color_picker(lbl, SRC_COLOR_DEFAULTS[(s_name, kind)], key=f"os_color_{s_name}_{kind}")
        if st.button("↺ Default", key="os_color_reset", use_container_width=True):
            for s_name, kind in SRC_COLOR_DEFAULTS:
                st.session_state.pop(f"os_color_{s_name}_{kind}", None)
            st.rerun()

    month_lbl = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
    fig_m, fig_c = go.Figure(), go.Figure()
    series = {}
    for s_name, s_df in loaded.items():
        cur_c, prev_c = colors[(s_name, "cur")], colors[(s_name, "prev")]
        cur_vals = _monthly_series(s_df, fmap_no_time, cur_yr, measure)
        cur_cum = _cumulate(cur_vals)
        bar = dict(name=f"{s_name} {cur_yr}", marker=dict(color=cur_c), opacity=0.9 if s_name == "Order" else 1.0,
                   offsetgroup=s_name, legendgroup=f"{s_name}{cur_yr}", hovertemplate=f"%{{x}}: %{{y:,.0f}}{unit}")
        fig_m.add_trace(go.Bar(x=month_lbl, y=cur_vals, **bar))
        fig_c.add_trace(go.Bar(x=month_lbl, y=cur_cum, **bar))
        last_i = max((i for i, v in enumerate(cur_cum) if v is not None), default=None)
        if last_i is not None:
            fig_c.add_annotation(x=month_lbl[last_i], y=cur_cum[last_i], text=fmt_val(cur_cum[last_i]), showarrow=False,
                                 yshift=10, xshift=-14 if s_name == "Order" else 14, font=dict(size=10, color="#262626"))
        if prev_yr is not None:
            prev_vals = _monthly_series(s_df, fmap_no_time, prev_yr, measure)
            line = dict(name=f"{s_name} {prev_yr}", mode="lines+markers", line=dict(color=prev_c, width=2.5, dash=SRC_DASH[s_name]),
                        marker=dict(size=6), legendgroup=f"{s_name}{prev_yr}", hovertemplate=f"%{{x}}: %{{y:,.0f}}{unit}")
            fig_m.add_trace(go.Scatter(x=month_lbl, y=prev_vals, **line))
            fig_c.add_trace(go.Scatter(x=month_lbl, y=_cumulate(prev_vals), **line))
            series[s_name] = (cur_vals, prev_vals)
    vs = " vs ".join(loaded)
    for fig, title, ytitle in ((fig_m, f"Monthly {measure_lbl} — {vs}", measure_lbl),
                               (fig_c, f"Cumulative {measure_lbl} (YTD) — {vs}", f"Cumulative {measure_lbl}")):
        fig.update_layout(title=title, height=420, barmode="group", bargap=0.2, font=dict(family="IBM Plex Sans"),
                          title_font=dict(size=12, color="#1F3864"), legend=dict(orientation="h", y=-0.25),
                          yaxis_title=ytitle, hovermode="x unified")
    lc, cc = st.columns(2)
    with lc: st.plotly_chart(fig_m, use_container_width=True)
    with cc: st.plotly_chart(fig_c, use_container_width=True)
    st.caption(f"Bars = {cur_yr}" + (f", lines = {prev_yr}" if prev_yr else "") +
               ". Months after the latest data month are not plotted.")
    return dict(series=series, cur_yr=cur_yr, prev_yr=prev_yr, measure_lbl=measure_lbl, month_lbl=month_lbl, colors=colors)

def _pct(curr, prev):
    if curr is None or prev is None: return None
    g = growth(curr, prev)
    return None if g is None else g * 100

def _pct_cell(curr, prev) -> str:
    g = _pct(curr, prev)
    if g is None: return "—"
    return f"{'▲' if g >= 0 else '▼'} {g:+.1f}%"

def _poly_fit_curve(y_vals: list, max_deg: int = 3):
    """Least-squares polynomial fit over months with data. Returns (x_fine, y_fine, degree, r2) or None."""
    pts = [(i + 1, v) for i, v in enumerate(y_vals) if v is not None]
    if len(pts) < 2: return None
    x = np.array([p[0] for p in pts], dtype=float); y = np.array([p[1] for p in pts], dtype=float)
    deg = min(max_deg, len(pts) - 1)
    coef = np.polyfit(x, y, deg)
    ss_res = float(((y - np.polyval(coef, x)) ** 2).sum()); ss_tot = float(((y - y.mean()) ** 2).sum())
    r2 = 1 - ss_res / ss_tot if ss_tot > 0 else 1.0
    x_fine = np.linspace(x.min(), x.max(), 120)
    return x_fine, np.polyval(coef, x_fine), deg, r2

def render_yoy_trend_chart(series: dict, cur_yr: str, prev_yr: str, measure_lbl: str, month_lbl: list, colors: dict):
    """YTD (cumulative Jan→month) YoY % per month as bars, plus a smooth polynomial fit per source."""
    fig = go.Figure()
    month_x = list(range(1, 13))
    bar_w = 0.8 / max(len(series), 1)   # grouped bars share 1 - bargap of each month slot
    for i_src, (s_name, (cur_vals, prev_vals)) in enumerate(series.items()):
        x_off = -0.4 + bar_w * (i_src + 0.5)   # centre of this source's bar within the group
        ytd = [_pct(c, p) if c is not None else None for c, p in zip(_cumulate(cur_vals), _cumulate(prev_vals))]
        fig.add_trace(go.Bar(
            x=month_x, y=ytd, name=f"{s_name} YTD YoY %", marker_color=colors[(s_name, "cur")],
            opacity=0.9 if s_name == "Order" else 1.0, offsetgroup=s_name, customdata=month_lbl,
            text=[f"{v:+.1f}%" if v is not None else "" for v in ytd], textposition="outside", textfont=dict(size=10),
            hovertemplate="%{customdata}: %{y:+.1f}%"))
        fit = _poly_fit_curve(ytd)
        if fit:
            xf, yf, deg, r2 = fit
            deg_name = {1: "linear", 2: "quadratic", 3: "cubic"}.get(deg, f"deg {deg}")
            fig.add_trace(go.Scatter(
                x=xf + x_off, y=yf, mode="lines", name=f"{s_name} trend ({deg_name} fit, R²={r2:.2f})",
                line=dict(color=colors[(s_name, "prev")], width=3, dash=SRC_DASH[s_name]),
                hoverinfo="skip"))
    fig.add_hline(y=0, line_color="#404040", line_width=1.2)
    fig.update_layout(title=f"YTD YoY % — {cur_yr} vs {prev_yr} ({measure_lbl})", height=450, barmode="group",
                      bargap=0.2, font=dict(family="IBM Plex Sans"), title_font=dict(size=12, color="#1F3864"),
                      legend=dict(orientation="h", y=-0.2), yaxis=dict(title="YTD YoY %", ticksuffix="%", zeroline=False),
                      xaxis=dict(tickmode="array", tickvals=month_x, ticktext=month_lbl, range=[0.4, 12.6]),
                      hovermode="x unified")
    st.plotly_chart(fig, use_container_width=True)
    st.caption("Bars = cumulative Jan→month vs the same months last year. Curves = least-squares polynomial fit of the bars "
               "(cubic, or lower when few months are available). Above 0 = growth, below 0 = decline.")

def render_yoy_trend_table(series: dict, cur_yr: str, prev_yr: str, measure_lbl: str, month_lbl: list):
    """Month-by-month table: values for both years and cumulative (YTD) YoY %."""
    rows = []
    for s_name, (cur_vals, prev_vals) in series.items():
        n = max((i + 1 for i, v in enumerate(cur_vals) if v is not None), default=0)
        cur_cum, prev_cum = _cumulate(cur_vals), _cumulate(prev_vals)
        cur_tot = sum(v for v in cur_vals[:n] if v is not None)
        prev_tot = sum(v for v in prev_vals[:n] if v is not None)   # same months only (like-for-like)
        tot_col = f"Total M1–{n}" if n < 12 else "Total"
        cells = lambda vals: [fmt_val(v) if v is not None else "—" for v in vals]
        rows += [
            {"Source": s_name, "Row": cur_yr,         **dict(zip(month_lbl, cells(cur_vals))),  tot_col: fmt_val(cur_tot)},
            {"Source": s_name, "Row": prev_yr,        **dict(zip(month_lbl, cells(prev_vals))), tot_col: fmt_val(prev_tot)},
            {"Source": s_name, "Row": "YTD YoY %",    **dict(zip(month_lbl, [_pct_cell(c, p) if c is not None else "—" for c, p in zip(cur_cum, prev_cum)])),
             tot_col: _pct_cell(cur_tot, prev_tot)},
        ]
    tbl = pd.DataFrame(rows).fillna("—")

    def _color(v):
        if isinstance(v, str) and v.startswith("▲"): return "color:#1F3864;font-weight:700"
        if isinstance(v, str) and v.startswith("▼"): return "color:#D55E00;font-weight:700"
        return ""
    def _row_bg(r):
        bg = "#EAF1FA" if r["Row"] == "YTD YoY %" else ""
        return [f"background-color:{bg}" if bg else "" for _ in r]
    styled = tbl.style.apply(_row_bg, axis=1).map(_color)
    st.dataframe(styled, use_container_width=True, hide_index=True, height=38 * len(tbl) + 40)
    st.caption("YTD YoY % = cumulative Jan→month vs the same months last year. ▲ growth / ▼ decline.")

def _get_avail_years(active_df):
    all_ym = active_df["Year-Month"].replace("", pd.NA).dropna()
    all_ym = all_ym[all_ym.str.len() == 6]
    if all_ym.empty: return []
    return sorted(active_df["Year"].replace("", pd.NA).dropna().unique().tolist())

st.markdown(f"#### 📈 {_vs_title} — Monthly & Cumulative")
_yoy_ctx = render_order_sales_trend(_src_dfs, fmap_no_time, yr_sel)

if _yoy_ctx and _yoy_ctx["series"]:
    with st.expander(f"📋 YTD YoY Trend — {_yoy_ctx['cur_yr']} vs {_yoy_ctx['prev_yr']} ({_yoy_ctx['measure_lbl']})", expanded=True):
        _yt_chart, _yt_table = st.tabs(["📈 Chart", "📋 Table"])
        with _yt_chart:
            render_yoy_trend_chart(**_yoy_ctx)
        with _yt_table:
            render_yoy_trend_table(**{k: v for k, v in _yoy_ctx.items() if k != "colors"})
st.markdown("---")

def render(df, title, rename=None, drop=None):
    st.markdown(f'<h4>{title}</h4>', unsafe_allow_html=True)
    if df is None or df.empty: st.caption("— No data —"); return
    d = df.copy()
    if drop: d = d.drop(columns=[c for c in drop if c in d.columns])
    if rename: d = d.rename(columns=rename)
    if "Value (EUR)" in d.columns: d["Value (EUR)"] = d["Value (EUR)"].apply(fmt_val)
    if "QTY" in d.columns: d["QTY"] = d["QTY"].apply(lambda x: f"{x:,.0f}")
    st.dataframe(d, use_container_width=True, hide_index=True, height=min(38 * len(d) + 40, 520))

def topn_choice(tab_key: str, default=20):
    """'Show Top' selector shared by every source in a tab."""
    c1, _ = st.columns([1, 5])
    with c1:
        return st.selectbox("Show Top", TOPN_OPTIONS, index=TOPN_OPTIONS.index(default), key=f"topn_tbl_{tab_key}")

def apply_topn(table: pd.DataFrame, choice):
    """Return (table limited to N rows, title prefix like 'TOP 20' / 'ALL 19')."""
    total = 0 if table is None or table.empty else len(table)
    n = total if choice == "All" else min(choice, total)
    capped = choice == "All" and total >= TABLE_CAP
    head = table.head(n) if total else table
    return head, (f"ALL {n}" if (choice == "All" or n == total) and not capped else f"TOP {n}")

def _src_title(s: str, text: str) -> str:
    return f'<span class="source-badge source-{s.lower()}">{s.upper()}</span>&nbsp; {text}'

MERGE_COLS = ["Value (EUR)", "QTY", "% Total", "YoY %", "QoQ %", "MoM %"]
SHARE_COLS = ("% Total", "% of Series")
GROWTH_COLS = ("YoY %", "QoQ %", "MoM %")

def merge_source_tables(tbls: dict, choice, key_cols=("Name",), attr_cols=(), metric_cols=MERGE_COLS) -> tuple:
    """One row per item with Order / Sales metric columns side by side, ranked by Order + Sales value.
    key_cols identify a row; attr_cols (e.g. Parent / Zone) are taken from whichever source has them."""
    srcs = [s for s, t in tbls.items() if t is not None and not t.empty]
    if not srcs: return pd.DataFrame(), "TOP 0"
    key_cols = list(key_cols)
    parts, attrs = [], []
    for s in srcs:
        t = tbls[s].set_index(key_cols)
        mc = [c for c in metric_cols if c in t.columns]
        p = t[mc].copy()
        p.columns = [f"{s} {c}" for c in mc]
        parts.append(p)
        ac = [c for c in attr_cols if c in t.columns]
        if ac: attrs.append(t[ac])
    m = pd.concat(parts, axis=1)
    if attrs:
        att = attrs[0]
        for x in attrs[1:]: att = att.combine_first(x)
        m = att.reindex(m.index).join(m)
    for s in srcs:
        for c in metric_cols:
            col = f"{s} {c}"
            if col not in m.columns: continue
            if c in ("Value (EUR)", "QTY"): m[col] = m[col].fillna(0.0)
            elif m[col].dtype == object or str(m[col].dtype) in ("str", "string"): m[col] = m[col].fillna("—")
    m = m.loc[m[[f"{s} Value (EUR)" for s in srcs]].sum(axis=1).sort_values(ascending=False).index]
    head, top_lbl = apply_topn(m.reset_index(), choice)
    head.insert(0, "Rank", range(1, len(head) + 1))
    if {"Order", "Sales"} <= set(srcs):
        o, s_ = head["Order Value (EUR)"], head["Sales Value (EUR)"]
        head["Book-to-Bill"] = [f"{x / y:.2f}" if abs(y) >= MIN_BASE else "—" for x, y in zip(o, s_)]
    # Columns grouped by metric with Order next to Sales; Book-to-Bill right after the values
    order_cols = ["Rank"] + key_cols + [c for c in attr_cols if c in head.columns]
    for c in metric_cols:
        order_cols += [f"{s} {c}" for s in srcs if f"{s} {c}" in head.columns]
        if c == "Value (EUR)" and "Book-to-Bill" in head.columns: order_cols.append("Book-to-Bill")
    return head[order_cols], top_lbl

def render_merged_table(head: pd.DataFrame, title: str, rename=None, drop=None, prep=None):
    st.markdown(f"<h4>{title}</h4>", unsafe_allow_html=True)
    if head is None or head.empty: st.caption("— No data —"); return
    d = head.copy()
    if drop: d = d.drop(columns=[c for c in drop if c in d.columns])
    if prep: d = prep(d)
    if rename: d = d.rename(columns=rename)
    for c in d.columns:
        if c.endswith("Value (EUR)"): d[c] = d[c].apply(fmt_val)
        elif c.endswith(" QTY"): d[c] = d[c].apply(lambda x: f"{x:,.0f}")
        elif c.endswith(SHARE_COLS) and pd.api.types.is_numeric_dtype(d[c]):
            d[c] = d[c].apply(lambda v: "—" if pd.isna(v) else f"{v:.1f}%")
        elif c.endswith(GROWTH_COLS) and pd.api.types.is_numeric_dtype(d[c]):
            d[c] = d[c].apply(_growth_cell)
    growth_cols = [c for c in d.columns if c.endswith(GROWTH_COLS)]
    def _color(v):
        if isinstance(v, str) and v[:1] in ("+", "▲"): return "color:#1F3864;font-weight:700"
        if isinstance(v, str) and v[:1] in ("-", "▼"): return "color:#D55E00;font-weight:700"
        return ""
    def _src_bg(col):
        bg = "#EAF1FA" if col.name.startswith("Order ") else ("#FDF1E8" if col.name.startswith("Sales ") else "")
        return [f"background-color:{bg}" if bg else "" for _ in col]
    styled = d.style.apply(_src_bg, axis=0).map(_color, subset=growth_cols)
    st.dataframe(styled, use_container_width=True, hide_index=True, height=min(38 * len(d) + 40, 520))
    st.caption("Ranked by Order + Sales value. Light blue columns = Order, light orange = Sales. "
               "Book-to-Bill = Order ÷ Sales (above 1.00 → more orders booked than shipped/invoiced).")

def render_rank_tab(tab_key: str, table_key: str, dim_col: str, title_word: str, rename: dict,
                    drop=None, prep=None, chart_label=None, default=20, key_cols=("Name",), attr_cols=("Parent",)):
    """One ranking tab: shared Top N; one merged Order + Sales table (or a single-source table), then charts / YoY breakdown per source."""
    choice = topn_choice(tab_key, default)
    heads = {s: apply_topn(TABLES[s][table_key] if TABLES[s] else None, choice)[0] for s in SOURCES}
    if len(SOURCES) > 1:
        tbls = {s: TABLES[s][table_key] if TABLES[s] else None for s in SOURCES}
        merged, top_lbl = merge_source_tables(tbls, choice, key_cols=key_cols, attr_cols=attr_cols)
        render_merged_table(merged, f"{_badges(SOURCES)}&nbsp; >> {top_lbl} {title_word}", rename=rename, drop=drop, prep=prep)
    else:
        s = SOURCES[0]
        head, top_lbl = apply_topn(TABLES[s][table_key] if TABLES[s] else None, choice)
        shown = prep(head) if (prep and head is not None and not head.empty) else head
        render(shown, _src_title(s, f">> {top_lbl} {title_word}"), rename=rename, drop=drop)
    if choice == "All" and any(h is not None and len(h) >= TABLE_CAP for h in heads.values()):
        st.caption(f"Showing the top {TABLE_CAP} (maximum).")
    if chart_label:
        for s in SOURCES:
            h = heads[s] if heads[s] is not None else pd.DataFrame()
            render_tab_charts(PERIODS[s]["curr"], h, "Name", dim_col, f"{tab_key}_{s}", f"{chart_label} ({s})",
                              max_n=len(h), src_name=s)
        for s in SOURCES:
            render_yoy_breakdown(PERIODS[s]["curr"], SRC_DFS[s], fmap_no_time, dim_col, f"{tab_key}_{s}", yr_sel, f"({s})", src_name=s)

# ─────────────────────────────────────────────────────────────────────────────
# PRODUCT NAME SERIES — Series × Country performance, heatmap, world map
# ─────────────────────────────────────────────────────────────────────────────
SERIES_LEVELS = {"Series (e.g. LXM18**)": SERIES_COL, "Sub-Series (e.g. LXM18P**)": SUBSERIES_COL}

def _series_key(d: pd.DataFrame, level_col: str) -> pd.Series:
    """Series label per row; at sub-series level, rows without a sub-series fall back to their series."""
    if level_col == SUBSERIES_COL:
        return d[SUBSERIES_COL].where(d[SUBSERIES_COL] != "", d[SERIES_COL])
    return d[SERIES_COL]

def _series_country_agg(d: pd.DataFrame, level_col: str) -> pd.DataFrame:
    if d is None or d.empty:
        return pd.DataFrame(columns=["Value (EUR)", "Quantity"])
    key = _series_key(d, level_col).rename("Series")
    g = d.groupby([key, d["Country"]])[["Value (EUR)", "Quantity"]].sum()
    return g[g.index.get_level_values(0) != ""]

def series_country_table(P: dict, level_col: str, cap: int = TABLE_CAP) -> pd.DataFrame:
    """Series × Country ranking with growth vs prior periods (numeric % columns)."""
    cur = _series_country_agg(P["curr"], level_col)
    if cur.empty: return pd.DataFrame()
    total = cur["Value (EUR)"].sum()
    top = cur.sort_values("Value (EUR)", ascending=False).head(cap)
    def other(key, flag=True):
        if not flag: return pd.Series(np.nan, index=top.index)
        a = _series_country_agg(P[key], level_col)
        return a["Value (EUR)"].reindex(top.index).fillna(0.0) if not a.empty else pd.Series(0.0, index=top.index)
    def pct(c, p): return ((c - p) / p.abs() * 100).where(p.abs() >= MIN_BASE)
    py = other("prev_y", P["yoy"]); cq, pq = other("curr_q", P["qoq"]), other("prev_q", P["qoq"])
    cm, pm = other("curr_m", P["mom"]), other("prev_m", P["mom"])
    zone = P["curr"].groupby("Country")["Zone"].first()
    series_tot = cur.groupby(level=0)["Value (EUR)"].sum()
    s_idx, c_idx = top.index.get_level_values(0), top.index.get_level_values(1)
    return pd.DataFrame({
        "Rank": range(1, len(top) + 1),
        "Series": s_idx, "Country": c_idx, "Zone": c_idx.map(zone),
        "Value (EUR)": top["Value (EUR)"].values, "QTY": top["Quantity"].values,
        "% Total": (top["Value (EUR)"] / total * 100).values if total else np.nan,
        "% of Series": (top["Value (EUR)"].values / series_tot.reindex(s_idx).values * 100),
        "YoY %": pct(top["Value (EUR)"], py).values,
        "QoQ %": pct(cq, pq).values, "MoM %": pct(cm, pm).values,
    })

def _growth_cell(v) -> str:
    if v is None or pd.isna(v): return "—"
    return f"{'▲' if v >= 0 else '▼'} {v:+.1f}%"

def render_growth_table(df: pd.DataFrame, title: str, growth_cols=("YoY %", "QoQ %", "MoM %")):
    st.markdown(f"<h4>{title}</h4>", unsafe_allow_html=True)
    if df is None or df.empty: st.caption("— No data —"); return
    d = df.copy()
    d["Value (EUR)"] = d["Value (EUR)"].apply(fmt_val)
    d["QTY"] = d["QTY"].apply(lambda x: f"{x:,.0f}")
    for c in ("% Total", "% of Series"):
        if c in d.columns: d[c] = d[c].apply(lambda v: "—" if pd.isna(v) else f"{v:.1f}%")
    for c in growth_cols:
        if c in d.columns: d[c] = d[c].apply(_growth_cell)
    def _color(v):
        if isinstance(v, str) and v.startswith("▲"): return "color:#1F3864;font-weight:700"
        if isinstance(v, str) and v.startswith("▼"): return "color:#D55E00;font-weight:700"
        return ""
    st.dataframe(d.style.map(_color, subset=[c for c in growth_cols if c in d.columns]),
                 use_container_width=True, hide_index=True, height=min(38 * len(d) + 40, 520))

@st.cache_data(show_spinner=False)
def _iso3_map(names: tuple) -> dict:
    """Country name → ISO-3 code (pycountry; manual overrides for names it can't resolve)."""
    manual = {"Hong Kong SAR, China": "HKG"}
    try:
        import pycountry
    except ImportError:
        return {}
    out = {}
    for n in names:
        if n in manual: out[n] = manual[n]; continue
        try:
            out[n] = pycountry.countries.lookup(n).alpha_3
        except LookupError:
            try: out[n] = pycountry.countries.search_fuzzy(n)[0].alpha_3
            except LookupError: pass
    return out

def _yoy_by(d_cur: pd.DataFrame, d_prev: pd.DataFrame, keys: list) -> pd.DataFrame:
    c = d_cur.groupby(keys)["Value (EUR)"].sum() if not d_cur.empty else pd.Series(dtype=float)
    p = d_prev.groupby(keys)["Value (EUR)"].sum() if not d_prev.empty else pd.Series(dtype=float)
    out = pd.DataFrame({"Value": c, "Prev": p}).fillna(0.0)
    out["YoY %"] = ((out["Value"] - out["Prev"]) / out["Prev"].abs() * 100).where(out["Prev"].abs() >= MIN_BASE)
    return out

def render_series_heatmap(s: str, P: dict, level_col: str, metric: str, n_series: int, n_ctry: int):
    cur = P["curr"]
    if cur.empty: st.caption(f"{s}: no data."); return
    key = _series_key(cur, level_col)
    top_series = cur.groupby(key)["Value (EUR)"].sum().drop("", errors="ignore").nlargest(n_series).index.tolist()
    top_ctry = cur.groupby("Country")["Value (EUR)"].sum().nlargest(n_ctry).index.tolist()
    cur_s = cur.assign(Series=key)
    prev = P["prev_y"]
    prev_s = prev.assign(Series=_series_key(prev, level_col)) if not prev.empty else prev
    g = _yoy_by(cur_s, prev_s, ["Series", "Country"])
    g = g[g.index.get_level_values(0).isin(top_series) & g.index.get_level_values(1).isin(top_ctry)]
    col = "YoY %" if metric == "YoY %" else "Value"
    z = g[col].unstack("Country").reindex(index=top_series, columns=top_ctry)
    if metric == "YoY %":
        txt = z.map(lambda v: "" if pd.isna(v) else f"{v:+.0f}%")
        lim = float(np.nanpercentile(np.abs(z.values), 90)) if np.isfinite(z.values).any() else 100.0
        lim = max(10.0, min(lim, 200.0))
        hm = go.Heatmap(z=z.values, x=top_ctry, y=top_series, colorscale=_theme_scale("YoY %"), zmid=0, zmin=-lim, zmax=lim,
                        text=txt.values, texttemplate="%{text}", textfont=dict(size=9), xgap=1, ygap=1,
                        colorbar=dict(title="YoY %", ticksuffix="%"),
                        hovertemplate="%{y} · %{x}<br>YoY %{z:+.1f}%<extra></extra>")
    else:
        txt = z.map(lambda v: "" if pd.isna(v) or v == 0 else fmt_val(v))
        hm = go.Heatmap(z=z.values, x=top_ctry, y=top_series, colorscale=_theme_scale("Value (EUR)"), text=txt.values,
                        texttemplate="%{text}", textfont=dict(size=9), xgap=1, ygap=1, colorbar=dict(title="EUR"),
                        hovertemplate="%{y} · %{x}<br>%{z:,.0f} EUR<extra></extra>")
    fig = go.Figure(hm)
    fig.update_layout(title=f"{s} — {metric} by Series × Country (top {len(top_series)} series × top {len(top_ctry)} countries)",
                      height=max(420, 26 * len(top_series) + 200), font=dict(family="IBM Plex Sans"),
                      title_font=dict(size=12, color="#1F3864"), xaxis=dict(tickangle=-40, automargin=True),
                      yaxis=dict(autorange="reversed", automargin=True, tickfont=dict(size=11)),
                      margin=dict(t=50, l=110, r=10, b=10))
    st.plotly_chart(fig, use_container_width=True)

def render_country_map(s: str, P: dict, metric: str, scope_lbl: str, colorscale=None):
    """Choropleth of the current (sidebar-filtered) data by country, coloured by Value or YoY %."""
    cur, prev = P["curr"], P["prev_y"]
    if cur.empty: st.caption(f"{s}: no data."); return
    g = _yoy_by(cur, prev, ["Country"]).reset_index().rename(columns={"index": "Country"})
    g = g[g["Value"] != 0]
    if g.empty: st.caption(f"{s}: no data for the current filters."); return
    iso = _iso3_map(tuple(sorted(g["Country"].unique())))
    if iso:
        g["ISO3"] = g["Country"].map(iso)
        unmapped = g.loc[g["ISO3"].isna(), "Country"].tolist()
        g = g.dropna(subset=["ISO3"])
        loc_kw = dict(locations=g["ISO3"], locationmode="ISO-3")
    else:
        unmapped = []
        loc_kw = dict(locations=g["Country"], locationmode="country names")
    hover = [f"<b>{c}</b><br>Value: {fmt_val(v)} EUR<br>YoY: {_growth_cell(y)}"
             for c, v, y in zip(g["Country"], g["Value"], g["YoY %"])]
    if metric == "YoY %":
        z = g["YoY %"]
        lim = max(10.0, min(float(np.nanpercentile(z.abs(), 90)) if z.notna().any() else 100.0, 200.0))
        ch = go.Choropleth(z=z, colorscale=colorscale or _theme_scale("YoY %"), zmid=0, zmin=-lim, zmax=lim,
                           colorbar=dict(title="YoY %", ticksuffix="%"), text=hover, hoverinfo="text", **loc_kw)
    else:
        ch = go.Choropleth(z=g["Value"], colorscale=colorscale or _theme_scale("Value (EUR)"), colorbar=dict(title="EUR"),
                           text=hover, hoverinfo="text", **loc_kw)
    ch.update(marker_line_color="#7F7F7F", marker_line_width=0.4)
    fig = go.Figure(ch)
    fig.update_geos(showcountries=True, countrycolor="#BFBFBF", showframe=False, projection_type="natural earth",
                    showland=True, landcolor="#F2F2F2")
    fig.update_layout(title=f"{s} — {metric} by Country · {scope_lbl}", height=430, margin=dict(t=50, l=0, r=0, b=0),
                      font=dict(family="IBM Plex Sans"), title_font=dict(size=12, color="#1F3864"))
    st.plotly_chart(fig, use_container_width=True)
    if unmapped:
        st.caption("Not shown on map (no single country): " + ", ".join(unmapped))

def render_series_tab():
    c1, c2 = st.columns([2, 5])
    with c1: level_lbl = st.radio("Level", list(SERIES_LEVELS), horizontal=False, key="ser_level")
    level_col = SERIES_LEVELS[level_lbl]
    with c2: st.caption("Each row = one series in one country, so you can see where a series performs well and where it needs support. "
                        "**% of Series** = that country's share of the series total.")
    choice = topn_choice("series", default=20)
    ser_tbls = {s: series_country_table(PERIODS[s], level_col) for s in SOURCES}
    if len(SOURCES) > 1:
        merged, top_lbl = merge_source_tables(
            ser_tbls, choice, key_cols=("Series", "Country"), attr_cols=("Zone",),
            metric_cols=["Value (EUR)", "QTY", "% Total", "% of Series", "YoY %", "QoQ %", "MoM %"])
        render_merged_table(merged, f"{_badges(SOURCES)}&nbsp; >> {top_lbl} SERIES × COUNTRY")
    else:
        s = SOURCES[0]
        head, top_lbl = apply_topn(ser_tbls[s], choice)
        render_growth_table(head, _src_title(s, f">> {top_lbl} SERIES × COUNTRY"))

    with st.expander("🔥 Heatmap — Series × Country", expanded=True):
        h1, h2, h3 = st.columns([2, 2, 2])
        with h1: hm_metric = st.radio("Colour by", ["YoY %", "Value (EUR)"], horizontal=True, key="ser_hm_metric")
        with h2: n_series = st.slider("Series (rows)", 5, 40, 15, key="ser_hm_rows")
        with h3: n_ctry = st.slider("Countries (columns)", 5, 40, 15, key="ser_hm_cols")
        st.caption("Colours follow the 🎨 Colour theme chosen above the world map on the main page. "
                   "YoY %: theme colour = growth, contrasting colour = decline; Value: darker = higher; blank = no data.")
        for s in SOURCES:
            render_series_heatmap(s, PERIODS[s], level_col, hm_metric, n_series, n_ctry)

def _filter_scope(fmap: dict) -> str:
    """Short text of the active product / geography filters, e.g. 'Series: LXM18** · Zone: East Asia'."""
    short = {"Product Name Series": "Series", "Strategic Product Family": "SPF", "Commercial Reference": "Comm Ref"}
    parts = []
    for k, v in fmap.items():
        if v and k not in ("Year", "Month"):
            vals = ", ".join(map(str, v[:3])) + (f" +{len(v) - 3}" if len(v) > 3 else "")
            parts.append(f"{short.get(k, k)}: {vals}")
    return " · ".join(parts) if parts else "all products, all countries"

HEAT_THEMES = {
    # name: (Value light → dark, YoY [decline, 0 %, growth]) — none pairs red with green (colour-blind safe)
    "Navy (default)": (["#EAF1FA", "#9DC3E6", "#2E75B6", "#1F3864"], ["#D55E00", "#F7F7F7", "#1F3864"]),
    "Blue":           (["#F7FBFF", "#C6DBEF", "#6BAED6", "#2171B5", "#08306B"], ["#B2182B", "#F7F7F7", "#2166AC"]),
    "Teal":           (["#F0F9F8", "#A6DCD2", "#35978F", "#01665E", "#003C30"], ["#8C510A", "#F5F5F5", "#01665E"]),
    "Purple":         (["#FCFBFD", "#DADAEB", "#9E9AC8", "#6A51A3", "#3F007D"], ["#E66101", "#F7F7F7", "#5E3C99"]),
    "Orange":         (["#FFF5EB", "#FDD0A2", "#FD8D3C", "#D94801", "#7F2704"], ["#2166AC", "#F7F7F7", "#B35806"]),
    "Grey":           (["#F7F7F7", "#CCCCCC", "#969696", "#525252", "#252525"], ["#D55E00", "#F7F7F7", "#252525"]),
    "Viridis":        (["#FDE725", "#5EC962", "#21918C", "#3B528B", "#440154"], ["#E66101", "#F7F7F7", "#440154"]),
}

def _theme_scale(metric: str) -> list:
    """Plotly colour scale for the chosen theme: sequential (light → dark) for Value, diverging for YoY %."""
    seq, div = HEAT_THEMES[st.session_state.get("heat_theme", "Navy (default)")]
    stops = div if metric == "YoY %" else seq
    return [[i / (len(stops) - 1), c] for i, c in enumerate(stops)]

def _theme_preview(metric: str) -> str:
    cols = ", ".join(c for _, c in _theme_scale(metric))
    lo, hi = ("Decline", "Growth") if metric == "YoY %" else ("Less", "More")
    return (f"<div style='display:flex;align-items:center;gap:.4rem;font-size:.72rem;color:#404040'>{lo}"
            f"<div style='flex:1;height:10px;border-radius:3px;background:linear-gradient(90deg, {cols})'></div>{hi}</div>")

def render_overview_map():
    m1, m2, m3 = st.columns([4.5, 2, 1.8])
    with m1:
        st.markdown(f"#### 🗺️ {' vs '.join(SOURCES)} — by Country")
        st.caption("Follows the sidebar filters — e.g. pick a Product Name Series, PLC or Family in the sidebar and "
                   "press ▶ UPDATE ALL TABLES to see where it performs well or needs support. Hover a country for details.")
    with m2:
        metric = st.radio("Colour by", ["Value (EUR)", "YoY %"], horizontal=True, key="main_map_metric")
    with m3:
        st.selectbox("🎨 Colour theme", list(HEAT_THEMES), key="heat_theme")
        st.markdown(_theme_preview(metric), unsafe_allow_html=True)
    scope = _filter_scope(fmap)
    scale = _theme_scale(metric)
    cols = st.columns(len(SOURCES))
    for col, s in zip(cols, SOURCES):
        with col: render_country_map(s, PERIODS[s], metric, scope, scale)
    if metric == "YoY %":
        st.caption("Colour scale centred on 0% (decline ↔ growth vs the same period last year); grey = no data. "
                   f"Comparison period: {_notes_text({'YoY': PERIODS[SOURCES[0]]['notes'].get('YoY', '—')})}")
    else:
        st.caption("Darker = higher value; grey = no data.")
    st.markdown("---")

with _map_slot:
    render_overview_map()

# ─────────────────────────────────────────────────────────────────────────────
# TABS OVERVIEW & DELEGATION
# ─────────────────────────────────────────────────────────────────────────────
tab0, tab1, tab2, tab3, tab4, tab_ser, tab5, tab6, tab7 = st.tabs([
    "🎯 TARGET & FORECAST", "📍 ZONE", "🌍 COUNTRIES", "📦 PRODUCT LINE CODE",
    "🏢 FAMILIES", "🧬 PRODUCT NAME SERIES", "🔖 COMM REF CODES", "🏷️ COMM REFS", "💶 PRICE ANALYSIS",
])

def render_yoy_breakdown(df_curr, active_df, fmap_no_time, dim_col, tab_key, yr_sel, label, src_name: str = ""):
    with st.expander(f"📅 YoY Monthly Breakdown — {src_name}" if src_name else "📅 YoY Monthly Breakdown", expanded=False):
        _render_yoy_breakdown(df_curr, active_df, fmap_no_time, dim_col, tab_key, yr_sel, label)

def _render_yoy_breakdown(df_curr: pd.DataFrame, active_df: pd.DataFrame, fmap_no_time: dict, dim_col: str, tab_key: str, yr_sel: list, label: str):
    avail_years = _get_avail_years(active_df)
    if not avail_years: st.caption("No Year-Month data available."); return

    default_cur = yr_sel[0] if yr_sel else avail_years[-1]
    if default_cur not in avail_years: default_cur = avail_years[-1]
    yc1, yc2, yc3 = st.columns([2, 2, 3])
    with yc1: cur_yr_str = st.selectbox("Compare Year (current)", avail_years, index=avail_years.index(default_cur), key=f"bd_cur_{tab_key}")
    with yc2:
        prev_options = [y for y in avail_years if y < cur_yr_str]
        if not prev_options: st.caption("No prior year available."); return
        prev_yr_str = st.selectbox("vs Prior Year", prev_options, index=len(prev_options)-1, key=f"bd_prev_{tab_key}")
    df_cy = apply_filters(active_df, {**fmap_no_time, "Year": [cur_yr_str]})
    df_py = apply_filters(active_df, {**fmap_no_time, "Year": [prev_yr_str]})
    if df_cy.empty and df_py.empty: st.caption("No data for comparison."); return

    if not df_cy.empty and dim_col in df_cy.columns:
        all_items = (df_cy.groupby(dim_col)["Value (EUR)"].sum().sort_values(ascending=False).index.tolist())
    else: all_items = []
    if not all_items: st.caption(f"No data for '{dim_col}'."); return
    default_items = all_items[:min(10, len(all_items))]
    commit_key = f"yoy_bd_committed_{tab_key}"

    fc1, fc2 = st.columns([4, 1])
    with fc1: sel_items = st.multiselect(f"Select {dim_col}s to compare", options=all_items, default=default_items, key=f"yoy_bd_sel_{tab_key}", placeholder=f"Choose {dim_col}s…")
    with fc2:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("▶ Apply", key=f"yoy_bd_apply_{tab_key}", use_container_width=True, type="primary"):
            st.session_state[commit_key] = sel_items if sel_items else default_items
            st.rerun()
    top_items = st.session_state.get(commit_key, default_items) or default_items

    month_names = {1:"Jan",2:"Feb",3:"Mar",4:"Apr",5:"May",6:"Jun", 7:"Jul",8:"Aug",9:"Sep",10:"Oct",11:"Nov",12:"Dec"}
    def _agg(df, yr_str):
        if df.empty or dim_col not in df.columns: return pd.DataFrame()
        d = df[df[dim_col].isin(top_items)].copy()
        d = d[d["Month"].replace("", pd.NA).notna()]
        if d.empty: return pd.DataFrame()
        g = d.groupby([dim_col, "Month"], as_index=False).agg(Value=("Value (EUR)", "sum"), Quantity=("Quantity", "sum"))
        g["Month_num"] = g["Month"].astype(int); g["Month_label"] = g["Month_num"].map(month_names); g["Year"] = yr_str; g["Series"] = g[dim_col] + f" ({yr_str})"
        return g

    cy_agg, py_agg = _agg(df_cy, cur_yr_str), _agg(df_py, prev_yr_str)
    combined = pd.concat([py_agg, cy_agg], ignore_index=True)
    if combined.empty: st.caption("No monthly data available."); return

    n = len(top_items)
    base_colors = CHART_COLORS * ((n // len(CHART_COLORS)) + 1)
    color_map = {}
    for i, item in enumerate(top_items):
        color_map[f"{item} ({cur_yr_str})"] = base_colors[i]
        color_map[f"{item} ({prev_yr_str})"] = base_colors[i]

    cat_order = {"Month_label": [month_names[m] for m in range(1, 13)], "Series": [f"{it} ({y})" for it in top_items for y in [prev_yr_str, cur_yr_str]]}
    chart_df = combined.sort_values(["Month_num", dim_col, "Year"])

    def _make_bar(y_col, y_title, title_prefix):
        fig = px.bar(chart_df, x="Month_label", y=y_col, color="Series", barmode="group", title=f"{title_prefix} by {dim_col} — {cur_yr_str} vs {prev_yr_str} {label}", color_discrete_map=color_map, category_orders=cat_order, text_auto=".2s")
        for trace in fig.data: trace.marker.opacity = 0.95 if f"({prev_yr_str})" not in trace.name else 0.4
        fig.update_xaxes(title="Month"); fig.update_yaxes(title=y_title)
        fig.update_layout(height=max(420, 50*n), font=dict(family="IBM Plex Sans"), title_font=dict(size=13, color="#1F3864"), legend=dict(orientation="h", y=-0.35), bargap=0.15)
        return fig
    st.plotly_chart(_make_bar("Value", "Value (EUR)", "Monthly Value"), use_container_width=True)
    st.plotly_chart(_make_bar("Quantity", "Quantity", "Monthly Quantity"), use_container_width=True)


def render_target_tab(active_df: pd.DataFrame, fmap_no_time: dict, kp: str = ""):
    st.markdown("#### 🎯 Performance Target & Forecast")
    st.caption("透過 PLC 設定成長目標、追蹤 YTD 達成狀況，並推算後續每個月的所需目標量。")
    avail_years = _get_avail_years(active_df)
    if not avail_years: st.warning("未載入任何有效數據。"); return
    month_names = {1:"Jan",2:"Feb",3:"Mar",4:"Apr",5:"May",6:"Jun", 7:"Jul",8:"Aug",9:"Sep",10:"Oct",11:"Nov",12:"Dec"}

    with st.expander("⚙️ Section 1 — Target Setup", expanded=True):
    
        # 建立設定表單與右側進度小工具的左右版面
        setup_col, vsd_col = st.columns([5, 2])
    
        with setup_col:
            sc1, sc2 = st.columns(2)
            with sc1: target_year = st.selectbox("目標規劃年份 (Target Year)", avail_years, index=len(avail_years)-1, key=f"{kp}tgt_yr")
            with sc2:
                base_options = {"僅參考去年業績 (Prior Year only)": "py", "僅參考前年業績 (Year before prior)": "ppy", "前兩年平均業績 (2-Year Average)": "avg2", "權重自訂平均 (Weighted Average)": "weighted"}
                base_choice = st.selectbox("計算基礎 (Target Base)", list(base_options.keys()), key=f"{kp}tgt_base")
                base_mode = base_options[base_choice]
            
            py_yr = str(int(target_year) - 1); ppy_yr = str(int(target_year) - 2)
            if base_mode == "weighted":
                wt_c1, wt_c2 = st.columns(2)
                with wt_c1: w_py = st.slider(f"{py_yr} 業績權重 %", 0, 100, 60, key=f"{kp}tgt_w_py") / 100
                with wt_c2: w_ppy = st.slider(f"{ppy_yr} 業績權重 %", 0, 100, 40, key=f"{kp}tgt_w_ppy") / 100
            else: w_py, w_ppy = 1.0, 0.0

            st.markdown("##### 📦 批次套用整體成長率")
            st.caption("設定基礎成長率後按「批次套用」，下方各 PLC 微調值將歸零（代表與整體成長率相同）。")
            c_all1, c_all2 = st.columns([3, 1])
            with c_all1:
                overall_growth = st.number_input(
                    "整體成長率 % (所有 PLC 的基準)", min_value=-100, max_value=500,
                    value=int(st.session_state.get(f"{kp}_overall_growth", 10)),
                    step=1, key=f"{kp}tgt_growth"
                )
            with c_all2:
                st.markdown("<br>", unsafe_allow_html=True)
                if st.button("▶ 批次套用", use_container_width=True, type="primary", key=f"{kp}tgt_apply_btn"):
                    st.session_state[f"{kp}_overall_growth"] = overall_growth
                    st.session_state[f"{kp}_apply_all"] = overall_growth
                    st.rerun()

        df_py_all  = apply_filters(active_df, {**fmap_no_time, "Year": [py_yr]})
        df_ppy_all = apply_filters(active_df, {**fmap_no_time, "Year": [ppy_yr]})
        df_ty_all  = apply_filters(active_df, {**fmap_no_time, "Year": [target_year]})

        def _plc_sum(df):
            if df.empty: return pd.Series(dtype=float)
            return df.groupby("PLC")["Value (EUR)"].sum()

        py_plc, ppy_plc, ty_plc = _plc_sum(df_py_all), _plc_sum(df_ppy_all), _plc_sum(df_ty_all)
        all_plcs = sorted(set(py_plc.index.tolist() + ppy_plc.index.tolist() + ty_plc.index.tolist()))
        all_plcs = [p for p in all_plcs if p]
        if not all_plcs: st.warning("找不到 PLC 相關資料。"); return

        plc_py_vals  = {plc: float(py_plc.get(plc, 0))  for plc in all_plcs}
        plc_ppy_vals = {plc: float(ppy_plc.get(plc, 0)) for plc in all_plcs}
        plc_ty_vals  = {plc: float(ty_plc.get(plc, 0))  for plc in all_plcs}

        if f"{kp}_apply_all" in st.session_state:
            st.session_state.pop(f"{kp}_apply_all")
            if f"{kp}tgt_committed" not in st.session_state: st.session_state[f"{kp}tgt_committed"] = {}
            for p in all_plcs:
                st.session_state[f"{kp}tgt_committed"][p] = 0
                st.session_state.pop(f"{kp}tgt_plc_{p}", None)
            st.rerun()

        if f"{kp}tgt_committed" not in st.session_state: st.session_state[f"{kp}tgt_committed"] = {}
        base_growth = int(st.session_state.get(f"{kp}_overall_growth", overall_growth))

        def _base(plc):
            py_v, ppy_v = plc_py_vals.get(plc, 0), plc_ppy_vals.get(plc, 0)
            if base_mode == "py":       return py_v
            if base_mode == "ppy":      return ppy_v
            if base_mode == "avg2":     return (py_v + ppy_v) / 2
            if base_mode == "weighted": return py_v * w_py + ppy_v * w_ppy
            return py_v

        with setup_col:
            st.markdown("##### 📦 每個 PLC 獨立增長率微調")
            st.caption(
                f"整體成長率基準 = **{base_growth}%**。"
                "微調值為在整體成長率之上的加減（+5 代表整體+5%，-3 代表整體-3%）。"
            )
            cols = st.columns(3)
            plc_targets = {}

            for i, plc in enumerate(all_plcs):
                with cols[i % 3]:
                    delta     = int(st.session_state[f"{kp}tgt_committed"].get(plc, 0))
                    effective = base_growth + delta
                    base_val  = _base(plc)
                    tgt_val   = base_val * (1 + effective / 100)

                    new_delta = st.number_input(
                        f"{plc}  微調 ± %",
                        min_value=-200, max_value=500,
                        value=delta, step=1,
                        key=f"{kp}tgt_plc_{plc}",
                        help=f"整體 {base_growth}% + 微調 {delta:+d}% = 實際成長率 {effective}%\n"
                             f"Base: {fmt_val(base_val)} → Target: {fmt_val(tgt_val)}"
                    )
                    st.session_state[f"{kp}tgt_committed"][plc] = new_delta
                    eff = base_growth + new_delta
                    plc_targets[plc] = _base(plc) * (1 + eff / 100)

        total_target = sum(plc_targets.values())
        total_actual = float(df_ty_all["Value (EUR)"].sum()) if not df_ty_all.empty else 0.0

        # PLC colour palette
        n_plc = len(all_plcs)
        plc_colors = (CHART_COLORS * ((n_plc // len(CHART_COLORS)) + 1))[:n_plc]
        plc_color_map = dict(zip(all_plcs, plc_colors))

        # ── 右側 VSD Chart：各 PLC 達標與剩餘 Gap ──────────────────────────────────
        with vsd_col:
            st.markdown(
                "<div style='text-align:center;font-weight:700;color:#1F3864;font-size:.85rem'>"
                "🎯 各產品線達標與差距 (Actual vs Target)</div>", unsafe_allow_html=True
            )
            fig_vsd = go.Figure()
            t_vals = [plc_targets.get(p, 0) for p in all_plcs]
            a_vals = [plc_ty_vals.get(p, 0) for p in all_plcs]

            # 淺色：目標 (較寬，放在底層)
            fig_vsd.add_trace(go.Bar(
                x=all_plcs, y=t_vals, name="目標 (Target)",
                marker_color="#BDD7EE", width=0.65
            ))
            # 深色：已實現 (較窄，疊加在前)
            fig_vsd.add_trace(go.Bar(
                x=all_plcs, y=a_vals, name="已實現 (Actual)",
                marker_color="#1F3864", width=0.4
            ))

            annotations = []
            for i, p in enumerate(all_plcs):
                tv = t_vals[i]; av = a_vals[i]
                diff = av - tv
                pct  = diff / tv if tv > 0 else 0
                if diff >= 0:
                    text_str  = f"▲ 超前<br>+{pct:.1%}<br>({fmt_val(diff)})"
                    font_color = "#1F3864"
                else:
                    text_str  = f"▼ 未完成<br>{pct:.1%}<br>({fmt_val(abs(diff))})"
                    font_color = "#D55E00"
                annotations.append(dict(
                    x=p, y=max(tv, av), text=text_str,
                    showarrow=False, yshift=25,
                    font=dict(size=10, color=font_color)
                ))

            fig_vsd.update_layout(
                barmode="overlay", showlegend=True, height=300,
                legend=dict(orientation="h", y=-0.3),
                margin=dict(t=40, b=10, l=10, r=10),
                font=dict(family="IBM Plex Sans"),
                annotations=annotations
            )
            st.plotly_chart(fig_vsd, use_container_width=True)
    with st.expander("📊 全局預測模型與業績進度圖", expanded=True):
    
        # ── 💡 需求 1：雙預測模型選項切換與月度 Faded 疊加圖 ──────────────────────
        proj_mode = st.radio(
            "🔮 選擇 Cumulative 預期的目標線分配模式 (Target Projection Mode):",
            ["模式 A：線性等均分疊加預測 (Linear Projection)", "模式 B：依過去兩年歷史走勢權重預測 (Historical Trend Projection)"],
            horizontal=True, key=f"{kp}tgt_proj_mode"
        )

        # 建立月份目標的權重基礎
        months_keys = [str(m) for m in range(1, 13)]
        months_labels = [month_names[m] for m in range(1, 13)]
    
        if "Historical" in proj_mode:
            # 歷史趨勢權重：各年度先正規化為月份佔比，再依 base_mode 加權平均
            def _mo_weights(df):
                agg = df.groupby("Month")["Value (EUR)"].sum()
                total = sum(float(agg.get(m, 0)) for m in months_keys)
                if total <= 0:
                    return {m: 1/12 for m in months_keys}
                return {m: float(agg.get(m, 0)) / total for m in months_keys}

            w_py_mo  = _mo_weights(df_py_all)
            w_ppy_mo = _mo_weights(df_ppy_all)

            if base_mode == "py":
                month_weights = w_py_mo
            elif base_mode == "ppy":
                month_weights = w_ppy_mo
            elif base_mode == "avg2":
                month_weights = {m: (w_py_mo[m] + w_ppy_mo[m]) / 2 for m in months_keys}
            else:  # weighted
                month_weights = {m: w_py_mo[m] * w_py + w_ppy_mo[m] * w_ppy for m in months_keys}
                # re-normalise in case weights don't sum to 1
                wt_sum = sum(month_weights.values())
                if wt_sum > 0:
                    month_weights = {m: v / wt_sum for m, v in month_weights.items()}
        else:
            # 線性預測：12個月均分
            month_weights = {m: 1/12 for m in months_keys}

        # 各月原始目標（全年均分或歷史加權）
        monthly_targets = [total_target * month_weights[str(m)] for m in range(1, 13)]

        # 純目標累計線（不考慮實際，僅供參考）
        cum_targets = list(pd.Series(monthly_targets).cumsum())

        # 實際月度與累計
        df_ty_monthly = df_ty_all.groupby("Month")["Value (EUR)"].sum()
        max_actual_month = int(df_ty_all["Month"].replace("", "0").astype(int).max()) if not df_ty_all.empty else 0
        actual_vals = [float(df_ty_monthly.get(str(m), 0)) for m in range(1, 13)]
        cum_actuals = list(pd.Series(actual_vals[:max_actual_month]).cumsum())

        # ── 調整後預測曲線 ────────────────────────────────────────────────────────
        # 邏輯：已完成月份 → 使用實際累計
        #       未完成月份 → 剩餘目標（total_target - 已完成實際）÷ 剩餘月份 線性分配
        #       保留歷史趨勢模式時，未完成月份按各月原始權重比例分配剩餘目標
        actual_ytd   = cum_actuals[-1] if cum_actuals else 0.0
        remaining_tgt = total_target - actual_ytd
        remaining_mo  = 12 - max_actual_month

        if remaining_mo > 0:
            if "Historical" in proj_mode:
                # 剩餘月份按歷史比例重新分配
                future_weights_raw = {str(m): month_weights[str(m)] for m in range(max_actual_month+1, 13)}
                fw_sum = sum(future_weights_raw.values())
                if fw_sum > 0:
                    adj_monthly = {m: remaining_tgt * v / fw_sum for m, v in future_weights_raw.items()}
                else:
                    adj_monthly = {str(m): remaining_tgt / remaining_mo for m in range(max_actual_month+1, 13)}
            else:
                adj_monthly = {str(m): remaining_tgt / remaining_mo for m in range(max_actual_month+1, 13)}
        else:
            adj_monthly = {}

        # Build projected cumulative series
        projected_cum = []
        for m in range(1, 13):
            if m <= max_actual_month:
                projected_cum.append(cum_actuals[m-1])
            else:
                prev = projected_cum[-1] if projected_cum else actual_ytd
                projected_cum.append(prev + adj_monthly.get(str(m), 0))

        # Also build adjusted monthly bar values (for chart A)
        adj_monthly_bars = []
        for m in range(1, 13):
            if m <= max_actual_month:
                adj_monthly_bars.append(monthly_targets[m-1])  # original for reference
            else:
                adj_monthly_bars.append(adj_monthly.get(str(m), 0))

        # ── Chart A: 月度疊加圖 (目標 vs 實際) + 調整後月度目標 ────────────────────
        col_ch1, col_ch2 = st.columns(2)
        with col_ch1:
            st.markdown("#### 🌊 A. 月度疊加比較圖")
            st.caption("淺色 = 月度目標，深色疊加 = 實際達成；橙線 = 調整後月度目標（依剩餘業績重新分配）。")
            fig_monthly_overlay = go.Figure()
            fig_monthly_overlay.add_trace(go.Bar(
                x=months_labels, y=monthly_targets, name="原始月度目標",
                marker_color="#BDD7EE", opacity=0.5, offsetgroup=0
            ))
            fig_monthly_overlay.add_trace(go.Bar(
                x=months_labels[:max_actual_month],
                y=actual_vals[:max_actual_month],
                name="實際達成 Actual",
                marker_color="#1F3864", opacity=0.9, offsetgroup=0
            ))
            # Adjusted target line overlay
            fig_monthly_overlay.add_trace(go.Scatter(
                x=months_labels, y=adj_monthly_bars,
                name="調整後月度目標", mode="lines+markers",
                line=dict(color="#D55E00", width=2, dash="dot"),
                marker=dict(size=5),
            ))
            fig_monthly_overlay.update_layout(
                barmode="overlay", height=420, font=dict(family="IBM Plex Sans"),
                title="月度目標 vs 實際（含調整後目標線）",
                title_font=dict(size=12, color="#1F3864"),
                legend=dict(orientation="h", y=-0.25), yaxis_title="Value (EUR)"
            )
            st.plotly_chart(fig_monthly_overlay, use_container_width=True)

        # ── Chart B: 累計折線 + 長條圖 ───────────────────────────────────────────
        with col_ch2:
            st.markdown("#### 📈 B. 累計業績 — 實際 vs 預期成長曲線")
            st.caption(
                "長條 = 累計實際（已完成）/ 預測（未來）。"
                "橙虛線 = 純線性/歷史目標累計。藍實線 = 調整後預測曲線（考慮已完成業績重新分配剩餘目標）。"
            )
            fig_cum = go.Figure()

            # 已完成月份：深色長條
            if cum_actuals:
                fig_cum.add_trace(go.Bar(
                    x=months_labels[:max_actual_month], y=cum_actuals,
                    name="累計實際 Actual", marker_color="#1F3864", opacity=0.9
                ))

            # 未來月份：淺色長條（調整後累計）
            if max_actual_month < 12:
                fig_cum.add_trace(go.Bar(
                    x=months_labels[max_actual_month:],
                    y=projected_cum[max_actual_month:],
                    name="預測累計 Forecast", marker_color="#BDD7EE", opacity=0.65
                ))

            # 純原始目標線（虛線參考）
            fig_cum.add_trace(go.Scatter(
                x=months_labels, y=cum_targets, name="原始目標累計線",
                mode="lines", line=dict(color="#D55E00", width=2, dash="dash")
            ))

            # 調整後預測曲線（從最後一個實際月份延伸）
            connect_idx = max(0, max_actual_month - 1)
            fig_cum.add_trace(go.Scatter(
                x=months_labels[connect_idx:], y=projected_cum[connect_idx:],
                name="調整後預測曲線", mode="lines+markers",
                line=dict(color="#2E75B6", width=3), marker=dict(size=7)
            ))

            # Mark boundary actual / forecast
            if 0 < max_actual_month < 12:
                fig_cum.add_vrect(
                    x0=months_labels[max_actual_month-1],
                    x1=months_labels[max_actual_month],
                    fillcolor="gray", opacity=0.07, line_width=0,
                    annotation_text="← 實際 | 預測 →",
                    annotation_position="top left",
                    annotation_font_size=10,
                )

            fig_cum.update_layout(
                height=420, font=dict(family="IBM Plex Sans"),
                title="累計業績 — 實際 vs 調整後預測曲線",
                title_font=dict(size=12, color="#1F3864"),
                legend=dict(orientation="h", y=-0.25),
                yaxis_title="Cumulative Value (EUR)", barmode="group"
            )
            st.plotly_chart(fig_cum, use_container_width=True)

        # 瀑布圖：展示歷年實際到今年新 Target 的組成
    with st.expander("🌊 C. PLC Waterfall: 歷史實績 ➔ 今年規劃目標", expanded=False):
        hist_years = [ppy_yr, py_yr, target_year]
    
        fig_wf = go.Figure()
        for plc in all_plcs:
            color = plc_color_map[plc]
            fig_wf.add_trace(go.Bar(name=plc, x=hist_years, y=[plc_ppy_vals.get(plc,0), plc_py_vals.get(plc,0), plc_ty_vals.get(plc,0)], marker_color=color, legendgroup=plc, showlegend=True))
        
        running = total_actual
        for plc in all_plcs:
            increment = plc_targets.get(plc, 0) - plc_ty_vals.get(plc, 0)
            if increment <= 0: continue
            color = plc_color_map[plc]
            fig_wf.add_trace(go.Bar(name=plc, x=[f"+{plc}"], y=[increment], base=[running], marker_color=color, opacity=0.6, legendgroup=plc, showlegend=False, text=f"+{fmt_val(increment)}", textposition="outside"))
            running += increment

        fig_wf.add_hline(y=total_target, line_dash="dash", line_color="#1F3864", annotation_text=f"Target {target_year}: {fmt_val(total_target)}", annotation_position="top right")
        fig_wf.update_layout(barmode="stack", title="PLC 結構轉變與目標堆疊瀑布圖", height=420, font=dict(family="IBM Plex Sans"))
        st.plotly_chart(fig_wf, use_container_width=True)


def _per_source_subtabs(render_fn):
    """Render a single-source section once per selected source (sub-tabs when Order + Sales)."""
    if len(SOURCES) == 1:
        render_fn(SOURCES[0]); return
    for s, t in zip(SOURCES, st.tabs([f"{s}" for s in SOURCES])):
        with t: render_fn(s)

def _prep_country(t):
    return t.rename(columns={"Parent": "Zone", "Country": "Cluster"})

def _prep_cr(t):
    if geo_all and "Country" in t.columns: t = t.drop(columns=["Country"])
    return t.rename(columns={"Name": "Comm Ref", "Parent": "Comm Ref Code"})

with tab0:
    _per_source_subtabs(lambda s: render_target_tab(SRC_DFS[s], fmap_no_time, kp=f"{s.lower()}_"))
with tab1:
    render_rank_tab("zone", "zone", "Zone", "ZONES", rename={"Name": "Zone"}, default="All", attr_cols=())
with tab2:
    render_rank_tab("country", "country", "Country", "COUNTRIES", rename={"Name": "Country"}, prep=_prep_country,
                    attr_cols=("Parent", "Country"))
with tab3:
    render_rank_tab("plc", "plc", "PLC", "PLC", rename={"Name": "Product Line Code"}, drop=["Parent"], chart_label="PLCs",
                    attr_cols=())
with tab4:
    render_rank_tab("family", "family", "Family", "FAMILIES", rename={"Name": "Family", "Parent": "PLC"}, chart_label="Families")
with tab_ser:
    render_series_tab()
with tab5:
    render_rank_tab("crc", "crc", "Comm Ref Code", "COMM REF CODES", rename={"Name": "Comm Ref Code", "Parent": "Family"},
                    chart_label="Comm Ref Codes")
with tab6:
    render_rank_tab("cr", "cr", "Commercial Reference", "COMM REFS", rename={}, prep=_prep_cr, chart_label="Comm Refs",
                    key_cols=("Name",) if geo_all else ("Name", "Country"))
with tab7:
    _per_source_subtabs(lambda s: render_price_tab(apply_filters(SRC_DFS[s], fmap), fmap, kp=f"{s.lower()}_"))

# ─────────────────────────────────────────────────────────────────────────────
# RAW DATA PREVIEW (跨 Tab 獨立置底)
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("---")

with st.expander("📋 Raw Data Preview (filtered)", expanded=False):
    _n_total = sum(len(PERIODS[s]["curr"]) for s in SOURCES)
    _per = max(1, 2000 // len(SOURCES))
    _raw = pd.concat([PERIODS[s]["curr"][TARGET_HEADERS].head(_per).assign(Source=s) for s in SOURCES])
    st.dataframe(_raw[["Source"] + TARGET_HEADERS], use_container_width=True, hide_index=True, height=400)
    _counts = ", ".join(f"{s}: {len(PERIODS[s]['curr']):,}" for s in SOURCES)
    st.caption(f"Showing first {len(_raw):,} of {_n_total:,} filtered rows ({_counts}).")
