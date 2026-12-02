"""
PlantWatch + Cryo LBT Benchmarking Studio (Tile Dashboard + Modal Popups + On-Demand Results View)
Built by Rohit Tiwaskar

Install:  python -m pip install "streamlit>=1.40" plotly pandas numpy matplotlib openpyxl
Run:      python -m streamlit run LBT_app.py
"""
from __future__ import annotations

import html
import inspect
import io
import time
import warnings

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import load_workbook
from openpyxl.drawing.image import Image

# --------------------------------------------------------------------------- #
# Page Configuration
# --------------------------------------------------------------------------- #
st.set_page_config(
    page_title="PlantWatch & LBT Studio | Built by Rohit Tiwaskar",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# --------------------------------------------------------------------------- #
# Constants & Styling
# --------------------------------------------------------------------------- #
AUTHOR_NAME = "Rohit Tiwaskar"

PALETTE = [
    "#5367FF",  # Indigo Blue
    "#00B386",  # Mint Teal
    "#F59E0B",  # Amber
    "#EC4899",  # Pink
    "#8B5CF6",  # Violet
    "#06B6D4",  # Cyan
    "#EF4444",  # Coral Red
    "#10B981",  # Emerald
]
SLATE = "#44475B"
GREY = "#7C7E8C"
BORDER = "#ECEDEF"
FAINT = "#F4F5F7"

FILL_MODES = ["Linear interpolation", "Forward fill", "None (show gaps)"]
CHART_TYPES = [
    "Line",
    "Smooth Line (Spline)",
    "Line with Markers",
    "Area (Filled)",
    "Scatter (Points Only)",
    "Step (Hold Last Value)",
    "Column / Bar",
]
DATE_SCOPE_OPTIONS = [
    "Strictly previous dates (< current date)",
    "Different dates only (!= current date)",
    "Any date (all clean data)",
]


def _stretch(fn) -> dict:
    """Full-width kwarg that works on old and new Streamlit versions."""
    try:
        if "width" in inspect.signature(fn).parameters:
            return {"width": "stretch"}
    except (TypeError, ValueError):
        pass
    return {"use_container_width": True}


BTN_KW = _stretch(st.button)
PLOT_KW = _stretch(st.plotly_chart)
DF_KW = _stretch(st.dataframe)

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

html, body, .stApp, .stApp p, .stApp label, .stApp button, .stApp input, .stApp textarea,
.stApp h1, .stApp h2, .stApp h3, .stApp [data-testid="stMarkdownContainer"] * {
  font-family: 'Inter', 'Roboto', -apple-system, 'Segoe UI', sans-serif !important;
}

/* Hide default Streamlit chrome */
[data-testid="stSidebar"], [data-testid="collapsedControl"], [data-testid="stHeader"],
#MainMenu, footer, [data-testid="stDecoration"], [data-testid="stAppDeployButton"] {
  display: none !important;
}

.block-container {
  padding: 0.65rem 1.35rem 1.4rem 1.35rem !important;
  max-width: 100% !important;
}

/* Modal Backdrop Blur Effect when any popup dialog opens */
div[data-testid="stDialog"] > div[role="dialog"] {
  border-radius: 16px !important;
  box-shadow: 0 24px 60px rgba(15, 23, 42, 0.28) !important;
  border: 1px solid #E2E5EC !important;
}
div[data-baseweb="modal"] > div:first-child {
  backdrop-filter: blur(7px) !important;
  -webkit-backdrop-filter: blur(7px) !important;
  background-color: rgba(15, 23, 42, 0.38) !important;
}

/* Brand & Author Signature */
.gw-brand-wrap {
  display: flex;
  flex-direction: column;
  justify-content: center;
  line-height: 1.1;
  min-height: 2.2rem;
}
.gw-brand {
  display: flex;
  align-items: center;
  gap: .45rem;
  font-weight: 700;
  font-size: 1.12rem;
  color: #44475B;
}
.gw-brand .dot {
  width: 10px;
  height: 10px;
  border-radius: 50%;
  background: #5367FF;
  display: inline-block;
  flex-shrink: 0;
}
.gw-author {
  font-size: 0.68rem;
  font-weight: 500;
  color: #7C7E8C;
  padding-left: 0.95rem;
  margin-top: 1px;
  white-space: nowrap;
}
.gw-author b {
  color: #5367FF;
  font-weight: 600;
}

/* Top-Right Blue Oval/Pill Run & Results Buttons */
.top-pill-actions button {
  border-radius: 999px !important;
  padding: 0.32rem 1.15rem !important;
  font-weight: 700 !important;
  font-size: 0.84rem !important;
  letter-spacing: 0.01em !important;
  min-height: 2.3rem !important;
  box-shadow: 0 4px 12px rgba(83, 103, 255, 0.22) !important;
}

/* Compact Tile Cards */
.lbt-tile-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-bottom: 0.35rem;
}
.lbt-tile-title {
  font-size: 0.9rem;
  font-weight: 700;
  color: #44475B;
}
.lbt-tile-badge {
  font-size: 0.7rem;
  font-weight: 600;
  padding: 2px 8px;
  border-radius: 999px;
  background: #EEF0FF;
  color: #5367FF;
}
.lbt-tile-badge.ok {
  background: #E6F8F3;
  color: #009973;
}
.lbt-tile-body {
  font-size: 0.79rem;
  color: #5A5D6E;
  line-height: 1.45;
  min-height: 3.1rem;
  margin-bottom: 0.45rem;
}
.lbt-tile-body b {
  color: #44475B;
}

/* Game-Style Live Loading HUD */
.lbt-hud-box {
  border: 1px solid #DCE1FF;
  background: linear-gradient(135deg, #F8F9FF 0%, #FFFFFF 100%);
  border-radius: 14px;
  padding: 14px 18px;
  margin: 0.6rem 0;
  box-shadow: 0 6px 20px rgba(83, 103, 255, 0.08);
}
.lbt-hud-top {
  display: flex;
  justify-content: space-between;
  align-items: center;
  margin-bottom: 8px;
}
.lbt-hud-stage {
  font-size: 0.86rem;
  font-weight: 700;
  color: #5367FF;
  display: flex;
  align-items: center;
  gap: 8px;
}
.lbt-hud-eta {
  font-size: 0.82rem;
  font-weight: 600;
  color: #44475B;
  background: #EEF0FF;
  padding: 3px 10px;
  border-radius: 999px;
}
.lbt-hud-bar-bg {
  width: 100%;
  height: 11px;
  background: #EAECF4;
  border-radius: 999px;
  overflow: hidden;
  margin-bottom: 8px;
}
.lbt-hud-bar-fill {
  height: 100%;
  background: linear-gradient(90deg, #5367FF 0%, #00B386 100%);
  border-radius: 999px;
  transition: width 0.15s ease-out;
}
.lbt-hud-comment {
  font-size: 0.78rem;
  color: #5A5D6E;
  display: flex;
  justify-content: space-between;
}
.lbt-hud-comment b {
  color: #44475B;
}

/* Google-Style Clean Search Bar */
div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div {
  border-radius: 10px !important;
  background: #F4F5F7 !important;
  border: 1px solid transparent !important;
  min-height: 2.35rem !important;
  transition: all 0.15s ease;
}
div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div:focus-within {
  background: #fff !important;
  border-color: #5367FF !important;
  box-shadow: 0 0 0 2px rgba(83, 103, 255, 0.12) !important;
}
.pw-clean-search div[data-testid="stMultiSelect"] span[data-baseweb="tag"],
.pw-clean-search div[data-testid="stMultiSelect"] [aria-label="Clear all"] {
  display: none !important;
}
.pw-clean-search div[data-testid="stMultiSelect"] input {
  width: 100% !important;
  min-width: 180px !important;
  color: #44475B !important;
  font-size: 0.85rem !important;
}

/* Buttons & Popovers */
.stApp .stButton > button,
.stApp [data-testid="stPopover"] > button {
  border-radius:10px; border:1px solid #ECEDEF; background:#fff; color:#44475B;
  font-weight:600; padding:.3rem .75rem; font-size:.82rem; min-height:2.25rem;
}
.stApp .stButton > button:hover,
.stApp [data-testid="stPopover"] > button:hover {
  border-color:#5367FF; color:#5367FF; background:#F8F9FF;
}
.stApp button[data-testid="stBaseButton-primary"] {
  background:#5367FF !important; color:#fff !important; border-color:#5367FF !important;
}

/* Active Trends Legend Strip */
.gw-legend-strip {
  display:flex; flex-wrap:wrap; align-items:center; gap:.55rem;
  margin: .2rem 0 .25rem 0; min-height: 1.95rem;
}
.gw-leg-item {
  display:inline-flex; align-items:center; gap:.45rem;
  border:1px solid #ECEDEF; background:#FAFAFB; border-radius:8px;
  padding: 3px 10px; font-size:.8rem; color:#44475B;
}
.gw-leg-dot { width:9px; height:9px; border-radius:50%; display:inline-block; flex-shrink:0; }
.gw-leg-name { font-weight:600; color:#44475B; }
.gw-leg-stat { color:#7C7E8C; font-size:.76rem; }
.gw-leg-stat b { color:#44475B; font-weight:600; }
.gw-window-badge {
  margin-left:auto; font-size:.78rem; color:#7C7E8C;
}

/* Right Collapsible Drawer Styling */
.gw-pane-title {
  font-size:.9rem; font-weight:700; color:#44475B;
  margin-bottom:.3rem; padding-bottom:.2rem; border-bottom:1px solid #ECEDEF;
}
.gw-grid-pane { display:grid; grid-template-columns:repeat(2, minmax(0,1fr)); gap:.35rem; margin-top:.35rem; }
.gw-card { border:1px solid #ECEDEF; border-radius:8px; padding:6px 9px; background:#fff; }
.gw-label { font-size:.69rem; color:#7C7E8C; margin-bottom:.08rem; }
.gw-value { font-size:.95rem; font-weight:600; color:#44475B; line-height:1.15; }
.gw-sub { font-size:.67rem; color:#7C7E8C; margin-top:.1rem; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.gw-sub b { color:#44475B; font-weight:600; }

/* Compact Operating Range Bar */
.gw-range-box { border:1px solid #ECEDEF; border-radius:8px; padding:7px 10px; margin-top:.35rem; background:#fff; }
.gw-range-row { display:flex; align-items:flex-end; gap:.65rem; }
.gw-range-end { min-width:60px; }
.gw-range-end.right { text-align:right; }
.gw-range-end .gw-value { font-size:.86rem; }
.gw-range-mid { position:relative; flex:1; height:2.1rem; }
.gw-track { position:absolute; left:0; right:0; bottom:.35rem; height:4px; border-radius:4px;
  background:linear-gradient(90deg, rgba(83,103,255,.25), rgba(83,103,255,.65)); }
.gw-pointer { position:absolute; top:0; transform:translateX(-50%); display:flex; flex-direction:column; align-items:center; }
.gw-bubble { font-size:.68rem; font-weight:600; color:#44475B; background:#fff; border:1px solid #ECEDEF;
  border-radius:5px; padding:0px 5px; white-space:nowrap; }
.gw-tri { width:0; height:0; border-left:4px solid transparent; border-right:4px solid transparent; border-top:5px solid #5367FF; margin-top:1px; }
</style>
"""

PERSISTENT_SEARCH_JS = """
<script>
(function() {
  const doc = window.parent.document;
  const win = window.parent;
  const STORE_KEY = "pw_active_search_text";

  function setNativeValue(el, value) {
    const valueSetter = Object.getOwnPropertyDescriptor(el, 'value')?.set;
    const prototype = Object.getPrototypeOf(el);
    const prototypeValueSetter = Object.getPrototypeOf(prototype)?.value?.set || Object.getOwnPropertyDescriptor(prototype, 'value')?.set;
    if (prototypeValueSetter && valueSetter !== prototypeValueSetter) {
      prototypeValueSetter.call(el, value);
    } else if (valueSetter) {
      valueSetter.call(el, value);
    } else {
      el.value = value;
    }
    el.dispatchEvent(new Event('input', { bubbles: true }));
  }

  function attachSearchPersistence() {
    const msInput = doc.querySelector('.pw-clean-search div[data-testid="stMultiSelect"] input');
    if (!msInput) return;

    if (!msInput.dataset.pwBound) {
      msInput.dataset.pwBound = "1";
      msInput.addEventListener('input', function(e) {
        win.sessionStorage.setItem(STORE_KEY, e.target.value);
      });
      msInput.addEventListener('keydown', function(e) {
        if (e.key === 'Backspace' || e.key === 'Delete') {
          setTimeout(() => win.sessionStorage.setItem(STORE_KEY, msInput.value), 0);
        } else if (e.key === 'Escape') {
          win.sessionStorage.setItem(STORE_KEY, "");
        }
      });
    }

    const saved = win.sessionStorage.getItem(STORE_KEY) || "";
    if (saved && msInput.value !== saved) {
      setTimeout(() => {
        const inp = doc.querySelector('.pw-clean-search div[data-testid="stMultiSelect"] input');
        if (inp && inp.value !== saved) {
          inp.focus();
          setNativeValue(inp, saved);
        }
      }, 60);
    }
  }

  attachSearchPersistence();
  const observer = new MutationObserver(() => attachSearchPersistence());
  observer.observe(doc.body, { childList: true, subtree: true });
})();
</script>
"""


# --------------------------------------------------------------------------- #
# Formatting & Shared Utilities
# --------------------------------------------------------------------------- #
def fmt(v, d: int = 2) -> str:
    if v is None or (isinstance(v, (float, np.floating)) and (np.isnan(v) or np.isinf(v))):
        return "—"
    a = abs(float(v))
    if a == 0 or a >= 1:
        return f"{v:,.{d}f}"
    if a >= 0.01:
        return f"{v:,.4f}"
    return f"{v:.3e}"


def fmt_ts(t) -> str:
    return pd.Timestamp(t).strftime("%d %b %Y, %H:%M")


def fmt_ts_short(t) -> str:
    return pd.Timestamp(t).strftime("%d %b %H:%M")


def esc(x) -> str:
    return html.escape(str(x))


def rgba(hex_color: str, a: float) -> str:
    r, g, b = (int(hex_color[i:i + 2], 16) for i in (1, 3, 5))
    return f"rgba({r},{g},{b},{a})"


def safe_display_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    for col in out.columns:
        if out[col].dtype == "object":
            out[col] = out[col].apply(lambda x: "" if (x is None or (isinstance(x, float) and np.isnan(x))) else str(x))
    return out


def render_hud_html(stage_text: str, pct: int, eta_text: str, left_comment: str, right_comment: str) -> str:
    pct_clamped = max(0, min(100, int(pct)))
    return (
        f'<div class="lbt-hud-box">'
        f'<div class="lbt-hud-top">'
        f'<div class="lbt-hud-stage">⚡ {esc(stage_text)}</div>'
        f'<div class="lbt-hud-eta">{pct_clamped}% · {esc(eta_text)}</div>'
        f'</div>'
        f'<div class="lbt-hud-bar-bg"><div class="lbt-hud-bar-fill" style="width:{pct_clamped}%"></div></div>'
        f'<div class="lbt-hud-comment"><span>{left_comment}</span><span>{right_comment}</span></div>'
        f'</div>'
    )


# --------------------------------------------------------------------------- #
# Inferred / Calculated Column Engine
# --------------------------------------------------------------------------- #
def apply_inferred_column(
    df: pd.DataFrame,
    new_col_name: str,
    mode: str,
    col_a: str | None = None,
    op: str | None = None,
    use_constant: bool = False,
    col_b: str | None = None,
    const_val: float = 0.0,
    formula_str: str = "",
    decimals: int = 4,
) -> tuple[pd.DataFrame, str | None]:
    name = new_col_name.strip()
    if not name:
        return df, "Please enter a name for the new inferred column."

    out = df.copy()
    try:
        if mode == "Quick Arithmetic (Col A  op  Col B)":
            if not col_a or col_a not in out.columns:
                return df, "Please select a valid Column A."
            s_a = pd.to_numeric(out[col_a], errors="coerce")

            if use_constant:
                s_b = float(const_val)
            else:
                if not col_b or col_b not in out.columns:
                    return df, "Please select a valid Column B."
                s_b = pd.to_numeric(out[col_b], errors="coerce")

            if op == "+ (Sum)":
                res = s_a + s_b
            elif op == "- (Difference)":
                res = s_a - s_b
            elif op == "* (Multiply)":
                res = s_a * s_b
            elif op == "/ (Divide)":
                denom = s_b.replace(0, np.nan) if isinstance(s_b, pd.Series) else (np.nan if s_b == 0 else s_b)
                res = s_a / denom
            elif op == "% Difference ((A - B) / B * 100)":
                denom = s_b.replace(0, np.nan) if isinstance(s_b, pd.Series) else (np.nan if s_b == 0 else s_b)
                res = ((s_a - s_b) / denom) * 100.0
            elif op == "Average ((A + B) / 2)":
                res = (s_a + s_b) / 2.0
            else:
                return df, f"Unsupported operator: {op}"

            out[name] = res.round(int(decimals))
            return out, None

        else:
            expr = formula_str.strip()
            if not expr:
                return df, "Please enter a formula expression."

            env: dict[str, object] = {"np": np, "abs": np.abs, "sqrt": np.sqrt, "log": np.log, "exp": np.exp}
            sorted_cols = sorted(out.columns, key=len, reverse=True)
            tokenized_expr = expr
            for idx, c in enumerate(sorted_cols):
                token = f"__col_{idx}__"
                if c in tokenized_expr:
                    tokenized_expr = tokenized_expr.replace(c, token)
                    env[token] = pd.to_numeric(out[c], errors="coerce")

            res = eval(tokenized_expr, {"__builtins__": {}}, env)  # noqa: S307
            if isinstance(res, pd.Series):
                out[name] = res.round(int(decimals))
            else:
                out[name] = round(float(res), int(decimals))
            return out, None

    except Exception as exc:  # noqa: BLE001
        return df, f"Could not compute '{name}': {exc}"


def render_inferred_column_builder(df: pd.DataFrame, state_key: str, key_prefix: str) -> pd.DataFrame:
    numeric_candidates = []
    for c in df.columns:
        if c in ("Timestamp", "Timestamp_Actual", "Timestamp_benchmark", "Tag_Failed", "Benchmark_Remark", "_blocking_tags_str", "_failure_category"):
            continue
        s = pd.to_numeric(df[c], errors="coerce")
        if s.notna().sum() >= 1:
            numeric_candidates.append(c)

    if not numeric_candidates:
        return df

    with st.expander("🧮 Add Inferred / Calculated Column (Sum, Difference, Ratio, Formula)", expanded=False):
        b1, b2, b3 = st.columns([1.6, 1.8, 0.7])
        new_col_name = b1.text_input(
            "New Column Name",
            placeholder="e.g., Total_Power_kW or Delta_Pct",
            key=f"{key_prefix}_new_name",
        )
        calc_mode = b2.selectbox(
            "Calculation Mode",
            ["Quick Arithmetic (Col A  op  Col B)", "Custom Formula Expression"],
            key=f"{key_prefix}_calc_mode",
        )
        dec_places = b3.number_input(
            "Decimals",
            min_value=0,
            max_value=8,
            value=3,
            step=1,
            key=f"{key_prefix}_dec",
        )

        if calc_mode == "Quick Arithmetic (Col A  op  Col B)":
            q1, q2, q3, q4 = st.columns([2.0, 1.5, 2.0, 1.0], vertical_alignment="bottom")
            col_a = q1.selectbox("Column A", options=numeric_candidates, key=f"{key_prefix}_col_a")
            op = q2.selectbox(
                "Operation",
                [
                    "+ (Sum)",
                    "- (Difference)",
                    "* (Multiply)",
                    "/ (Divide)",
                    "% Difference ((A - B) / B * 100)",
                    "Average ((A + B) / 2)",
                ],
                key=f"{key_prefix}_op",
            )
            use_const = q4.checkbox("Use constant", value=False, key=f"{key_prefix}_use_const")
            if use_const:
                const_val = q3.number_input("Constant Value", value=1.0, format="%.4f", key=f"{key_prefix}_const_val")
                col_b = None
            else:
                default_b = 1 if len(numeric_candidates) > 1 else 0
                col_b = q3.selectbox("Column B", options=numeric_candidates, index=default_b, key=f"{key_prefix}_col_b")
                const_val = 0.0
            formula_str = ""
        else:
            st.caption(
                "Type any expression using exact column names (e.g. "
                f"`{numeric_candidates[0]} + {numeric_candidates[min(1, len(numeric_candidates)-1)]}` "
                "or `(ColA - ColB) / ColB * 100`)."
            )
            formula_str = st.text_input(
                "Formula Expression",
                placeholder=f"{numeric_candidates[0]} + {numeric_candidates[min(1, len(numeric_candidates)-1)]}",
                key=f"{key_prefix}_formula",
            )
            col_a, op, use_const, col_b, const_val = None, None, False, None, 0.0

        add_c1, _ = st.columns([1.4, 3.0], vertical_alignment="center")
        if add_c1.button("➕ Add Column to Sheet", key=f"{key_prefix}_add_btn", type="primary", **BTN_KW):
            updated_df, err = apply_inferred_column(
                df=df,
                new_col_name=new_col_name,
                mode=calc_mode,
                col_a=col_a,
                op=op,
                use_constant=use_const,
                col_b=col_b,
                const_val=const_val,
                formula_str=formula_str,
                decimals=int(dec_places),
            )
            if err:
                st.error(f"❌ {err}")
            else:
                st.session_state[state_key] = updated_df
                if "used_L_df" in st.session_state:
                    f_sum = build_failure_summary_df(updated_df)
                    ex_b, _ = generate_plot_and_excel_bytes(updated_df, st.session_state["used_L_df"], f_sum)
                    st.session_state["excel_bytes"] = ex_b
                st.success(f"✅ Added column **{new_col_name.strip()}**!")
                st.rerun()

    return st.session_state[state_key]


# --------------------------------------------------------------------------- #
# CORE LBT PROCESSING FUNCTIONS + ROOT-CAUSE DIAGNOSTICS
# --------------------------------------------------------------------------- #
def load_sheets(uploaded_file, sheet_t, sheet_c, sheet_l):
    T = pd.read_excel(uploaded_file, sheet_name=sheet_t)
    C = pd.read_excel(uploaded_file, sheet_name=sheet_c)
    L = pd.read_excel(uploaded_file, sheet_name=sheet_l)

    T["Timestamp"] = pd.to_datetime(T["Timestamp"], errors="coerce")
    C["Timestamp"] = pd.to_datetime(C["Timestamp"], errors="coerce")
    return T, C, L


def parse_lbt_to_state(L_df, available_tags):
    tags = [str(t).strip() for t in L_df["Match_tags"].dropna().unique().tolist()]
    if not tags and available_tags:
        tags = [available_tags[0]]

    decimals = {}
    if "Match_Tag_Decimal" in L_df.columns:
        valid_dec = L_df[["Match_tags", "Match_Tag_Decimal"]].dropna()
        for _, r in valid_dec.iterrows():
            decimals[str(r["Match_tags"]).strip()] = int(r["Match_Tag_Decimal"])
    for t in tags:
        decimals.setdefault(t, 2)

    iterations = {}
    iter_nums = sorted(pd.to_numeric(L_df["Iteration No"], errors="coerce").dropna().astype(int).unique().tolist())
    if not iter_nums:
        iter_nums = [1]

    for it in iter_nums:
        iterations[it] = {}
        sub = L_df[pd.to_numeric(L_df["Iteration No"], errors="coerce") == it]
        for t in tags:
            row_match = sub[sub["Match_tags"].astype(str).str.strip() == t]
            if not row_match.empty:
                min_v = pd.to_numeric(row_match.iloc[0]["Tolerance_minimum"], errors="coerce")
                max_v = pd.to_numeric(row_match.iloc[0]["Tolerance_maximum"], errors="coerce")
                iterations[it][t] = {
                    "min": float(min_v) if pd.notnull(min_v) else 0.0,
                    "max": float(max_v) if pd.notnull(max_v) else 0.0,
                }
            else:
                iterations[it][t] = {"min": 0.0, "max": 0.0}

    perf_tag = available_tags[0] if available_tags else ""
    direction = "minimize"
    if "performance_tag" in L_df.columns and "direction" in L_df.columns:
        valid_perf = L_df[["performance_tag", "direction"]].dropna()
        if not valid_perf.empty:
            perf_tag = str(valid_perf.iloc[0]["performance_tag"]).strip()
            direction = str(valid_perf.iloc[0]["direction"]).strip().lower()

    return {
        "tags": tags,
        "decimals": decimals,
        "iterations": iterations,
        "perf_tag": perf_tag,
        "direction": direction if direction in ["minimize", "maximize"] else "minimize",
    }


def build_lbt_df_from_state(cfg):
    rows = []
    sorted_iters = sorted(cfg["iterations"].keys())
    for it in sorted_iters:
        for t in cfg["tags"]:
            tol = cfg["iterations"][it].get(t, {"min": 0.0, "max": 0.0})
            rows.append({
                "Match_tags": t,
                "Match_Tag_Decimal": int(cfg["decimals"].get(t, 2)),
                "Iteration No": int(it),
                "Tolerance_minimum": float(tol["min"]),
                "Tolerance_maximum": float(tol["max"]),
                "performance_tag": None,
                "direction": None,
            })

    df = pd.DataFrame(rows)
    if not df.empty:
        df["performance_tag"] = df["performance_tag"].astype("object")
        df["direction"] = df["direction"].astype("object")
        df.loc[0, "performance_tag"] = str(cfg["perf_tag"])
        df.loc[0, "direction"] = str(cfg["direction"])
    return df


def add_feed_stability(df, feed_col, min_val, max_val):
    if feed_col not in df.columns:
        st.warning(f"⚠️ Feed column '{feed_col}' not found in clean data. Skipping stability check.")
        return df

    stable_mask = (df[feed_col] >= min_val) & (df[feed_col] <= max_val)
    df["Feed_Stable"] = stable_mask.map({True: "Stable", False: "Unstable"})
    return df


def _apply_tag_filter(df_cand: pd.DataFrame, row_t: pd.Series, col: str, min_tol: float, max_tol: float, decimal_dict: dict) -> pd.DataFrame:
    if col not in row_t.index or col not in df_cand.columns or col == "Timestamp":
        return df_cand
    val_t = row_t[col]
    if pd.isnull(val_t) or pd.isnull(min_tol) or pd.isnull(max_tol):
        return df_cand
    col_series = pd.to_numeric(df_cand[col], errors="coerce")
    if col in decimal_dict:
        dec = int(decimal_dict[col])
        val_t = round(float(val_t), dec)
        col_series = col_series.round(dec)
    return df_cand[(col_series >= val_t - min_tol) & (col_series <= val_t + max_tol)]


def diagnose_no_match(
    row_t: pd.Series,
    scoped_C: pd.DataFrame,
    T: pd.DataFrame,
    C: pd.DataFrame,
    L: pd.DataFrame,
    max_iterations: int,
    decimal_dict: dict,
) -> tuple[str, str, list[str], str]:
    if scoped_C.empty:
        return (
            "Date Scope / Stability Filter",
            "No stable clean data in selected date scope",
            ["[Date Scope / Feed Stability Filter]"],
            "No Baseline Data in Date Scope",
        )

    widest_tol = L[pd.to_numeric(L["Iteration No"], errors="coerce") == max_iterations]
    valid_rules = []
    for _, tol_row in widest_tol.iterrows():
        col = tol_row["Match_tags"]
        min_tol = tol_row["Tolerance_minimum"]
        max_tol = tol_row["Tolerance_maximum"]
        if (
            pd.isnull(col)
            or col not in T.columns
            or col not in C.columns
            or col == "Timestamp"
            or pd.isnull(min_tol)
            or pd.isnull(max_tol)
        ):
            continue
        if pd.isnull(row_t.get(col, np.nan)):
            continue
        valid_rules.append((str(col).strip(), float(min_tol), float(max_tol)))

    if not valid_rules:
        return (
            "Null Input Tags",
            "All match tags null/missing in test row",
            ["[Null Input Tags]"],
            "Null/Missing Test Input",
        )

    # 1. Solo tag check
    solo_blockers = []
    solo_tag_names = []
    for col, min_tol, max_tol in valid_rules:
        sub = _apply_tag_filter(scoped_C, row_t, col, min_tol, max_tol, decimal_dict)
        if sub.empty:
            val_t = float(row_t[col])
            if col in decimal_dict:
                val_t = round(val_t, int(decimal_dict[col]))
            c_min = pd.to_numeric(scoped_C[col], errors="coerce").min()
            c_max = pd.to_numeric(scoped_C[col], errors="coerce").max()
            solo_tag_names.append(col)
            solo_blockers.append(
                f"{col}: Actual={val_t}, Window=[{round(val_t - min_tol, 3)}..{round(val_t + max_tol, 3)}], CleanRange=[{round(c_min, 3)}..{round(c_max, 3)}]"
            )

    if solo_blockers:
        return (
            ", ".join(solo_tag_names),
            "Out of range alone -> " + " | ".join(solo_blockers),
            solo_tag_names,
            "Solo Tag Out-of-Range (0 matches alone)",
        )

    # 2. Leave-one-out combination check
    unlocking_tags = []
    unlocking_tag_names = []
    for idx_skip, (skip_col, _, _) in enumerate(valid_rules):
        sub = scoped_C
        for idx_other, (col, min_tol, max_tol) in enumerate(valid_rules):
            if idx_other == idx_skip:
                continue
            sub = _apply_tag_filter(sub, row_t, col, min_tol, max_tol, decimal_dict)
            if sub.empty:
                break
        if not sub.empty:
            unlocking_tag_names.append(skip_col)
            unlocking_tags.append(f"{skip_col} ({len(sub)} matches if excluded)")

    if unlocking_tags:
        return (
            ", ".join(unlocking_tag_names),
            "Combination bottleneck -> " + " | ".join(unlocking_tags),
            unlocking_tag_names,
            "Combination Bottleneck (Matches if excluded)",
        )

    # 3. Sequential cumulative filtering order
    sub = scoped_C
    passed_so_far = []
    for col, min_tol, max_tol in valid_rules:
        sub = _apply_tag_filter(sub, row_t, col, min_tol, max_tol, decimal_dict)
        if sub.empty:
            prior = ", ".join(passed_so_far) if passed_so_far else "initial pool"
            return (
                col,
                f"0 rows left at {col} after filtering {prior}",
                [col],
                "Multi-Tag Sequence Conflict",
            )
        passed_so_far.append(f"{col}({len(sub)})")

    return (
        "Multi-Tag Conflict",
        "No matching combination across all tags",
        ["[Multi-Tag Conflict]"],
        "Multi-Tag Conflict",
    )


def build_result(row_t, matched_row, T, C, L, match_tags, decimal_dict, iteration_used):
    result = {}
    for col in T.columns:
        val_actual = row_t[col]
        val_benchmark = matched_row.get(col, np.nan)
        if col in decimal_dict:
            decimals = int(decimal_dict[col])
            val_actual = round(val_actual, decimals) if pd.notnull(val_actual) else val_actual
            val_benchmark = round(val_benchmark, decimals) if pd.notnull(val_benchmark) else val_benchmark
        result[f"{col}_Actual"] = val_actual
        result[f"{col}_benchmark"] = val_benchmark

    result["Tag_Failed"] = "None"
    result["Benchmark_Remark"] = f"Matched (Iteration {iteration_used})"
    result["_blocking_tags_str"] = ""
    result["_failure_category"] = "Matched"

    for col in C.columns:
        if col not in T.columns:
            val_benchmark = matched_row.get(col, np.nan)
            if col in decimal_dict:
                decimals = int(decimal_dict[col])
                val_benchmark = round(val_benchmark, decimals) if pd.notnull(val_benchmark) else val_benchmark
            result[f"{col}_benchmark"] = val_benchmark

    matched_iterations = []
    for tag in match_tags:
        delta_col = f"{tag}_delta"
        iter_col = f"matched_iteration_{tag}"
        actual_val = row_t.get(tag, np.nan)
        benchmark_val = matched_row.get(tag, np.nan)
        if pd.notnull(actual_val) and pd.notnull(benchmark_val):
            decimals = int(decimal_dict.get(tag, 4))
            actual_val = round(actual_val, decimals)
            benchmark_val = round(benchmark_val, decimals)
            delta = round(benchmark_val - actual_val, decimals)
            result[delta_col] = delta
            found_iter = None
            for _, tol_row in L[L["Match_tags"] == tag].iterrows():
                it_no = tol_row["Iteration No"]
                min_tol = tol_row["Tolerance_minimum"]
                max_tol = tol_row["Tolerance_maximum"]
                if pd.notnull(min_tol) and pd.notnull(max_tol) and (-min_tol <= delta <= max_tol):
                    found_iter = it_no
                    break
            result[iter_col] = found_iter
            if found_iter is not None:
                matched_iterations.append(found_iter)
        else:
            result[delta_col] = np.nan
            result[iter_col] = None

    result["iteration_matched"] = max(matched_iterations) if matched_iterations else None
    return result


def build_no_match_result(row_t, T, C, match_tags, decimal_dict, tag_failed_text, remark_text, blocking_tags, failure_category):
    result = {}
    for col in T.columns:
        val_actual = row_t[col]
        if col in decimal_dict:
            decimals = int(decimal_dict[col])
            val_actual = round(val_actual, decimals) if pd.notnull(val_actual) else val_actual
        result[f"{col}_Actual"] = val_actual
        result[f"{col}_benchmark"] = "BENCHMARK NOT FOUND"

    result["Tag_Failed"] = tag_failed_text
    result["Benchmark_Remark"] = remark_text
    result["_blocking_tags_str"] = "||".join(blocking_tags)
    result["_failure_category"] = failure_category

    for col in C.columns:
        if col not in T.columns:
            result[f"{col}_benchmark"] = "BENCHMARK NOT FOUND"

    for tag in match_tags:
        result[f"{tag}_delta"] = "BENCHMARK NOT FOUND"
        result[f"matched_iteration_{tag}"] = "BENCHMARK NOT FOUND"

    result["iteration_matched"] = "BENCHMARK NOT FOUND"
    return result


def match_records_with_hud(T, C, L, max_benchmarks, decimal_dict, date_scope, hud_slot, t_start):
    results = []
    match_tags = L["Match_tags"].dropna().unique().tolist()
    iter_series = pd.to_numeric(L["Iteration No"], errors="coerce").dropna()
    if iter_series.empty:
        raise ValueError("No valid iterations configured.")
    max_iterations = int(iter_series.max())

    C_dates = C["Timestamp"].dt.date
    total_rows = len(T)
    matched_so_far = 0
    unmatched_so_far = 0
    update_step = max(1, total_rows // 40)

    for idx, (_, row_t) in enumerate(T.iterrows(), start=1):
        match_found = False
        test_ts = row_t.get("Timestamp", pd.NaT)

        if pd.notnull(test_ts):
            test_date = test_ts.date()
            if date_scope == "Strictly previous dates (< current date)":
                scoped_C = C[C_dates < test_date]
            elif date_scope == "Different dates only (!= current date)":
                scoped_C = C[C_dates != test_date]
            else:
                scoped_C = C
        else:
            scoped_C = C

        for iteration in range(1, max_iterations + 1):
            current_tol = L[pd.to_numeric(L["Iteration No"], errors="coerce") == iteration]
            filtered_C = scoped_C.copy()
            for _, tol_row in current_tol.iterrows():
                col = tol_row["Match_tags"]
                min_tol = tol_row["Tolerance_minimum"]
                max_tol = tol_row["Tolerance_maximum"]
                if (
                    pd.isnull(col)
                    or col not in T.columns
                    or col not in C.columns
                    or col == "Timestamp"
                    or pd.isnull(min_tol)
                    or pd.isnull(max_tol)
                ):
                    continue
                val_t = row_t[col]
                if pd.isnull(val_t):
                    continue
                if col in decimal_dict:
                    decimals = int(decimal_dict[col])
                    val_t = round(val_t, decimals)
                    filtered_C[col] = pd.to_numeric(filtered_C[col], errors="coerce").round(decimals)
                filtered_C = filtered_C[
                    (filtered_C[col] >= val_t - min_tol) & (filtered_C[col] <= val_t + max_tol)
                ]
            if not filtered_C.empty:
                match_found = True
                matched_so_far += 1
                for _, matched_row in filtered_C.head(max_benchmarks).iterrows():
                    results.append(build_result(row_t, matched_row, T, C, L, match_tags, decimal_dict, iteration))
                break

        if not match_found:
            unmatched_so_far += 1
            tag_failed_text, remark, blocking_tags, fail_cat = diagnose_no_match(
                row_t, scoped_C, T, C, L, max_iterations, decimal_dict
            )
            results.append(
                build_no_match_result(
                    row_t, T, C, match_tags, decimal_dict, tag_failed_text, remark, blocking_tags, fail_cat
                )
            )

        if idx == 1 or idx == total_rows or (idx % update_step == 0):
            elapsed = max(0.01, time.perf_counter() - t_start)
            rate = idx / elapsed
            rem_sec = (total_rows - idx) / rate if rate > 0 else 0.0
            eta_str = f"~{rem_sec:.1f}s remaining" if rem_sec >= 0.5 else "Almost done..."
            pct = 15 + int((idx / max(1, total_rows)) * 65)
            ts_label = str(test_ts)[:16] if pd.notnull(test_ts) else f"Row {idx}"
            hud_slot.markdown(
                render_hud_html(
                    stage_text=f"Stage 2 / 4 — Tolerance Matching & Root-Cause Diagnostics (Row {idx:,} of {total_rows:,})",
                    pct=pct,
                    eta_text=eta_str,
                    left_comment=f"Evaluating Timestamp: <b>{esc(ts_label)}</b>",
                    right_comment=f"Matched: <b>{matched_so_far}</b> &nbsp;|&nbsp; Unmatched: <b>{unmatched_so_far}</b>",
                ),
                unsafe_allow_html=True,
            )

    return results


def filter_optimal_rows(df, L):
    perf_config = L[["performance_tag", "direction"]].dropna().drop_duplicates()
    if perf_config.empty:
        return df

    perf_tag = str(perf_config.iloc[0]["performance_tag"]).strip()
    direction = str(perf_config.iloc[0]["direction"]).strip().lower()
    perf_col = f"{perf_tag}_benchmark"
    if perf_col not in df.columns:
        st.warning(f"⚠️ Performance column '{perf_col}' not found - skipping optimal filtering.")
        return df

    perf_numeric = pd.to_numeric(df[perf_col], errors="coerce")
    matched_mask = perf_numeric.notna()
    matched_df = df[matched_mask].copy()
    unmatched_df = df[~matched_mask].copy()

    if not matched_df.empty:
        matched_df["_perf_num"] = perf_numeric[matched_mask]
        if direction == "minimize":
            optimal_df = matched_df.loc[matched_df.groupby("Timestamp_Actual")["_perf_num"].idxmin()].drop(columns=["_perf_num"])
        elif direction == "maximize":
            optimal_df = matched_df.loc[matched_df.groupby("Timestamp_Actual")["_perf_num"].idxmax()].drop(columns=["_perf_num"])
        else:
            raise ValueError(f"Unknown direction '{direction}' in performance config.")
    else:
        optimal_df = matched_df

    unmatched_latest = unmatched_df.sort_values("Timestamp_Actual").drop_duplicates(
        subset=["Timestamp_Actual"], keep="last"
    )

    return pd.concat(
        [optimal_df, unmatched_latest[~unmatched_latest["Timestamp_Actual"].isin(optimal_df["Timestamp_Actual"])]],
        ignore_index=True,
    ).sort_values("Timestamp_Actual").reset_index(drop=True)


def build_failure_summary_df(final_df: pd.DataFrame) -> pd.DataFrame:
    if "iteration_matched" not in final_df.columns:
        return pd.DataFrame()

    unmatched = final_df[final_df["iteration_matched"].astype(str) == "BENCHMARK NOT FOUND"].copy()
    total_unmatched = len(unmatched)
    if total_unmatched == 0:
        return pd.DataFrame()

    tag_records: dict[str, dict] = {}
    for _, row in unmatched.iterrows():
        raw_tags = str(row.get("_blocking_tags_str", "")).strip()
        b_tags = [t for t in raw_tags.split("||") if t] if raw_tags else ["[Unspecified]"]
        f_cat = str(row.get("_failure_category", "Unknown"))

        for tag in b_tags:
            if tag not in tag_records:
                tag_records[tag] = {
                    "Blocking Match Tag": tag,
                    "Unmatched Timestamps Count": 0,
                    "Primary Failure Cause": f_cat,
                }
            tag_records[tag]["Unmatched Timestamps Count"] += 1

    rows = []
    for tag, info in tag_records.items():
        cnt = info["Unmatched Timestamps Count"]
        rows.append({
            "Blocking Match Tag": tag,
            "Unmatched Timestamps Count": cnt,
            "% of Unmatched Timestamps": round((cnt / total_unmatched) * 100.0, 1),
            "Primary Failure Cause": info["Primary Failure Cause"],
        })

    return pd.DataFrame(rows).sort_values(
        by="Unmatched Timestamps Count", ascending=False
    ).reset_index(drop=True)


def process_results(results, T, C, L):
    df = pd.DataFrame(results)
    df.dropna(axis=1, how="all", inplace=True)
    df = df.loc[:, ~df.columns.str.contains("^Unnamed")]

    for col in [c for c in df.columns if c.endswith("Timestamp_benchmark")]:
        df[col] = df[col].astype("object").fillna("BENCHMARK NOT FOUND")

    lead_cols = [
        c for c in ["Timestamp_Actual", "Timestamp_benchmark", "Tag_Failed", "Benchmark_Remark"]
        if c in df.columns
    ]

    actual_bench_cols = []
    for col in T.columns:
        if col == "Timestamp":
            continue
        if f"{col}_Actual" in df.columns:
            actual_bench_cols.append(f"{col}_Actual")
        if f"{col}_benchmark" in df.columns:
            actual_bench_cols.append(f"{col}_benchmark")

    for col in C.columns:
        if col == "Timestamp":
            continue
        if col not in T.columns and f"{col}_benchmark" in df.columns:
            actual_bench_cols.append(f"{col}_benchmark")

    delta_cols = sorted([c for c in df.columns if c.endswith("_delta")])
    iter_cols = sorted([c for c in df.columns if c.startswith("matched_iteration_")])
    final_cols = lead_cols + actual_bench_cols + delta_cols + iter_cols
    if "iteration_matched" in df.columns:
        final_cols.append("iteration_matched")
    remaining = [c for c in df.columns if c not in final_cols]
    df = df[final_cols + remaining]
    return filter_optimal_rows(df, L)


def generate_plot_and_excel_bytes(df, used_L_df, failure_summary_df=None, plot_sheet_name="LinePlot"):
    export_df = df.drop(columns=[c for c in ["_blocking_tags_str", "_failure_category"] if c in df.columns]).copy()

    plot_df = export_df.copy()
    plot_df["Timestamp_Actual"] = pd.to_datetime(plot_df["Timestamp_Actual"], errors="coerce")
    plot_df = plot_df.dropna(subset=["Timestamp_Actual"])
    iter_cols = [col for col in plot_df.columns if col.startswith("matched_iteration_")]

    fig = None
    plot_buf = None

    if iter_cols and not plot_df.empty:
        fig, ax = plt.subplots(figsize=(10, 5))
        for col in iter_cols:
            numeric_series = pd.to_numeric(plot_df[col], errors="coerce")
            ax.plot(
                plot_df["Timestamp_Actual"],
                numeric_series,
                marker="o",
                markersize=4,
                label=col.replace("matched_iteration_", ""),
            )

        ax.set_ylabel("Iteration Number")
        ax.set_title("Match Tag Iterations")
        x_labels = plot_df["Timestamp_Actual"].dt.strftime("%d %b %y")
        ax.set_xticks(plot_df["Timestamp_Actual"])
        ax.set_xticklabels(x_labels, rotation=60)
        ax.grid(True, linestyle="--", alpha=0.4)
        ax.legend()
        plt.tight_layout()

        plot_buf = io.BytesIO()
        fig.savefig(plot_buf, format="png", dpi=150)
        plot_buf.seek(0)

    excel_buf = io.BytesIO()
    with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
        used_L_df.to_excel(writer, index=False, sheet_name="lbt_input")
        export_df.to_excel(writer, index=False, sheet_name="Results")
        if failure_summary_df is not None and not failure_summary_df.empty:
            failure_summary_df.to_excel(writer, index=False, sheet_name="Failure_Summary")

    if plot_buf is not None:
        excel_buf.seek(0)
        wb = load_workbook(excel_buf)
        ws = wb[plot_sheet_name] if plot_sheet_name in wb.sheetnames else wb.create_sheet(plot_sheet_name)
        img = Image(plot_buf)
        img.anchor = "A1"
        ws.add_image(img)

        final_excel_buf = io.BytesIO()
        wb.save(final_excel_buf)
        final_excel_buf.seek(0)
        return final_excel_buf, fig

    excel_buf.seek(0)
    return excel_buf, fig


# --------------------------------------------------------------------------- #
# CORE PLANTWATCH TREND EXPLORER FUNCTIONS
# --------------------------------------------------------------------------- #
@st.cache_data(show_spinner=False)
def sample_raw() -> pd.DataFrame:
    rng = np.random.default_rng(42)
    end = pd.Timestamp.now().floor("30min")
    idx = pd.date_range(end=end, periods=48 * 400, freq="30min")
    n = len(idx)
    t = np.arange(n)

    specs = [
        ("FT-101 Feed Flow", 420.0, 35.0, 18.0, 3.0, 0.05),
        ("TI-203 Reactor Temp", 182.0, -9.0, 2.5, 0.35, 0.04),
        ("PT-305 Header Pressure", 12.4, 0.9, 0.25, 0.05, 0.06),
        ("LI-410 Tank Level", 58.0, -6.0, 7.0, 0.9, 0.03),
        ("AI-512 Outlet pH", 7.1, 0.35, 0.12, 0.03, 0.08),
        ("VT-620 Vibration", 2.4, 1.3, 0.2, 0.08, 0.05),
        ("PWR-701 Power kW", 640.0, -45.0, 40.0, 6.0, 0.05),
        ("CT-808 Cooling Water Temp", 31.0, 2.4, 3.2, 0.3, 0.05),
    ]
    data = {"Timestamp": idx}
    for k, (name, base, drift, amp, sigma, theta) in enumerate(specs):
        eps = rng.normal(0, sigma, n)
        ou = np.zeros(n)
        for i in range(1, n):
            ou[i] = ou[i - 1] * (1 - theta) + eps[i]
        vals = (
            base
            + drift * t / n
            + amp * np.sin(2 * np.pi * t / 48 + k)
            + 0.4 * amp * np.sin(2 * np.pi * t / (48 * 7))
            + ou
        )
        for pos in rng.integers(500, n - 100, 6):
            width = int(rng.integers(6, 30))
            vals[pos:pos + width] += rng.choice([-1, 1]) * sigma * rng.uniform(6, 14)
        if "Level" in name:
            vals = np.clip(vals, 2, 98)
        s = pd.Series(vals)
        s[rng.random(n) < 0.004] = np.nan
        if k == 1:
            s.iloc[n - 600:n - 588] = np.nan
        data[name] = s.round(3).values
    return pd.DataFrame(data)


@st.cache_data(show_spinner=False)
def list_sheets(file_bytes: bytes) -> list[str]:
    return pd.ExcelFile(io.BytesIO(file_bytes)).sheet_names


@st.cache_data(show_spinner="Reading file…")
def read_table(file_bytes: bytes, filename: str, sheet: str | None) -> pd.DataFrame:
    bio = io.BytesIO(file_bytes)
    if filename.lower().endswith((".xlsx", ".xlsm")):
        df = pd.read_excel(bio, sheet_name=sheet if sheet is not None else 0)
    else:
        try:
            df = pd.read_csv(bio, low_memory=False)
        except Exception:
            try:
                df = pd.read_csv(io.BytesIO(file_bytes), sep=None, engine="python")
            except UnicodeDecodeError:
                df = pd.read_csv(io.BytesIO(file_bytes), low_memory=False, encoding="latin-1")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def detect_ts(raw: pd.DataFrame) -> str:
    for c in raw.columns:
        if pd.api.types.is_datetime64_any_dtype(raw[c]):
            return c
    for c in raw.columns:
        if any(h in str(c).lower() for h in ("timestamp", "datetime", "date", "time")):
            return c
    for c in raw.columns:
        if raw[c].dtype == object:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                p = pd.to_datetime(raw[c].head(50), errors="coerce")
            if p.notna().mean() > 0.9:
                return c
    return raw.columns[0]


def parse_ts(s: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(s):
        ts = s
    elif pd.api.types.is_numeric_dtype(s):
        med = s.dropna().median() if s.notna().any() else 0
        if 20000 < med < 80000:
            ts = pd.to_datetime(s, unit="D", origin="1899-12-30", errors="coerce")
        else:
            ts = pd.to_datetime(s, errors="coerce")
    else:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            ts = pd.to_datetime(s, errors="coerce")
            if ts.isna().mean() > 0.2:
                try:
                    ts2 = pd.to_datetime(s, errors="coerce", format="mixed")
                    if ts2.isna().sum() < ts.isna().sum():
                        ts = ts2
                except (ValueError, TypeError):
                    pass
    if getattr(ts.dt, "tz", None) is not None:
        ts = ts.dt.tz_localize(None)
    return ts


@st.cache_data(show_spinner="Preparing trend data…")
def prepare_trends_df(raw: pd.DataFrame, ts_col: str, fill_mode: str) -> pd.DataFrame:
    ts = parse_ts(raw[ts_col])
    nums = {}
    for c in raw.columns:
        if c in (ts_col, "Tag_Failed", "Benchmark_Remark", "_blocking_tags_str", "_failure_category"):
            continue
        col = raw[c]
        if pd.api.types.is_datetime64_any_dtype(col) or pd.api.types.is_bool_dtype(col):
            continue
        num = pd.to_numeric(col, errors="coerce")
        if num.notna().sum() >= 2:
            nums[c] = num.astype(float)
    if not nums:
        return pd.DataFrame()
    out = pd.DataFrame(nums)
    out.index = pd.DatetimeIndex(ts)
    out = out[~out.index.isna()]
    if out.empty:
        return out
    out = out.groupby(level=0).mean().sort_index()
    if fill_mode.startswith("Linear"):
        out = out.interpolate(method="time", limit_direction="both")
    elif fill_mode.startswith("Forward"):
        out = out.ffill().bfill()
    return out


def downsample(s: pd.Series, max_pts: int = 15000) -> pd.Series:
    n = len(s)
    if n <= max_pts:
        return s
    keep = [np.linspace(0, n - 1, max_pts).astype(int)]
    if s.notna().any():
        keep.append(np.array([int(np.nanargmin(s.values)), int(np.nanargmax(s.values))]))
    return s.iloc[np.unique(np.concatenate(keep))]


def _scatter_style(chart_type: str, color: str, n_pts: int) -> dict:
    mk_size = 6 if n_pts <= 150 else (4.5 if n_pts <= 600 else 3.2)
    if chart_type == "Smooth Line (Spline)":
        return dict(mode="lines", line=dict(color=color, width=2.2, shape="spline", smoothing=0.85))
    if chart_type == "Line with Markers":
        return dict(
            mode="lines+markers",
            line=dict(color=color, width=1.8),
            marker=dict(size=mk_size, color=color, line=dict(color="#fff", width=0.8)),
        )
    if chart_type == "Area (Filled)":
        return dict(
            mode="lines",
            line=dict(color=color, width=2.0),
            fill="tozeroy",
            fillcolor=rgba(color, 0.16),
        )
    if chart_type == "Scatter (Points Only)":
        return dict(
            mode="markers",
            marker=dict(size=mk_size + 1.2, color=color, opacity=0.85),
        )
    if chart_type == "Step (Hold Last Value)":
        return dict(mode="lines", line=dict(color=color, width=2.0, shape="hv"))
    return dict(mode="lines", line=dict(color=color, width=2.1))


def build_multi_figure(
    df: pd.DataFrame,
    selected_tags: list[str],
    show_mean: bool,
    separate_axes: bool,
    chart_type: str,
    chart_height: int,
) -> go.Figure:
    fig = go.Figure()
    n_tags = len(selected_tags)
    is_bar = chart_type == "Column / Bar"
    max_pts = 500 if is_bar else 15000

    if separate_axes and n_tags > 1:
        axis_step = 0.058
        x_start = min(0.45, (n_tags - 1) * axis_step)
    else:
        axis_step = 0.0
        x_start = 0.0

    end_ts = df.index[-1]
    start_ts = max(df.index[0], end_ts - pd.Timedelta(days=30))
    extra_yaxes: dict[str, dict] = {}

    if n_tags == 1:
        tag = selected_tags[0]
        color = PALETTE[0]
        s_plot = df[tag]
        s = s_plot.dropna()
        if len(s) >= 2:
            y_min, y_max = float(s.min()), float(s.max())
            pad = (y_max - y_min) * 0.12 or abs(y_max) * 0.05 or 1.0
            lo = min(0.0, y_min - pad) if is_bar else (y_min - pad)
            hi = y_max + pad
            sp = downsample(s_plot, max_pts=max_pts)
            safe = tag.replace("<", "‹").replace(">", "›")

            if is_bar:
                fig.add_trace(go.Bar(
                    x=sp.index, y=sp.values, name=tag,
                    marker_color=rgba(color, 0.85),
                    hovertemplate=f"%{{y:,.2f}}<extra>{safe}</extra>",
                    showlegend=True,
                ))
            elif chart_type == "Line":
                fig.add_trace(go.Scatter(
                    x=sp.index, y=np.full(len(sp), lo), mode="lines",
                    line=dict(width=0), hoverinfo="skip", showlegend=False
                ))
                main_kwargs = dict(
                    x=sp.index, y=sp.values, mode="lines", name=tag,
                    line=dict(color=color, width=2.2),
                    hovertemplate=f"%{{y:,.2f}}<extra>{safe}</extra>",
                    fill="tonexty", showlegend=True,
                )
                try:
                    fig.add_trace(go.Scatter(
                        **main_kwargs,
                        fillgradient=dict(
                            type="vertical", start=lo, stop=y_max,
                            colorscale=[[0, rgba(color, 0.0)], [1, rgba(color, 0.22)]]
                        ),
                    ))
                except (ValueError, TypeError):
                    fig.add_trace(go.Scatter(**main_kwargs, fillcolor=rgba(color, 0.08)))
            else:
                style_kw = _scatter_style(chart_type, color, len(sp))
                if chart_type == "Area (Filled)":
                    fig.add_trace(go.Scatter(
                        x=sp.index, y=np.full(len(sp), lo), mode="lines",
                        line=dict(width=0), hoverinfo="skip", showlegend=False
                    ))
                    style_kw["fill"] = "tonexty"
                fig.add_trace(go.Scatter(
                    x=sp.index, y=sp.values, name=tag,
                    hovertemplate=f"%{{y:,.2f}}<extra>{safe}</extra>",
                    showlegend=True,
                    **style_kw,
                ))

            if not is_bar:
                fig.add_trace(go.Scatter(
                    x=[s.index[-1]], y=[s.iloc[-1]], mode="markers", hoverinfo="skip",
                    marker=dict(size=7, color=color, line=dict(color="#fff", width=2)),
                    cliponaxis=False, showlegend=False
                ))

            if show_mean:
                m_val = float(s.mean())
                fig.add_hline(
                    y=m_val, line_dash="dash", line_color="#9A9CA8", line_width=1.2,
                    annotation_text=f"Mean: {fmt(m_val)}",
                    annotation_position="top right",
                    annotation_font=dict(size=11, color=GREY),
                )
            y_axis_cfg = dict(
                range=[lo, hi], side="left", showgrid=True, gridcolor=FAINT, gridwidth=1,
                zeroline=False, showline=True, linecolor=rgba(color, 0.45), linewidth=1.5,
                fixedrange=False, tickfont=dict(color=color, size=11)
            )
        else:
            y_axis_cfg = dict(side="left", showgrid=True, gridcolor=FAINT)
    else:
        for idx, tag in enumerate(selected_tags):
            color = PALETTE[idx % len(PALETTE)]
            s_plot = df[tag]
            s = s_plot.dropna()
            if len(s) < 2:
                continue
            sp = downsample(s_plot, max_pts=max_pts)
            safe = tag.replace("<", "‹").replace(">", "›")

            y_min, y_max = float(s.min()), float(s.max())
            pad = (y_max - y_min) * 0.10 or abs(y_max) * 0.05 or 1.0
            lo = min(0.0, y_min - pad) if is_bar else (y_min - pad)
            hi = y_max + pad

            use_sep = separate_axes and idx > 0
            yaxis_id = f"y{idx + 1}" if use_sep else "y"
            yref_id = f"y{idx + 1}" if use_sep else "y"

            if is_bar:
                bar_kwargs = dict(
                    x=sp.index, y=sp.values, name=tag,
                    marker_color=rgba(color, 0.82),
                    hovertemplate=f"%{{y:,.2f}}<extra>{safe}</extra>",
                    showlegend=True,
                )
                if use_sep:
                    bar_kwargs["yaxis"] = yaxis_id
                fig.add_trace(go.Bar(**bar_kwargs))
            else:
                style_kw = _scatter_style(chart_type, color, len(sp))
                trace_kwargs = dict(
                    x=sp.index, y=sp.values, name=tag,
                    hovertemplate=f"%{{y:,.2f}}<extra>{safe}</extra>",
                    showlegend=True,
                    **style_kw,
                )
                if use_sep:
                    trace_kwargs["yaxis"] = yaxis_id
                fig.add_trace(go.Scatter(**trace_kwargs))

                mk_kwargs = dict(
                    x=[s.index[-1]], y=[s.iloc[-1]], mode="markers", hoverinfo="skip",
                    marker=dict(size=6, color=color, line=dict(color="#fff", width=1.5)),
                    cliponaxis=False, showlegend=False,
                )
                if use_sep:
                    mk_kwargs["yaxis"] = yaxis_id
                fig.add_trace(go.Scatter(**mk_kwargs))

            if show_mean:
                m_val = float(s.mean())
                fig.add_hline(
                    y=m_val, yref=yref_id,
                    line_dash="dot", line_color=rgba(color, 0.55), line_width=1.1
                )

            if use_sep:
                ax_pos = max(0.0, x_start - idx * axis_step)
                extra_yaxes[f"yaxis{idx + 1}"] = dict(
                    overlaying="y",
                    side="left",
                    anchor="free",
                    position=ax_pos,
                    range=[lo, hi],
                    showgrid=False,
                    zeroline=False,
                    showline=True,
                    linecolor=rgba(color, 0.55),
                    linewidth=1.5,
                    fixedrange=False,
                    tickfont=dict(color=color, size=10.5),
                )

        first_color = PALETTE[0] if separate_axes else SLATE
        y_axis_cfg = dict(
            side="left",
            showgrid=True,
            gridcolor=FAINT,
            gridwidth=1,
            zeroline=False,
            showline=True,
            linecolor=rgba(first_color, 0.55) if separate_axes else "#DCDEE4",
            linewidth=1.5 if separate_axes else 1.2,
            fixedrange=False,
            tickfont=dict(color=first_color, size=11),
            title=dict(text="Shared Y-Axis", font=dict(size=11, color=GREY)) if not separate_axes else None,
        )
        if separate_axes:
            s0 = df[selected_tags[0]].dropna()
            if len(s0) >= 2:
                y0_min, y0_max = float(s0.min()), float(s0.max())
                pad0 = (y0_max - y0_min) * 0.10 or abs(y0_max) * 0.05 or 1.0
                lo0 = min(0.0, y0_min - pad0) if is_bar else (y0_min - pad0)
                y_axis_cfg["range"] = [lo0, y0_max + pad0]

    layout = dict(
        height=chart_height,
        margin=dict(l=12, r=12, t=38, b=16),
        paper_bgcolor="#fff",
        plot_bgcolor="#fff",
        barmode="group",
        hovermode="x unified",
        spikedistance=-1,
        hoverdistance=-1,
        dragmode="zoom",
        showlegend=True,
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.08,
            xanchor="left",
            x=x_start,
            bgcolor="rgba(255,255,255,0.85)",
            font=dict(size=12, color=SLATE),
            itemclick="toggle",
            itemdoubleclick="toggleothers",
        ),
        font=dict(family="Inter, Roboto, sans-serif", color=GREY, size=12),
        hoverlabel=dict(bgcolor="#fff", bordercolor=BORDER, font=dict(color=SLATE, size=12)),
        xaxis=dict(
            domain=[x_start, 1.0],
            range=[start_ts, end_ts],
            type="date",
            visible=True,
            showticklabels=True,
            showgrid=True,
            gridcolor="#F8F9FA",
            gridwidth=1,
            zeroline=False,
            showline=True,
            linecolor="#DCDEE4",
            linewidth=1.2,
            ticks="outside",
            ticklen=4,
            tickcolor="#DCDEE4",
            fixedrange=False,
            showspikes=True,
            spikemode="across",
            spikesnap="cursor",
            spikethickness=1,
            spikedash="dot",
            spikecolor="#B5B7C0",
            hoverformat="%d %b %Y, %H:%M",
            tickfont=dict(color="#5A5D6E", size=11),
            automargin=True,
            rangeselector=dict(
                bgcolor="#F4F5F7",
                activecolor="#5367FF",
                bordercolor="#ECEDEF",
                borderwidth=1,
                font=dict(size=11, color=SLATE),
                x=x_start,
                y=1.01,
                xanchor="left",
                yanchor="bottom",
                buttons=[
                    dict(count=1, label="1D", step="day", stepmode="backward"),
                    dict(count=7, label="1W", step="day", stepmode="backward"),
                    dict(count=1, label="1M", step="month", stepmode="backward"),
                    dict(count=3, label="3M", step="month", stepmode="backward"),
                    dict(count=6, label="6M", step="month", stepmode="backward"),
                    dict(count=1, label="1Y", step="year", stepmode="backward"),
                    dict(step="all", label="ALL"),
                ],
            ),
            rangeslider=dict(
                visible=True,
                thickness=0.08,
                bgcolor="#F8F9FB",
                bordercolor="#ECEDEF",
                borderwidth=1,
            ),
        ),
        yaxis=y_axis_cfg,
        **extra_yaxes,
    )

    fig.update_layout(**layout)
    return fig


def stat_card(label: str, value: str, sub: str = "") -> str:
    return (
        f'<div class="gw-card"><div class="gw-label">{label}</div>'
        f'<div class="gw-value">{value}</div><div class="gw-sub">{sub}</div></div>'
    )


def range_bar(low: float, high: float, cur: float, color: str) -> str:
    pos = 50.0 if high == low else (cur - low) / (high - low) * 100
    pos = min(max(pos, 4.0), 96.0)
    return (
        '<div class="gw-range-box"><div class="gw-range-row">'
        f'<div class="gw-range-end"><div class="gw-label">Dataset Min</div><div class="gw-value">{fmt(low)}</div></div>'
        '<div class="gw-range-mid">'
        f'<div class="gw-pointer" style="left:{pos:.1f}%"><span class="gw-bubble">Latest: {fmt(cur)}</span>'
        f'<span class="gw-tri" style="border-top-color:{color}"></span></div>'
        '<div class="gw-track"></div></div>'
        f'<div class="gw-range-end right"><div class="gw-label">Dataset Max</div><div class="gw-value">{fmt(high)}</div></div>'
        '</div></div>'
    )


# --------------------------------------------------------------------------- #
# WORKSPACE 1: PLANTWATCH FULL-CANVAS TREND EXPLORER
# --------------------------------------------------------------------------- #
def _pw_remove_tag(tag: str) -> None:
    cur = [t for t in st.session_state.get("pw_selected_tags", []) if t != tag]
    if cur:
        st.session_state["pw_selected_tags"] = cur


def _pw_on_merge_toggle() -> None:
    merged = st.session_state.get("pw_merge_y_axes_quick", False)
    st.session_state["pw_separate_axes"] = not merged


def _pw_on_separate_toggle() -> None:
    sep = st.session_state.get("pw_separate_axes", True)
    st.session_state["pw_merge_y_axes_quick"] = not sep


def _pw_handle_upload(up_file) -> None:
    if up_file is None:
        return
    file_sig = (up_file.name, up_file.size)
    if st.session_state.get("pw_last_uploaded_sig") == file_sig:
        return
    st.session_state["pw_last_uploaded_sig"] = file_sig
    st.session_state["pw_uploaded_bytes"] = up_file.getvalue()
    st.session_state["pw_uploaded_name"] = up_file.name
    st.session_state.pop("pw_linked_df", None)
    st.session_state.pop("pw_linked_src", None)
    if up_file.name.lower().endswith((".xlsx", ".xlsm")):
        sheets = list_sheets(up_file.getvalue())
        st.session_state["pw_active_sheet"] = sheets[0]
    else:
        st.session_state["pw_active_sheet"] = None
    st.session_state.pop("pw_selected_tags", None)
    st.session_state.pop("pw_inspect_tag", None)
    st.rerun()


def render_plantwatch_workspace() -> None:
    if "pw_drawer_open" not in st.session_state:
        st.session_state["pw_drawer_open"] = False
    if "pw_separate_axes" not in st.session_state:
        st.session_state["pw_separate_axes"] = True
    if "pw_merge_y_axes_quick" not in st.session_state:
        st.session_state["pw_merge_y_axes_quick"] = not st.session_state["pw_separate_axes"]

    linked_df = st.session_state.get("pw_linked_df")
    up_bytes = st.session_state.get("pw_uploaded_bytes")
    up_name = st.session_state.get("pw_uploaded_name")
    sheet = st.session_state.get("pw_active_sheet")

    try:
        if linked_df is not None:
            raw = linked_df.copy()
            src = st.session_state.get("pw_linked_src", "LBT Benchmarking Dataset")
        elif up_bytes is not None and up_name:
            raw = read_table(up_bytes, up_name, sheet)
            src = up_name
        else:
            raw, src = sample_raw(), "Built-in sample data"
    except Exception as exc:  # noqa: BLE001
        st.error(f"Could not read file: {exc}")
        return

    cols = list(raw.columns)
    default_ts = detect_ts(raw)
    ts_col = st.session_state.get("pw_ts_col") if st.session_state.get("pw_ts_col") in cols else default_ts
    fill_mode = st.session_state.get("pw_fill_mode", FILL_MODES[0])

    df = prepare_trends_df(raw, ts_col, fill_mode)
    if df.empty or len(df) < 2:
        st.session_state["pw_drawer_open"] = True
        st.error("No usable numeric tags found (needs at least 2 timestamps). Click **📂 Data Source** or open **☰ Parameters**.")

    tags = list(df.columns) if not df.empty else []

    if "pw_selected_tags" in st.session_state:
        valid_sel = [t for t in st.session_state["pw_selected_tags"] if t in tags]
        st.session_state["pw_selected_tags"] = valid_sel if valid_sel else ([tags[0]] if tags else [])
    elif tags:
        st.session_state["pw_selected_tags"] = [tags[0]]

    c_search_drop, c_up, c_menu = st.columns([4.8, 1.0, 1.1], vertical_alignment="center")
    with c_search_drop:
        st.markdown('<div class="pw-clean-search">', unsafe_allow_html=True)
        selected_tags = st.multiselect(
            "Search trends",
            options=tags,
            key="pw_selected_tags",
            placeholder="🔍 Search trends (e.g., Temp, Flow, _Actual, _benchmark, Inferred)...",
            label_visibility="collapsed",
        )
        st.markdown("</div>", unsafe_allow_html=True)

    if not selected_tags and tags:
        selected_tags = [tags[0]]
        st.session_state["pw_selected_tags"] = selected_tags

    components.html(PERSISTENT_SEARCH_JS, height=0, width=0)

    with c_up.popover("📂 Data Source", **BTN_KW):
        lbt_sources = []
        if "final_df" in st.session_state:
            lbt_sources.append("LBT Results (Optimal Benchmarks)")
        if "T_raw" in st.session_state:
            lbt_sources.append("LBT Test Data (test_data)")
        if "C_raw" in st.session_state:
            lbt_sources.append("LBT Clean Baseline (clean_data)")

        if lbt_sources:
            picked_lbt = st.selectbox("Load from LBT Session", ["— Keep current —"] + lbt_sources, key="pw_lbt_src_pick")
            if picked_lbt != "— Keep current —":
                if picked_lbt == "LBT Results (Optimal Benchmarks)":
                    st.session_state["pw_linked_df"] = st.session_state["final_df"].copy()
                elif picked_lbt == "LBT Test Data (test_data)":
                    st.session_state["pw_linked_df"] = st.session_state["T_raw"].copy()
                elif picked_lbt == "LBT Clean Baseline (clean_data)":
                    st.session_state["pw_linked_df"] = st.session_state["C_raw"].copy()
                st.session_state["pw_linked_src"] = picked_lbt
                st.session_state.pop("pw_selected_tags", None)
                st.rerun()
            st.divider()

        up_top = st.file_uploader("Upload Excel (.xlsx) or CSV", type=["xlsx", "xlsm", "csv"], key="pw_uploader_top")
        _pw_handle_upload(up_top)
        if linked_df is None and up_bytes is not None and up_name and up_name.lower().endswith((".xlsx", ".xlsm")):
            sheets_top = list_sheets(up_bytes)
            if len(sheets_top) > 1:
                st.selectbox("Select Sheet", sheets_top, key="pw_active_sheet")
        st.caption(f"Active: **{src}** ({len(raw):,} rows)")

    drawer_open = st.session_state.get("pw_drawer_open", False)
    if c_menu.button(
        "✕ Close" if drawer_open else "☰ Parameters",
        key="pw_toggle_drawer_btn",
        type="primary" if drawer_open else "secondary",
        **BTN_KW,
    ):
        st.session_state["pw_drawer_open"] = not drawer_open
        st.rerun()

    if df.empty or len(df) < 2:
        return

    if linked_df is not None:
        raw = render_inferred_column_builder(raw, state_key="pw_linked_df", key_prefix="pw_linked")
        df = prepare_trends_df(raw, ts_col, fill_mode)
        tags = list(df.columns)

    show_mean = st.session_state.get("pw_show_mean", True)
    separate_axes = st.session_state.get("pw_separate_axes", True)
    chart_type = st.session_state.get("pw_chart_type", CHART_TYPES[0])

    if drawer_open:
        chart_pane, drawer_pane = st.columns([2.15, 1.0], gap="large", vertical_alignment="top")
    else:
        chart_pane = st.container()
        drawer_pane = None

    if drawer_open and drawer_pane is not None:
        with drawer_pane:
            with st.expander("📂 Timestamp & Missing Value Settings", expanded=False):
                sc1, sc2 = st.columns(2)
                sc1.selectbox("Timestamp col", cols, index=cols.index(ts_col), key="pw_ts_col")
                sc2.selectbox("Missing values", FILL_MODES, key="pw_fill_mode")
                st.caption(f"**{src}** · {len(raw):,} rows")

            st.markdown('<div class="gw-pane-title">Chart Style, Axes & Statistics</div>', unsafe_allow_html=True)

            ct_col, ins_col = st.columns(2)
            chart_type = ct_col.selectbox("Trend Type", CHART_TYPES, key="pw_chart_type", label_visibility="collapsed")
            inspect_tag = (
                ins_col.selectbox("Inspect tag", selected_tags, key="pw_inspect_tag", label_visibility="collapsed")
                if len(selected_tags) > 1 else selected_tags[0]
            )

            t_ax, t_mn = st.columns(2)
            separate_axes = t_ax.toggle("Separate Y-axes", key="pw_separate_axes", on_change=_pw_on_separate_toggle)
            show_mean = t_mn.toggle("Show mean lines", value=show_mean, key="pw_show_mean")

            idx_color = PALETTE[selected_tags.index(inspect_tag) % len(PALETTE)]
            s_stat = df[inspect_tag].dropna()
            if len(s_stat) >= 2:
                end_val = float(s_stat.iloc[-1])
                mean_val = float(s_stat.mean())
                mn_val = float(s_stat.min())
                mx_val = float(s_stat.max())
                n = len(s_stat)
                q25, q75 = float(s_stat.quantile(0.25)), float(s_stat.quantile(0.75))
                std = float(s_stat.std(ddof=1))
                var = float(s_stat.var(ddof=1))

                st.markdown(range_bar(mn_val, mx_val, end_val, idx_color), unsafe_allow_html=True)
                cards = [
                    stat_card("Mean (Average)", fmt(mean_val), "Arithmetic average"),
                    stat_card("Median", fmt(s_stat.median()), "50th percentile"),
                    stat_card("Dataset Min", fmt(mn_val), f"{fmt_ts_short(s_stat.idxmin())}"),
                    stat_card("Dataset Max", fmt(mx_val), f"{fmt_ts_short(s_stat.idxmax())}"),
                    stat_card("Std Deviation (σ)", fmt(std), "Sample (n − 1)"),
                    stat_card("Variance (σ²)", fmt(var), "Sample (n − 1)"),
                    stat_card("Range (Max − Min)", fmt(mx_val - mn_val), f"IQR <b>{fmt(q75 - q25)}</b>"),
                    stat_card("95th Percentile", fmt(s_stat.quantile(0.95)), f"Samples (N) <b>{n:,}</b>"),
                ]
                st.markdown(f'<div class="gw-grid-pane">{"".join(cards)}</div>', unsafe_allow_html=True)

    with chart_pane:
        badges = []
        for idx, t in enumerate(selected_tags):
            color = PALETTE[idx % len(PALETTE)]
            st_ser = df[t].dropna()
            if len(st_ser) >= 1:
                last_v = fmt(float(st_ser.iloc[-1]))
                avg_v = fmt(float(st_ser.mean()))
                badges.append(
                    f'<div class="gw-leg-item">'
                    f'<span class="gw-leg-dot" style="background:{color}"></span>'
                    f'<span class="gw-leg-name">{esc(t)}</span>'
                    f'<span class="gw-leg-stat">Latest <b>{last_v}</b> · Mean <b>{avg_v}</b></span>'
                    f'</div>'
                )
        axis_mode_label = "Shared Y-Axis" if (len(selected_tags) > 1 and not separate_axes) else "Multi Y-Axes"
        window_info = (
            f"{chart_type} · {axis_mode_label if len(selected_tags) > 1 else 'Single Y-Axis'} · "
            f"{fmt_ts(df.index[0])} → {fmt_ts(df.index[-1])}"
        )
        legend_html = (
            f'<div class="gw-legend-strip">{"".join(badges)}'
            f'<span class="gw-window-badge">{window_info}</span></div>'
        )

        if len(selected_tags) > 1:
            leg_col, merge_col = st.columns([5.6, 1.15], vertical_alignment="center")
            leg_col.markdown(legend_html, unsafe_allow_html=True)
            merge_col.toggle(
                "Merge Y-axes",
                key="pw_merge_y_axes_quick",
                on_change=_pw_on_merge_toggle,
                help="Combine all selected trends onto one shared Y-axis scale.",
            )
            separate_axes = not st.session_state.get("pw_merge_y_axes_quick", False)

            rem_cols = st.columns(min(len(selected_tags), 8))
            for idx, t in enumerate(selected_tags):
                rem_cols[idx % 8].button(
                    f"✕ {t}",
                    key=f"pw_rem_chip_{t}",
                    on_click=_pw_remove_tag,
                    args=(t,),
                    help=f"Remove {t} from chart",
                    **BTN_KW,
                )
        else:
            st.markdown(legend_html, unsafe_allow_html=True)

        fig = build_multi_figure(
            df,
            selected_tags,
            show_mean=show_mean,
            separate_axes=separate_axes,
            chart_type=chart_type,
            chart_height=500,
        )
        st.plotly_chart(
            fig,
            key="pw_main_chart",
            config={
                "displayModeBar": "hover",
                "scrollZoom": True,
                "displaylogo": False,
                "modeBarButtonsToRemove": ["select2d", "lasso2d", "autoScale2d"],
            },
            **PLOT_KW,
        )


# --------------------------------------------------------------------------- #
# MODAL POPUPS & DIALOG CALLBACKS
# --------------------------------------------------------------------------- #
def _clear_lbt_results() -> None:
    """Clears generated results and hides the top-right Results button on reset or new upload."""
    st.session_state.pop("final_df", None)
    st.session_state.pop("failure_summary_df", None)
    st.session_state.pop("used_L_df", None)
    st.session_state.pop("excel_bytes", None)
    st.session_state.pop("fig", None)
    st.session_state.pop("metrics", None)
    st.session_state["lbt_results_revealed"] = False


def _cb_reveal_results() -> None:
    """Callback for 'Open Result' inside modal: sets flag so results render below and closes modal."""
    st.session_state["lbt_results_revealed"] = True


def _cb_hide_results() -> None:
    """Callback to collapse results dashboard back into the top-right Results pill."""
    st.session_state["lbt_results_revealed"] = False


def _cb_close_upload_ok() -> None:
    """Callback for 'OK' inside Upload modal: closes dialog cleanly."""
    st.session_state["upload_modal_closed"] = True


@st.dialog("📥 Upload Input Excel Workbook", width="large")
def modal_upload_excel() -> None:
    st.caption("Select your Excel workbook containing `test_data`, `clean_data`, and `lbt_input` sheets.")
    c1, c2, c3 = st.columns(3)
    sheet_t = c1.text_input("Test Data Sheet", value=st.session_state.get("sheet_t", "test_data"))
    sheet_c = c2.text_input("Clean Data Sheet", value=st.session_state.get("sheet_c", "clean_data"))
    sheet_l = c3.text_input("LBT Config Sheet", value=st.session_state.get("sheet_l", "lbt_input"))

    up_file = st.file_uploader("Choose Excel File (.xlsx / .xls)", type=["xlsx", "xls"], key="modal_lbt_uploader")
    if up_file is not None:
        file_sig = (up_file.name, up_file.size, sheet_t, sheet_c, sheet_l)
        if st.session_state.get("last_loaded_file_sig") != file_sig:
            try:
                T_raw, C_raw, L_raw = load_sheets(up_file, sheet_t, sheet_c, sheet_l)
                available_tags = [c for c in C_raw.columns if c != "Timestamp"]
                parsed_cfg = parse_lbt_to_state(L_raw, available_tags)

                st.session_state["last_loaded_file_sig"] = file_sig
                st.session_state["uploaded_filename"] = up_file.name
                st.session_state["sheet_t"] = sheet_t
                st.session_state["sheet_c"] = sheet_c
                st.session_state["sheet_l"] = sheet_l
                st.session_state["T_raw"] = T_raw
                st.session_state["C_raw"] = C_raw
                st.session_state["L_raw"] = L_raw
                st.session_state["available_tags"] = available_tags
                st.session_state["cfg"] = parsed_cfg
                st.session_state["active_iter_expanded"] = None

                st.session_state["lbt_feed_tag"] = "feed_MMSCFD" if "feed_MMSCFD" in available_tags else available_tags[0]
                st.session_state.setdefault("lbt_feed_min", 180.0)
                st.session_state.setdefault("lbt_feed_max", 250.0)
                st.session_state.setdefault("lbt_max_benchmarks", 10)
                st.session_state.setdefault("lbt_date_scope", DATE_SCOPE_OPTIONS[0])
                _clear_lbt_results()
            except Exception as exc:  # noqa: BLE001
                st.error(f"❌ Could not read sheets: {exc}")

    if "T_raw" in st.session_state and st.session_state.get("uploaded_filename"):
        st.success(
            f"Loaded **{st.session_state['uploaded_filename']}** "
            f"({len(st.session_state['T_raw']):,} test rows, {len(st.session_state['C_raw']):,} clean rows)."
        )

    st.button("OK", type="primary", key="upload_modal_ok_btn", on_click=_cb_close_upload_ok, **BTN_KW)


@st.dialog("1️⃣ Feed Stability & Matching Rules", width="large")
def modal_feed_stability() -> None:
    available_tags = st.session_state["available_tags"]
    cur_feed = st.session_state.get("lbt_feed_tag", available_tags[0])
    feed_idx = available_tags.index(cur_feed) if cur_feed in available_tags else 0

    c1, c2, c3, c4 = st.columns([2, 1, 1, 1])
    new_feed = c1.selectbox(
        "Feed Stability Tag",
        options=available_tags,
        index=feed_idx,
        help="Column in clean_data used to filter stable historical operating periods.",
    )
    new_min = c2.number_input("Min Stable Feed", value=float(st.session_state.get("lbt_feed_min", 180.0)), step=5.0)
    new_max = c3.number_input("Max Stable Feed", value=float(st.session_state.get("lbt_feed_max", 250.0)), step=5.0)
    new_max_b = c4.number_input(
        "Max Benchmarks / Match",
        min_value=1,
        max_value=100,
        value=int(st.session_state.get("lbt_max_benchmarks", 10)),
        step=1,
    )

    cur_scope = st.session_state.get("lbt_date_scope", DATE_SCOPE_OPTIONS[0])
    scope_idx = DATE_SCOPE_OPTIONS.index(cur_scope) if cur_scope in DATE_SCOPE_OPTIONS else 0
    new_scope = st.radio(
        "Benchmark Date Scope",
        options=DATE_SCOPE_OPTIONS,
        index=scope_idx,
        help="Choose which calendar dates in clean_data can be searched for each test record.",
    )

    if st.button("OK — Apply Stability & Matching Rules", type="primary", **BTN_KW):
        st.session_state["lbt_feed_tag"] = new_feed
        st.session_state["lbt_feed_min"] = new_min
        st.session_state["lbt_feed_max"] = new_max
        st.session_state["lbt_max_benchmarks"] = new_max_b
        st.session_state["lbt_date_scope"] = new_scope
        st.rerun()


@st.dialog("2️⃣ Optimization Objective & Active Match Tags", width="large")
def modal_optimization_objective() -> None:
    cfg = st.session_state["cfg"]
    available_tags = st.session_state["available_tags"]

    k1, k2 = st.columns([2, 1])
    perf_idx = available_tags.index(cfg["perf_tag"]) if cfg["perf_tag"] in available_tags else 0
    new_perf = k1.selectbox(
        "Target Performance Tag (KPI)",
        options=available_tags,
        index=perf_idx,
        help="Benchmark parameter used to pick the single optimal historical row per timestamp.",
    )
    dir_opts = ["minimize", "maximize"]
    new_dir = k2.selectbox(
        "Optimization Direction",
        options=dir_opts,
        index=dir_opts.index(cfg["direction"]),
    )

    new_tags = st.multiselect(
        "Active Match Tags (Tags compared across iterations)",
        options=available_tags,
        default=[t for t in cfg["tags"] if t in available_tags],
    )

    if st.button("OK — Save Objective & Match Tags", type="primary", **BTN_KW):
        cfg["perf_tag"] = new_perf
        cfg["direction"] = new_dir
        cfg["tags"] = new_tags
        for t in new_tags:
            cfg["decimals"].setdefault(t, 2)
            for it in cfg["iterations"]:
                cfg["iterations"][it].setdefault(t, {"min": 0.0, "max": 0.0})
        st.rerun()


@st.dialog("🎉 Benchmarking Result Generated", width="large")
def modal_result_ready() -> None:
    metrics = st.session_state.get("metrics", {})
    test_rows = metrics.get("test_rows", 0)
    matched_rows = metrics.get("matched_rows", 0)
    unmatched_rows = test_rows - matched_rows
    match_rate = round((matched_rows / test_rows) * 100, 1) if test_rows > 0 else 0.0

    st.success(
        f"Benchmarking analysis completed! **{matched_rows} / {test_rows}** timestamps matched "
        f"(**{match_rate}%** success rate, **{unmatched_rows}** unmatched)."
    )

    c_open, c_dl, c_close = st.columns([1.2, 1.4, 0.9], vertical_alignment="center")
    c_open.button(
        "📊 Open Result",
        type="primary",
        key="dlg_open_res_btn",
        on_click=_cb_reveal_results,
        **BTN_KW,
    )

    if "excel_bytes" in st.session_state:
        c_dl.download_button(
            label="⬇️ Download Result",
            data=st.session_state["excel_bytes"],
            file_name="Cryo_LBT_Result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dlg_dl_res_btn",
            **BTN_KW,
        )

    c_close.button(
        "✕ Close",
        key="dlg_close_res_btn",
        on_click=_cb_close_upload_ok,
        **BTN_KW,
    )


# --------------------------------------------------------------------------- #
# WORKSPACE 2: CRYO LBT BENCHMARKING STUDIO (TILE DASHBOARD)
# --------------------------------------------------------------------------- #
def render_lbt_workspace(run_clicked: bool = False) -> None:
    has_data = "cfg" in st.session_state

    # ---- Top Row: 3 Compact Tiles (Upload | Feed Stability | Optimization Objective) ---- #
    t_col1, t_col2, t_col3 = st.columns(3, gap="medium")

    # Tile 1: Upload File
    with t_col1:
        with st.container(border=True):
            if has_data:
                fname = esc(st.session_state.get("uploaded_filename", "Workbook.xlsx"))
                t_len = len(st.session_state["T_raw"])
                c_len = len(st.session_state["C_raw"])
                st.markdown(
                    f'<div class="lbt-tile-header">'
                    f'<span class="lbt-tile-title">📥 Input Excel Workbook</span>'
                    f'<span class="lbt-tile-badge ok">Loaded</span>'
                    f'</div>'
                    f'<div class="lbt-tile-body">'
                    f'File: <b>{fname}</b><br>'
                    f'Test rows: <b>{t_len:,}</b> &nbsp;·&nbsp; Clean rows: <b>{c_len:,}</b>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
            else:
                st.markdown(
                    '<div class="lbt-tile-header">'
                    '<span class="lbt-tile-title">📥 Input Excel Workbook</span>'
                    '<span class="lbt-tile-badge">Step 1</span>'
                    '</div>'
                    '<div class="lbt-tile-body">'
                    'No workbook uploaded yet.<br>Click below to upload <b>.xlsx</b> &amp; configure sheets.'
                    '</div>',
                    unsafe_allow_html=True,
                )
            if st.button("📂 Upload / Change Excel", key="open_upload_modal", type="primary" if not has_data else "secondary", **BTN_KW):
                modal_upload_excel()

    # Tile 2: Feed Stability & Matching Rules
    with t_col2:
        with st.container(border=True):
            if has_data:
                f_tag = esc(st.session_state.get("lbt_feed_tag", "feed_MMSCFD"))
                f_min = st.session_state.get("lbt_feed_min", 180.0)
                f_max = st.session_state.get("lbt_feed_max", 250.0)
                scope_short = st.session_state.get("lbt_date_scope", DATE_SCOPE_OPTIONS[0]).split("(")[0].strip()
                st.markdown(
                    f'<div class="lbt-tile-header">'
                    f'<span class="lbt-tile-title">1️⃣ Feed Stability &amp; Rules</span>'
                    f'<span class="lbt-tile-badge ok">Configured</span>'
                    f'</div>'
                    f'<div class="lbt-tile-body">'
                    f'Feed: <b>{f_tag}</b> [<b>{f_min}</b> – <b>{f_max}</b>]<br>'
                    f'Scope: <b>{esc(scope_short)}</b>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
            else:
                st.markdown(
                    '<div class="lbt-tile-header">'
                    '<span class="lbt-tile-title">1️⃣ Feed Stability &amp; Rules</span>'
                    '<span class="lbt-tile-badge">Locked</span>'
                    '</div>'
                    '<div class="lbt-tile-body">'
                    'Configure feed stability range, max benchmarks, and date scope.<br><i>Upload workbook first.</i>'
                    '</div>',
                    unsafe_allow_html=True,
                )
            if st.button("⚙️ Edit Stability & Rules", key="open_stab_modal", disabled=not has_data, **BTN_KW):
                modal_feed_stability()

    # Tile 3: Optimization Objective & Active Match Tags
    with t_col3:
        with st.container(border=True):
            if has_data:
                cfg = st.session_state["cfg"]
                p_tag = esc(cfg.get("perf_tag", ""))
                p_dir = esc(cfg.get("direction", "minimize")).upper()
                n_mtags = len(cfg.get("tags", []))
                st.markdown(
                    f'<div class="lbt-tile-header">'
                    f'<span class="lbt-tile-title">2️⃣ Objective &amp; Match Tags</span>'
                    f'<span class="lbt-tile-badge ok">{n_mtags} Tags</span>'
                    f'</div>'
                    f'<div class="lbt-tile-body">'
                    f'KPI: <b>{p_tag}</b> (<b>{p_dir}</b>)<br>'
                    f'Active Match Tags: <b>{n_mtags} selected</b>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
            else:
                st.markdown(
                    '<div class="lbt-tile-header">'
                    '<span class="lbt-tile-title">2️⃣ Objective &amp; Match Tags</span>'
                    '<span class="lbt-tile-badge">Locked</span>'
                    '</div>'
                    '<div class="lbt-tile-body">'
                    'Select target KPI, optimization direction, and active match tags.<br><i>Upload workbook first.</i>'
                    '</div>',
                    unsafe_allow_html=True,
                )
            if st.button("🎯 Edit Objective & Tags", key="open_obj_modal", disabled=not has_data, **BTN_KW):
                modal_optimization_objective()

    if not has_data:
        return

    # ---- Full-Width Tile: Iteration Tolerance Windows (Collapsed by Default) ---- #
    cfg = st.session_state["cfg"]
    available_tags = st.session_state["available_tags"]

    with st.container(border=True):
        it_head_l, it_r1, it_r2, it_r3 = st.columns([3.2, 1.0, 1.1, 1.1], vertical_alignment="center")
        it_head_l.markdown(
            "**3️⃣ Iteration Tolerance Windows** &nbsp; "
            "<span style='font-size:0.78rem;color:#7C7E8C;'>Click an iteration button below to open or collapse its tolerance values</span>",
            unsafe_allow_html=True,
        )
        if it_r1.button("➕ Add Iter", **BTN_KW):
            existing_iters = sorted(cfg["iterations"].keys())
            new_it = (existing_iters[-1] + 1) if existing_iters else 1
            prev_it = existing_iters[-1] if existing_iters else None
            cfg["iterations"][new_it] = {}
            for t in cfg["tags"]:
                if prev_it is not None and t in cfg["iterations"][prev_it]:
                    cfg["iterations"][new_it][t] = {
                        "min": round(cfg["iterations"][prev_it][t]["min"] * 1.5, 4),
                        "max": round(cfg["iterations"][prev_it][t]["max"] * 1.5, 4),
                    }
                else:
                    cfg["iterations"][new_it][t] = {"min": 0.0, "max": 0.0}
            st.session_state["active_iter_expanded"] = new_it
            st.rerun()

        if len(cfg["iterations"]) > 1:
            if it_r2.button("🗑️ Remove Last", **BTN_KW):
                last_it = max(cfg["iterations"].keys())
                del cfg["iterations"][last_it]
                if st.session_state.get("active_iter_expanded") == last_it:
                    st.session_state["active_iter_expanded"] = None
                st.rerun()

        if it_r3.button("↺ Reset Defaults", **BTN_KW):
            st.session_state["cfg"] = parse_lbt_to_state(st.session_state["L_raw"], available_tags)
            st.session_state["active_iter_expanded"] = None
            _clear_lbt_results()
            st.rerun()

        sorted_iters = sorted(cfg["iterations"].keys())
        if not cfg["tags"]:
            st.warning("⚠️ Please select at least one Active Match Tag in Tile 2.")
        else:
            active_it = st.session_state.get("active_iter_expanded")
            if active_it not in sorted_iters:
                active_it = None
                st.session_state["active_iter_expanded"] = None

            pill_cols = st.columns(min(len(sorted_iters), 8))
            for idx, it in enumerate(sorted_iters):
                is_open = active_it == it
                btn_label = f"▾ Iteration {it}" if is_open else f"▸ Iteration {it}"
                if pill_cols[idx % 8].button(
                    btn_label,
                    key=f"iter_pill_{it}",
                    type="primary" if is_open else "secondary",
                    **BTN_KW,
                ):
                    st.session_state["active_iter_expanded"] = None if is_open else it
                    st.rerun()

            if active_it is not None:
                st.markdown("<div style='margin-top: 0.45rem; border-top: 1px solid #ECEDEF; padding-top: 0.45rem;'></div>", unsafe_allow_html=True)
                h_tag, h_dec, h_min, h_max = st.columns([3, 1, 1.5, 1.5])
                h_tag.markdown("**Process Tag**")
                h_dec.markdown("**Decimals**")
                h_min.markdown("**Min Tolerance (-)**")
                h_max.markdown("**Max Tolerance (+)**")

                for t in cfg["tags"]:
                    r_tag, r_dec, r_min, r_max = st.columns([3, 1, 1.5, 1.5])
                    with r_tag:
                        st.markdown(f"<div style='padding-top: 6px; font-weight: 500; font-size: 0.86rem;'>{t}</div>", unsafe_allow_html=True)
                    with r_dec:
                        cfg["decimals"][t] = st.number_input(
                            f"dec_{active_it}_{t}",
                            min_value=0,
                            max_value=8,
                            value=int(cfg["decimals"].get(t, 2)),
                            step=1,
                            label_visibility="collapsed",
                        )
                    with r_min:
                        cfg["iterations"][active_it][t]["min"] = st.number_input(
                            f"min_{active_it}_{t}",
                            value=float(cfg["iterations"][active_it][t]["min"]),
                            format="%.4f",
                            label_visibility="collapsed",
                        )
                    with r_max:
                        cfg["iterations"][active_it][t]["max"] = st.number_input(
                            f"max_{active_it}_{t}",
                            value=float(cfg["iterations"][active_it][t]["max"]),
                            format="%.4f",
                            label_visibility="collapsed",
                        )

    # ---- Game-Style Live Execution Progress HUD (Triggered by Top-Right Run Button) ---- #
    hud_placeholder = st.empty()

    if run_clicked:
        if not cfg["tags"]:
            st.error("❌ Please select at least one match tag before running.")
        else:
            try:
                t_start = time.perf_counter()
                feed_tag = st.session_state.get("lbt_feed_tag", available_tags[0])
                feed_min = float(st.session_state.get("lbt_feed_min", 180.0))
                feed_max = float(st.session_state.get("lbt_feed_max", 250.0))
                max_benchmarks = int(st.session_state.get("lbt_max_benchmarks", 10))
                date_scope = st.session_state.get("lbt_date_scope", DATE_SCOPE_OPTIONS[0])

                # Stage 1: Stability Filtering
                hud_placeholder.markdown(
                    render_hud_html(
                        stage_text="Stage 1 / 4 — Applying Feed Stability Filter",
                        pct=10,
                        eta_text="Initializing...",
                        left_comment=f"Filtering <b>{esc(feed_tag)}</b> between <b>{feed_min}</b> and <b>{feed_max}</b>",
                        right_comment=f"Baseline rows: <b>{len(st.session_state['C_raw']):,}</b>",
                    ),
                    unsafe_allow_html=True,
                )

                T = st.session_state["T_raw"].copy()
                C = st.session_state["C_raw"].copy()
                L_active = build_lbt_df_from_state(cfg)
                decimal_dict = {t: int(cfg["decimals"][t]) for t in cfg["tags"]}
                total_clean_rows = len(C)

                C = add_feed_stability(C, feed_col=feed_tag, min_val=feed_min, max_val=feed_max)
                if "Feed_Stable" in C.columns:
                    C = C[C["Feed_Stable"] == "Stable"].copy()
                stable_clean_rows = len(C)

                # Stage 2: Row-by-Row Tolerance Matching & Diagnostics
                results = match_records_with_hud(
                    T, C, L_active, max_benchmarks, decimal_dict, date_scope, hud_placeholder, t_start
                )

                # Stage 3: Optimal KPI Selection
                hud_placeholder.markdown(
                    render_hud_html(
                        stage_text="Stage 3 / 4 — Selecting Optimal Benchmarks & Building Failure Summary",
                        pct=86,
                        eta_text="~0.5s remaining",
                        left_comment=f"Optimizing KPI <b>{esc(cfg['perf_tag'])}</b> ({esc(cfg['direction'])})",
                        right_comment="Compiling Tag_Failed &amp; Failure_Summary",
                    ),
                    unsafe_allow_html=True,
                )
                final_df = process_results(results, T, C, L_active)
                failure_summary_df = build_failure_summary_df(final_df)

                # Stage 4: Excel Report & LinePlot Rendering
                hud_placeholder.markdown(
                    render_hud_html(
                        stage_text="Stage 4 / 4 — Generating 4-Sheet Excel Report & Iteration LinePlot",
                        pct=95,
                        eta_text="Finalizing...",
                        left_comment="Rendering Matplotlib chart &amp; formatting workbook sheets",
                        right_comment="Almost ready",
                    ),
                    unsafe_allow_html=True,
                )
                excel_bytes, fig = generate_plot_and_excel_bytes(final_df, L_active, failure_summary_df)

                total_elapsed = time.perf_counter() - t_start
                matched_rows = (
                    int((final_df["iteration_matched"].astype(str) != "BENCHMARK NOT FOUND").sum())
                    if "iteration_matched" in final_df.columns else 0
                )

                hud_placeholder.empty()

                st.session_state["final_df"] = final_df
                st.session_state["failure_summary_df"] = failure_summary_df
                st.session_state["used_L_df"] = L_active
                st.session_state["excel_bytes"] = excel_bytes
                st.session_state["fig"] = fig
                # Keep results hidden below input until user explicitly clicks 'Open Result'
                st.session_state["lbt_results_revealed"] = False
                st.session_state["lbt_last_elapsed"] = round(total_elapsed, 2)
                st.session_state["metrics"] = {
                    "test_rows": len(T),
                    "stable_rows": stable_clean_rows,
                    "total_clean": total_clean_rows,
                    "matched_rows": matched_rows,
                }
                st.session_state["trigger_result_modal"] = True
                st.rerun()

            except Exception as e:
                hud_placeholder.empty()
                st.exception(e)

    # Open the Result Ready Modal Popup immediately after run finishes
    if st.session_state.pop("trigger_result_modal", False):
        modal_result_ready()

    # ---- Results Dashboard (Rendered ONLY after user clicks 'Open Result') ---- #
    if (
        "final_df" in st.session_state
        and st.session_state["final_df"] is not None
        and st.session_state.get("lbt_results_revealed", False)
    ):
        st.divider()
        res_head_l, res_head_r = st.columns([4.5, 1.0], vertical_alignment="center")
        res_head_l.subheader("📊 Benchmarking Results & Root-Cause Summary")
        res_head_r.button("✕ Hide Results", key="hide_results_btn", on_click=_cb_hide_results, **BTN_KW)

        final_df = st.session_state["final_df"]
        failure_summary_df = build_failure_summary_df(final_df)
        metrics = st.session_state["metrics"]
        unmatched_count = metrics["test_rows"] - metrics["matched_rows"]

        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Test Records Evaluated", metrics["test_rows"])
        m2.metric("Benchmarks Found", metrics["matched_rows"])
        m3.metric("Benchmark Not Found", unmatched_count)
        m4.metric("Stable Baseline Rows", f"{metrics['stable_rows']} / {metrics['total_clean']}")
        match_rate = round((metrics["matched_rows"] / metrics["test_rows"]) * 100, 1) if metrics["test_rows"] > 0 else 0
        m5.metric("Match Success Rate", f"{match_rate}%")

        if not failure_summary_df.empty:
            with st.container(border=True):
                st.markdown(f"#### 🚨 Match-Tag Failure Summary ({unmatched_count} Unmatched Timestamps)")
                st.caption("Exact Match Tag(s) responsible for `BENCHMARK NOT FOUND` and the number of timestamps affected by each:")
                st.dataframe(safe_display_df(failure_summary_df), hide_index=True, **DF_KW)

        dl_col, pw_jump_col = st.columns([3.2, 1.3], vertical_alignment="center")
        dl_col.download_button(
            label="⬇️ Download Output Excel Report (.xlsx — lbt_input | Results | Failure_Summary | LinePlot)",
            data=st.session_state["excel_bytes"],
            file_name="Cryo_LBT_Result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            **BTN_KW,
        )
        if pw_jump_col.button("📈 Open in Full PlantWatch", **BTN_KW):
            st.session_state["pw_linked_df"] = final_df.drop(
                columns=[c for c in ["_blocking_tags_str", "_failure_category"] if c in final_df.columns]
            ).copy()
            st.session_state["pw_linked_src"] = "LBT Results (with Tag_Failed, Remarks & Inferred Columns)"
            st.session_state["active_workspace"] = "📈 PlantWatch Trend Explorer"
            st.session_state.pop("pw_selected_tags", None)
            st.rerun()

        final_df = render_inferred_column_builder(
            final_df,
            state_key="final_df",
            key_prefix="lbt_res",
        )

        display_df = final_df.drop(columns=[c for c in ["_blocking_tags_str", "_failure_category"] if c in final_df.columns])

        tab_table, tab_unmatched, tab_trend, tab_plot, tab_cfg = st.tabs([
            "📋 Optimal Benchmark Table (Results)",
            f"🔍 Unmatched Timestamps ({unmatched_count})",
            "📈 PlantWatch Trend Explorer (Interactive)",
            "📉 Match Tag Iterations Plot (LinePlot)",
            "⚙️ Applied Config Snapshot (lbt_input)",
        ])

        with tab_table:
            st.dataframe(safe_display_df(display_df), height=460, **DF_KW)

        with tab_unmatched:
            if "iteration_matched" in display_df.columns:
                unmatched_only = display_df[display_df["iteration_matched"].astype(str) == "BENCHMARK NOT FOUND"]
                if unmatched_only.empty:
                    st.success("🎉 100% of test timestamps matched a valid benchmark!")
                else:
                    if not failure_summary_df.empty:
                        st.markdown("**1. Breakdown by Blocking Match Tag**")
                        st.dataframe(safe_display_df(failure_summary_df), hide_index=True, **DF_KW)
                    st.markdown(f"**2. Unmatched Timestamp Details ({len(unmatched_only)} rows — see `Tag_Failed` & `Benchmark_Remark`)**")
                    st.dataframe(safe_display_df(unmatched_only), height=400, **DF_KW)
            else:
                st.info("Run benchmarking analysis to inspect unmatched timestamps.")

        with tab_trend:
            ts_col = "Timestamp_Actual" if "Timestamp_Actual" in display_df.columns else detect_ts(display_df)
            trend_df = prepare_trends_df(display_df, ts_col, FILL_MODES[2])
            if trend_df.empty or len(trend_df) < 2:
                st.info("At least 2 timestamp rows with numeric values are required to render interactive trends.")
            else:
                trend_tags = list(trend_df.columns)
                perf_tag = st.session_state["cfg"].get("perf_tag", "")
                default_pair = [
                    c for c in [f"{perf_tag}_Actual", f"{perf_tag}_benchmark"] if c in trend_tags
                ]
                if not default_pair:
                    default_pair = [trend_tags[0]]

                t_c1, t_c2, t_c3, t_c4 = st.columns([3.4, 1.2, 1.0, 1.0], vertical_alignment="center")
                chosen_lbt_trends = t_c1.multiselect(
                    "Select LBT columns to trend (Actual, Benchmark, Delta, or Inferred Columns)",
                    options=trend_tags,
                    default=default_pair,
                    key="lbt_embedded_trend_tags",
                )
                lbt_chart_type = t_c2.selectbox("Chart Style", CHART_TYPES, key="lbt_emb_chart_type", label_visibility="collapsed")
                lbt_merge_y = t_c3.toggle("Merge Y-axes", value=False, key="lbt_emb_merge_y")
                lbt_show_mean = t_c4.toggle("Mean lines", value=True, key="lbt_emb_show_mean")

                if chosen_lbt_trends:
                    lbt_fig = build_multi_figure(
                        trend_df,
                        chosen_lbt_trends,
                        show_mean=lbt_show_mean,
                        separate_axes=not lbt_merge_y,
                        chart_type=lbt_chart_type,
                        chart_height=460,
                    )
                    st.plotly_chart(
                        lbt_fig,
                        key="lbt_embedded_plotly",
                        config={
                            "displayModeBar": "hover",
                            "scrollZoom": True,
                            "displaylogo": False,
                            "modeBarButtonsToRemove": ["select2d", "lasso2d", "autoScale2d"],
                        },
                        **PLOT_KW,
                    )

        with tab_plot:
            if st.session_state.get("fig") is not None:
                st.pyplot(st.session_state["fig"])
            else:
                st.info("No iteration columns found to generate the line plot.")

        with tab_cfg:
            st.dataframe(safe_display_df(st.session_state["used_L_df"]), **DF_KW)


# --------------------------------------------------------------------------- #
# MAIN ENTRYPOINT & UNIFIED NAVIGATION HEADER (WITH TOP-RIGHT RUN & RESULTS PILLS)
# --------------------------------------------------------------------------- #
def main() -> None:
    st.markdown(CSS, unsafe_allow_html=True)

    if "active_workspace" not in st.session_state:
        st.session_state["active_workspace"] = "⚡ LBT Benchmarking Studio"

    has_data = "cfg" in st.session_state
    has_results = "final_df" in st.session_state and st.session_state["final_df"] is not None

    h_brand, h_nav, h_actions = st.columns([1.6, 3.3, 1.4], vertical_alignment="center")
    h_brand.markdown(
        f'<div class="gw-brand-wrap">'
        f'<div class="gw-brand"><span class="dot"></span>PlantWatch & LBT Studio</div>'
        f'<div class="gw-author">by <b>{esc(AUTHOR_NAME)}</b></div>'
        f'</div>',
        unsafe_allow_html=True,
    )

    workspace = h_nav.radio(
        "Workspace",
        options=["⚡ LBT Benchmarking Studio", "📈 PlantWatch Trend Explorer"],
        key="active_workspace",
        horizontal=True,
        label_visibility="collapsed",
    )

    run_clicked = False
    if workspace == "⚡ LBT Benchmarking Studio":
        with h_actions:
            st.markdown('<div class="top-pill-actions">', unsafe_allow_html=True)
            if has_results:
                act_c1, act_c2 = st.columns(2, gap="small")
                run_clicked = act_c1.button(
                    "▶ Run",
                    key="top_run_btn",
                    type="primary",
                    disabled=not has_data,
                    **BTN_KW,
                )
                if act_c2.button("📊 Results", key="top_results_btn", **BTN_KW):
                    modal_result_ready()
            else:
                _, act_right = st.columns([0.8, 1.2])
                run_clicked = act_right.button(
                    "▶ Run",
                    key="top_run_btn",
                    type="primary",
                    disabled=not has_data,
                    **BTN_KW,
                )
            st.markdown("</div>", unsafe_allow_html=True)

        render_lbt_workspace(run_clicked=run_clicked)
    else:
        render_plantwatch_workspace()


if __name__ == "__main__":
    main()
