from __future__ import annotations

import json
import time
from typing import Any
from pathlib import Path
from io import BytesIO
from datetime import datetime

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import plotly.io as pio
import streamlit as st
import streamlit.components.v1 as components

try:
    import streamlit_antd_components as sac  # type: ignore
except Exception:  # noqa: BLE001
    sac = None
from reportlab.lib import colors
from reportlab.lib.pagesizes import A3, A4, landscape
from reportlab.lib.utils import ImageReader
from reportlab.platypus import Table, TableStyle
from reportlab.pdfgen import canvas

from reporting_rh.database import connect, initialize_database
from reporting_rh.config import DATA_DIR
from reporting_rh.auth import (
    authenticate,
    create_user,
    count_active_admins,
    delete_user,
    get_user_by_username,
    get_current_user,
    list_users,
    logout,
    set_current_user,
    set_password,
    update_user_access,
    users_exist,
    validate_password,
)
from reporting_rh.ingest import (
    inventory_snapshot,
    rebuild_warehouse,
    import_month_triplet,
    delete_period,
    parse_monthly_file,
    purge_uploads,
    validate_triplet_filenames,
    validate_base_format,
    validate_paie_format,
    validate_pntg_format,
    import_base_file,
    import_paie_file,
    import_pntg_file,
    detect_paie_period_from_delimited_file,
    detect_pntg_period_from_excel,
    detect_pntg_periods_from_excel,
)
from reporting_rh.audit import log_event
from reporting_rh.metrics import (
    data_quality,
    effectif_detail,
    get_scope_options,
    get_available_periods,
    get_all_periods,
    get_default_scope_value,
    import_history,
    overview_monthly,
    payroll_unmapped_summary,
    payroll_detail,
    payroll_detail_ytd,
    planned_hours_from_profile,
    pointage_detail,
    pointage_detail_ytd,
)


 


def set_flash(message: str, kind: str = "success") -> None:
    st.session_state["_flash"] = {
        "kind": kind,
        "message": message,
        "ts": time.time(),
    }


def request_scroll_top() -> None:
    st.session_state["_scroll_top"] = True


def render_scroll_top() -> None:
    if not st.session_state.pop("_scroll_top", False):
        return
    # Best-effort: scroll main frame to top.
    try:
        components.html(
            """
            <script>
            (function() {
              function scrollTopNow() {
                try { window.scrollTo(0, 0); } catch (e) {}
                try { document.documentElement.scrollTop = 0; } catch (e) {}
                try { document.body.scrollTop = 0; } catch (e) {}
                try { window.parent.scrollTo(0, 0); } catch (e) {}
                try {
                  const doc = window.parent.document;
                  // Prefer scrolling to a stable anchor at the top of the app.
                  const anchor = doc.getElementById('rh-top');
                  if (anchor && anchor.scrollIntoView) {
                    anchor.scrollIntoView({behavior: 'auto', block: 'start'});
                  }

                  const candidates = [
                    doc.querySelector('section.main'),
                    doc.querySelector('div[data-testid="stAppViewContainer"]'),
                    doc.querySelector('div[data-testid="stMain"]'),
                    doc.querySelector('div[data-testid="stMainBlockContainer"]'),
                    doc.querySelector('div[data-testid="stVerticalBlock"]'),
                  ].filter(Boolean);
                  for (const el of candidates) {
                    try { el.scrollTop = 0; } catch (e) {}
                    try { el.scrollTo(0, 0); } catch (e) {}
                  }

                  // Last resort: reset any scrollable container.
                  const all = doc.querySelectorAll('*');
                  for (const el of all) {
                    try {
                      if (el && el.scrollHeight && el.clientHeight && el.scrollHeight > el.clientHeight) {
                        el.scrollTop = 0;
                      }
                    } catch (e) {}
                  }
                  const main = doc.querySelector('section.main');
                  if (main) main.scrollTo(0, 0);
                } catch (e) {}
              }

              // Retry a few times in case the DOM isn't ready yet.
              scrollTopNow();
              setTimeout(scrollTopNow, 60);
              setTimeout(scrollTopNow, 160);
              setTimeout(scrollTopNow, 360);
            })();
            </script>
            """,
            height=0,
        )
    except Exception:
        pass


def render_flash() -> None:
    payload = st.session_state.pop("_flash", None)
    if not payload:
        return
    kind = str(payload.get("kind") or "success")
    message = str(payload.get("message") or "")
    if not message:
        return
    # toast is nicer; fallback to st.success/info/error
    try:
        st.toast(message)
    except Exception:
        pass
    if kind == "error":
        st.error(message)
    elif kind == "warning":
        st.warning(message)
    else:
        st.success(message)

PREFERENCES_PATH = Path("app_data/theme_preferences.json")
EXPORTS_DIR = DATA_DIR / "exports"
EXPORTS_DIR.mkdir(parents=True, exist_ok=True)
UPLOADS_DIR = DATA_DIR / "uploads"
UPLOADS_DIR.mkdir(parents=True, exist_ok=True)

ALL_PAGES = [
    "Vue d'ensemble",
    "Effectifs",
    "Masse salariale",
    "Absenteisme",
    "Heures supplementaires",
    "Qualite & Import",
    "Administration",
]

ORG_LEVELS = ["Site", "Entite", "Division", "Service"]


def infer_org_parents(locked_value: str | None) -> dict[str, str | None]:
    if not locked_value:
        return {"Site": None, "Entite": None, "Division": None, "Service": None}
    text = str(locked_value)
    if text.startswith("OIS"):
        parts = [p for p in text.split("/") if p]
        site = "OIS"
        entite = "/".join(parts[:2]) if len(parts) >= 2 else "OIS"
        division = "/".join(parts[:3]) if len(parts) >= 3 else entite
        service = text
        return {"Site": site, "Entite": entite, "Division": division, "Service": service}
    # Fallback for external/managed services
    return {"Site": "OIS", "Entite": "Services geres", "Division": "Services geres", "Service": text}


@st.cache_data(show_spinner=False)
def admin_org_options(
    month_key: str,
    level: str,
    site: str | None,
    entite: str | None,
    division: str | None,
) -> list[str]:
    col_map = {"Site": "org_site", "Entite": "org_entite", "Division": "org_division", "Service": "org_service"}
    col = col_map.get(level)
    if not col:
        return []
    where = "month_key = ? AND is_active = 1"
    params: list[object] = [month_key]
    if level in ("Entite", "Division", "Service") and site:
        where += " AND org_site = ?"
        params.append(site)
    if level in ("Division", "Service") and entite:
        where += " AND org_entite = ?"
        params.append(entite)
    if level in ("Service",) and division:
        where += " AND org_division = ?"
        params.append(division)
    with connect() as connection:
        df = pd.read_sql_query(
            f"SELECT DISTINCT {col} AS value FROM employees_monthly WHERE {where} ORDER BY {col}",
            connection,
            params=params,
        )
    return [str(v) for v in df["value"].tolist() if v]


@st.cache_data(show_spinner=False)
def load_audit_log(
    *,
    limit: int = 200,
    actor: str | None = None,
    action: str | None = None,
    target_contains: str | None = None,
) -> pd.DataFrame:
    where = "1=1"
    params: list[object] = []
    if actor:
        where += " AND actor_username = ?"
        params.append(actor)
    if action:
        where += " AND action = ?"
        params.append(action)
    if target_contains:
        where += " AND COALESCE(target, '') LIKE ?"
        params.append(f"%{target_contains}%")

    with connect() as connection:
        df = pd.read_sql_query(
            f"""
            SELECT at, actor_username, action, target, details
            FROM audit_log
            WHERE {where}
            ORDER BY at DESC
            LIMIT ?
            """,
            connection,
            params=[*params, int(limit)],
        )
    return pd.DataFrame(df)

THEMES = {
    "Jour": {
        "bg": "radial-gradient(circle at top left, rgba(14,165,233,0.10), transparent 28%), radial-gradient(circle at top right, rgba(16,185,129,0.08), transparent 24%), linear-gradient(180deg, #f7fbff 0%, #eef6ff 100%)",
        "metric_bg": "linear-gradient(135deg, rgba(255,255,255,0.92), rgba(239,246,255,0.88))",
        "chart_bg": "linear-gradient(135deg, rgba(255,255,255,0.96), rgba(240,249,255,0.92))",
        "border": "rgba(2,132,199,0.16)",
        "shadow": "0 16px 32px rgba(15,23,42,0.06)",
        "font": "Segoe UI, Arial, sans-serif",
        "title": "#0f172a",
        "text": "#334155",
        "muted": "#64748b",
        "grid": "rgba(148,163,184,0.18)",
        "hover_bg": "#082f49",
        "hover_text": "#f8fafc",
        "hover_border": "#22d3ee",
        "palette": [
            "#0f766e",  # teal
            "#1d4ed8",  # blue
            "#f97316",  # orange
            "#db2777",  # magenta
            "#7c3aed",  # violet
            "#16a34a",  # green
            "#f59e0b",  # amber
            "#0ea5e9",  # sky
            "#ef4444",  # red
            "#8b5cf6",  # purple
        ],
        "button_bg": "#0f766e",
        "button_text": "#f8fafc",
        "sidebar_bg": "rgba(255,255,255,0.62)",
        "control_bg": "rgba(255,255,255,0.90)",
        "control_text": "#0f172a",
        "dropdown_bg": "rgba(255,255,255,0.98)",
        "dropdown_text": "#0f172a",
        "legend_bg": "rgba(255,255,255,0.72)",
        "table_cell_bg": "rgba(255,255,255,0.78)",
        "table_hover_bg": "rgba(186,230,253,0.25)",
        "series": {
            "effectif": "#0f766e",
            "effectif_marker": "#06b6d4",
            "payroll": "#1d4ed8",
            "payroll_border": "#bfdbfe",
            "absence": "#dc2626",
            "absence_marker": "#f97316",
            "overtime": "#0ea5e9",
            "overtime_marker": "#38bdf8",
        },
    },
    "Nuit": {
        "bg": "radial-gradient(circle at 20% 20%, rgba(34,211,238,0.18), transparent 26%), radial-gradient(circle at 80% 0%, rgba(59,130,246,0.18), transparent 26%), linear-gradient(180deg, #050b14 0%, #0b1b2b 55%, #050b14 100%)",
        "metric_bg": "linear-gradient(135deg, rgba(8,23,39,0.92), rgba(10,37,58,0.86))",
        "chart_bg": "linear-gradient(135deg, rgba(8,23,39,0.95), rgba(14,33,54,0.88))",
        "border": "rgba(34,211,238,0.26)",
        "shadow": "0 18px 38px rgba(2,8,23,0.40)",
        "font": "Segoe UI, Arial, sans-serif",
        "title": "#e5f3ff",
        "text": "#cbd5e1",
        "muted": "#94a3b8",
        "grid": "rgba(56,189,248,0.16)",
        "hover_bg": "#020617",
        "hover_text": "#ecfeff",
        "hover_border": "#22d3ee",
        "palette": [
            "#22d3ee",  # cyan
            "#60a5fa",  # blue
            "#f59e0b",  # amber
            "#fb7185",  # rose
            "#a78bfa",  # violet
            "#34d399",  # green
            "#f97316",  # orange
            "#e879f9",  # fuchsia
            "#fca5a5",  # light red
            "#93c5fd",  # light blue
        ],
        "button_bg": "#22d3ee",
        "button_text": "#03121a",
        "sidebar_bg": "linear-gradient(180deg, rgba(8,23,39,0.94), rgba(12,30,50,0.90))",
        "control_bg": "rgba(8,23,39,0.92)",
        "control_text": "#e2e8f0",
        # Some Streamlit/BaseWeb dropdown portals keep a white background.
        # Keep text dark for readability in that case.
        "dropdown_bg": "#ffffff",
        "dropdown_text": "#0f172a",
        "legend_bg": "rgba(2,8,23,0.62)",
        "table_cell_bg": "rgba(8,23,39,0.62)",
        "table_hover_bg": "rgba(34,211,238,0.14)",
        "series": {
            "effectif": "#22d3ee",
            "effectif_marker": "#60a5fa",
            "payroll": "#818cf8",
            "payroll_border": "#38bdf8",
            "absence": "#fb7185",
            "absence_marker": "#f59e0b",
            "overtime": "#e879f9",
            "overtime_marker": "#a78bfa",
        },
    },
}


def load_saved_theme() -> str:
    if not PREFERENCES_PATH.exists():
        return "Jour"
    try:
        payload = json.loads(PREFERENCES_PATH.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        return "Jour"
    theme_name = payload.get("theme", "Jour")
    return theme_name if theme_name in THEMES else "Jour"


def save_theme(theme_name: str) -> None:
    PREFERENCES_PATH.parent.mkdir(exist_ok=True)
    PREFERENCES_PATH.write_text(json.dumps({"theme": theme_name}, ensure_ascii=True, indent=2), encoding="utf-8")


def apply_theme(theme_name: str) -> dict[str, Any]:
    theme = THEMES[theme_name]
    st.markdown(
        f"""
        <style>
        :root {{
            --rh-control-bg: {theme['control_bg']};
            --rh-control-text: {theme['control_text']};
            --rh-dropdown-bg: {theme.get('dropdown_bg', theme['control_bg'])};
            --rh-dropdown-text: {theme.get('dropdown_text', theme['control_text'])};
            --rh-border: {theme['border']};
            --rh-accent-soft: rgba(14,165,233,0.18);
            --rh-accent-hover: rgba(14,165,233,0.12);
        }}
        .stApp {{
            background: {theme['bg']};
        }}
        /* Top header / white band */
        [data-testid="stHeader"] {{
            background: transparent !important;
        }}
        [data-testid="stToolbar"] {{
            background: transparent !important;
        }}
        [data-testid="stDecoration"] {{
            background: transparent !important;
        }}
        [data-testid="stAppViewContainer"] > .main {{
            background: transparent !important;
        }}
        .stApp, .stMarkdown, .stCaption, label, p, span, div {{
            color: {theme['text']};
        }}
        h1, h2, h3 {{
            color: {theme['title']} !important;
        }}
        [data-testid="stMetric"] {{
            background: {theme['metric_bg']};
            border: 1px solid {theme['border']};
            border-radius: 18px;
            padding: 14px 16px;
            box-shadow: {theme['shadow']};
        }}
        [data-testid="stSidebar"] > div:first-child {{
            background: {theme['sidebar_bg']};
            box-shadow: 10px 0 30px rgba(15,23,42,0.08);
        }}

        /* Hide Streamlit's built-in multipage navigation (we have our own). */
        [data-testid="stSidebarNav"],
        [data-testid="stSidebarNavItems"],
        [data-testid="stSidebarNavSeparator"],
        [data-testid="stSidebarNavViewContainer"] {{
            display: none !important;
            height: 0 !important;
            overflow: hidden !important;
        }}
        div[data-testid="stPlotlyChart"] {{
            background: {theme['chart_bg']};
            border: 1px solid {theme['border']};
            border-radius: 22px;
            padding: 10px 12px 2px 12px;
            box-shadow: {theme['shadow']};
        }}
        div[data-testid="stDataFrame"] {{
            background: {theme['chart_bg']};
            border: 1px solid {theme['border']};
            border-radius: 18px;
            box-shadow: {theme['shadow']};
            padding: 6px;
        }}
        /* DataFrame internals (force dark mode for grid) */
        div[data-testid="stDataFrame"] [role="grid"],
        div[data-testid="stDataFrame"] [role="table"] {{
            background: {theme['chart_bg']} !important;
            color: {theme['text']} !important;
        }}
        div[data-testid="stDataFrame"] [role="columnheader"],
        div[data-testid="stDataFrame"] [role="columnheader"] * {{
            background: {theme['metric_bg']} !important;
            color: {theme['title']} !important;
        }}
        div[data-testid="stDataFrame"] [role="gridcell"],
        div[data-testid="stDataFrame"] [role="gridcell"] * {{
            background: {theme.get('table_cell_bg', theme['chart_bg'])} !important;
            color: {theme['text']} !important;
        }}
        div[data-testid="stDataFrame"] [role="row"]:hover [role="gridcell"],
        div[data-testid="stDataFrame"] [role="row"]:hover [role="gridcell"] * {{
            background: {theme.get('table_hover_bg', theme['chart_bg'])} !important;
        }}

        /* Night-mode HTML table container */
        .rh-table {{
            overflow: auto;
            border: 1px solid {theme['border']};
            border-radius: 18px;
            box-shadow: {theme['shadow']};
            background: {theme['chart_bg']};
            padding: 8px;
        }}
        .rh-table table {{
            width: 100%;
            border-collapse: collapse;
            font-family: {theme['font']};
            font-size: 13px;
        }}
        .rh-table th {{
            position: sticky;
            top: 0;
            background: {theme['metric_bg']};
            color: {theme['title']};
            border: 1px solid {theme['border']};
            padding: 8px;
            text-align: left;
            z-index: 2;
        }}
        .rh-table td {{
            background: {theme.get('table_cell_bg', theme['chart_bg'])};
            color: {theme['text']};
            border: 1px solid {theme['border']};
            padding: 8px;
        }}
        .rh-table tr:hover td {{
            background: {theme.get('table_hover_bg', theme['chart_bg'])};
        }}
        div.stButton > button, div.stDownloadButton > button {{
            border-radius: 14px;
            border: 1px solid {theme['border']};
            box-shadow: 0 10px 22px rgba(15,23,42,0.08);
            font-weight: 600;
            background-color: {theme['palette'][0]} !important;
            color: #03121a !important;
        }}
        div.stButton > button[kind="secondary"], div.stDownloadButton > button[kind="secondary"] {{
            background-color: transparent !important;
            color: {theme['text']} !important;
            border: 1px solid {theme['border']} !important;
        }}
        div.stButton > button:hover, div.stDownloadButton > button:hover {{
            filter: brightness(1.05);
        }}
        div.stButton > button:disabled, div.stDownloadButton > button:disabled {{
            background: rgba(148,163,184,0.35) !important;
            color: rgba(248,250,252,0.75) !important;
            border-color: rgba(148,163,184,0.35) !important;
        }}
        div[data-baseweb="select"] > div, .stRadio > div {{
            background: {theme['control_bg']};
            color: {theme['control_text']};
            border-radius: 14px;
            box-shadow: 0 8px 18px rgba(15,23,42,0.06);
        }}
        [data-baseweb="select"] *, .stRadio * {{
            color: {theme['control_text']} !important;
        }}
        .stNumberInput input, .stTextInput input, .stDateInput input, .stTextArea textarea {{
            background: {theme['control_bg']};
            color: {theme['control_text']};
            border-radius: 14px;
            border: 1px solid {theme['border']};
            box-shadow: 0 8px 18px rgba(15,23,42,0.06);
        }}
        /* Number input steppers */
        div[data-testid="stNumberInput"] button {{
            background: {theme['control_bg']} !important;
            color: {theme['control_text']} !important;
            border: 1px solid {theme['border']} !important;
        }}
        /* Dropdowns / popovers (BaseWeb portals) */
        div[data-baseweb="popover"],
        div[data-baseweb="popover"] > div,
        div[data-baseweb="popover"] > div > div {{
            background-color: var(--rh-dropdown-bg) !important;
            border: 1px solid var(--rh-border) !important;
            border-radius: 14px !important;
            box-shadow: 0 14px 34px rgba(15,23,42,0.22) !important;
        }}

        /* Some Streamlit/BaseWeb versions render menus inside layers */
        div[data-baseweb="layer"],
        div[data-baseweb="layer"] * {{
            color: var(--rh-dropdown-text) !important;
        }}

        div[data-baseweb="popover"] *,
        div[data-baseweb="menu"] *,
        ul[role="listbox"] *,
        div[role="listbox"] * {{
            color: var(--rh-dropdown-text) !important;
            opacity: 1 !important;
        }}

        /* Ensure selected value in control stays themed */
        div[data-baseweb="select"] input,
        div[data-baseweb="select"] span,
        div[data-baseweb="select"] div {{
            color: {theme['control_text']} !important;
        }}

        /* Force dark background on containers that often stay white */
        div[data-baseweb="menu"],
        div[data-baseweb="menu"] > div,
        div[data-baseweb="menu"] > div > div,
        div[data-baseweb="popover"] div[data-baseweb="menu"],
        div[data-baseweb="popover"] ul[role="listbox"],
        div[data-baseweb="popover"] div[role="listbox"],
        div[data-baseweb="layer"] ul[role="listbox"],
        div[data-baseweb="layer"] div[role="listbox"] {{
            background-color: var(--rh-dropdown-bg) !important;
            background: var(--rh-dropdown-bg) !important;
        }}

        /* Options */
        li[role="option"],
        div[role="option"] {{
            background-color: transparent !important;
            color: var(--rh-dropdown-text) !important;
            opacity: 1 !important;
        }}
        li[role="option"][aria-selected="true"],
        div[role="option"][aria-selected="true"] {{
            background-color: var(--rh-accent-soft) !important;
        }}
        li[role="option"]:hover,
        div[role="option"]:hover {{
            background-color: var(--rh-accent-hover) !important;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )
    return theme


@st.cache_data(show_spinner=False)
def load_periods() -> pd.DataFrame:
    return get_available_periods()


@st.cache_data(show_spinner=False)
def load_periods_all() -> pd.DataFrame:
    return get_all_periods()


@st.cache_data(show_spinner=False)
def load_overview(
    month_key: str,
    org_level: str,
    scope_value: str | None,
    locked_org_level: str | None,
    locked_scope_value: str | None,
) -> pd.DataFrame:
    return overview_monthly(month_key, org_level, scope_value, locked_org_level, locked_scope_value)


@st.cache_data(show_spinner=False)
def load_scope_options(
    month_key: str,
    org_level: str,
    locked_org_level: str | None,
    locked_scope_value: str | None,
):
    return get_scope_options(month_key, org_level, locked_org_level, locked_scope_value)


@st.cache_data(show_spinner=False)
def load_effectif(
    month_key: str,
    org_level: str,
    scope_value: str | None,
    locked_org_level: str | None,
    locked_scope_value: str | None,
):
    return effectif_detail(month_key, org_level, scope_value, locked_org_level, locked_scope_value)


@st.cache_data(show_spinner=False)
def load_payroll(
    month_key: str,
    org_level: str,
    scope_value: str | None,
    locked_org_level: str | None,
    locked_scope_value: str | None,
):
    return payroll_detail(month_key, org_level, scope_value, locked_org_level, locked_scope_value)


@st.cache_data(show_spinner=False)
def load_payroll_ytd(
    month_key: str,
    org_level: str,
    scope_value: str | None,
    locked_org_level: str | None,
    locked_scope_value: str | None,
):
    return payroll_detail_ytd(month_key, org_level, scope_value, locked_org_level, locked_scope_value)


@st.cache_data(show_spinner=False)
def load_pointage(
    month_key: str,
    org_level: str,
    scope_value: str | None,
    locked_org_level: str | None,
    locked_scope_value: str | None,
):
    return pointage_detail(month_key, org_level, scope_value, locked_org_level, locked_scope_value)


@st.cache_data(show_spinner=False)
def load_pointage_ytd(
    month_key: str,
    org_level: str,
    scope_value: str | None,
    locked_org_level: str | None,
    locked_scope_value: str | None,
):
    return pointage_detail_ytd(month_key, org_level, scope_value, locked_org_level, locked_scope_value)


@st.cache_data(show_spinner=False)
def load_quality() -> pd.DataFrame:
    return data_quality()


@st.cache_data(show_spinner=False)
def load_history() -> pd.DataFrame:
    return import_history()


def metric_delta(series: pd.Series) -> float | None:
    if len(series) < 2:
        return None
    return float(series.iloc[-1] - series.iloc[-2])


def scope_caption(org_level: str, scope_value: str | None) -> str:
    if org_level == "Global" or not scope_value:
        return "Vue globale (meme logique que le niveau Site)"
    return f"{org_level}: {scope_value}"


def axis_label(column_name: str) -> str:
    return {
        "org_site": "site",
        "org_entite": "entite",
        "org_division": "division",
        "org_service": "service",
    }.get(column_name, column_name)


def chart_palette() -> list[str]:
    return ["#0f766e", "#06b6d4", "#2563eb", "#38bdf8", "#14b8a6", "#0ea5e9"]


def apply_chart_style(fig: go.Figure, theme: dict[str, Any], title: str | None = None, yaxis_title: str | None = None, force_zero: bool = False) -> go.Figure:
    current_title = title
    if current_title is None:
        try:
            layout_dict = fig.to_dict().get("layout", {})
            current_title = layout_dict.get("title", {}).get("text", "")
        except Exception:
            current_title = ""
    fig.update_layout(
        title={"text": current_title or "", "x": 0.02, "xanchor": "left", "font": {"size": 22, "color": theme["title"]}},
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        colorway=theme["palette"],
        font={"family": theme["font"], "size": 13, "color": theme["text"]},
        margin={"l": 24, "r": 24, "t": 70, "b": 30},
        legend={
            "orientation": "h",
            "yanchor": "bottom",
            "y": 1.02,
            "xanchor": "right",
            "x": 1,
            "bgcolor": theme.get("legend_bg", "rgba(255,255,255,0.65)"),
            "bordercolor": theme["border"],
            "borderwidth": 1,
        },
        hoverlabel={"bgcolor": theme["hover_bg"], "font_color": theme["hover_text"], "bordercolor": theme["hover_border"]},
    )
    fig.update_xaxes(
        title_text="",
        showgrid=False,
        zeroline=False,
        showline=False,
        tickangle=-90,
        tickfont={"size": 14, "color": theme["muted"]},
        title_font={"size": 13, "color": theme["muted"]},
    )
    fig.update_yaxes(
        showgrid=True,
        gridcolor=theme["grid"],
        gridwidth=1,
        zeroline=False,
        showline=False,
        tickfont={"size": 14, "color": theme["muted"]},
        title_text=yaxis_title,
        title_font={"size": 13, "color": theme["muted"]},
        rangemode="tozero" if force_zero else None,
    )
    return fig


def apply_month_ticks(fig: go.Figure, df: pd.DataFrame) -> go.Figure:
    source_col = "month_label" if "month_label" in df.columns else "label"
    tick_vals = df[source_col].tolist()
    fig.update_xaxes(
        type="category",
        categoryorder="array",
        categoryarray=tick_vals,
        tickmode="array",
        tickvals=tick_vals,
        ticktext=tick_vals,
    )
    return fig


def style_dataframe(df: pd.DataFrame, theme: dict[str, Any]) -> Any:
    integer_like_columns = {"effectif_actif", "entrees", "sorties", "tamca", "oe"}
    plain_integer_columns = {"year", "month"}
    formatters: dict[str, Any] = {}
    for column in df.columns:
        if pd.api.types.is_numeric_dtype(df[column]):
            if column in plain_integer_columns:
                formatters[column] = lambda value: "" if pd.isna(value) else format_plain_int(value)
            elif column in integer_like_columns:
                formatters[column] = lambda value: "" if pd.isna(value) else format_int(value)
            else:
                formatters[column] = lambda value: "" if pd.isna(value) else format_decimal(value, 2)
    styler: Any = df.style.format(formatters)
    return styler.set_table_styles(
        [
            {
                "selector": "thead th",
                "props": [
                    ("background", str(theme["palette"][0])),
                    ("color", str(theme["hover_text"])),
                    ("font-weight", "600"),
                    ("border", f"1px solid {theme['border']}"),
                ],
            },
            {
                "selector": "tbody td",
                "props": [
                    ("background", str(theme.get("table_cell_bg", "rgba(255,255,255,0.72)"))),
                    ("color", str(theme["text"])),
                    ("border", f"1px solid {theme['border']}"),
                ],
            },
            {
                "selector": "tbody tr:hover td",
                "props": [("background", str(theme.get("table_hover_bg", "rgba(186,230,253,0.25)")))],
            },
        ]
    )


def render_table(styler: Any, theme: dict[str, Any], *, height: int | None = None, use_container_width: bool = True, hide_index: bool = False) -> None:
    theme_name = st.session_state.get("theme_name", load_saved_theme())
    if theme_name != "Nuit":
        if height is None:
            st.dataframe(styler, use_container_width=use_container_width, hide_index=hide_index)
        else:
            st.dataframe(styler, use_container_width=use_container_width, hide_index=hide_index, height=int(height))
        return

    # Night mode: force HTML rendering for full control.
    try:
        if hide_index and hasattr(styler, "hide"):
            styler = styler.hide(axis="index")
    except Exception:
        pass
    html = styler.to_html()
    outer_h = int(height) if height else 420
    components.html(
        f"""
        <div class="rh-table" style="max-height:{outer_h}px; overflow:auto;">
            {html}
        </div>
        """,
        height=outer_h + 20,
        scrolling=True,
    )


def dataframe_to_html(df: pd.DataFrame) -> str:
    return df.to_html(index=False, border=0, classes="report-table")


def metrics_to_html(metrics: list[tuple[str, str]]) -> str:
    cards = "".join(
        f'<div class="metric-card"><div class="metric-label">{label}</div><div class="metric-value">{value}</div></div>'
        for label, value in metrics
    )
    return f'<div class="metric-grid">{cards}</div>'


def build_pdf_export(title: str, subtitle: str, figures: list[go.Figure], tables: list[tuple[str, pd.DataFrame]], metrics: list[tuple[str, str]]) -> bytes:
    buffer = BytesIO()
    page_size = landscape(A3)
    pdf = canvas.Canvas(buffer, pagesize=page_size)
    w, h = page_size  # A3 landscape: w=1190.55, h=841.89

    margin = 24
    gap = 10

    # --- Layout plan (top-down, all values = distance from TOP of page) ---
    # ReportLab y=0 is bottom, y=h is top.
    # We work with "cursor" = distance from top, convert to RL-y via: rl_y = h - cursor
    header_h = 70
    subtitle_h = 22
    metrics_h = 58
    has_table = bool(tables)
    num_chart_rows = (min(len(figures), 4) + 1) // 2 if figures else 0
    table_h = 130 if has_table else 0

    # Distribute remaining space to charts
    used = margin + header_h + gap + subtitle_h + gap + metrics_h + gap + (gap * max(num_chart_rows - 1, 0)) + (gap + 16 + table_h if has_table else 0) + margin
    chart_total_h = h - used
    chart_h = int(chart_total_h / max(num_chart_rows, 1)) if num_chart_rows > 0 else 0
    chart_w = (w - margin * 2 - gap) / 2

    cursor = margin  # distance from top

    # --- Background ---
    pdf.setFillColor(colors.HexColor("#eef6fb"))
    pdf.rect(0, 0, w, h, fill=1, stroke=0)

    # --- Header bar ---
    rl_y = h - cursor - header_h
    pdf.setFillColor(colors.HexColor("#0f766e"))
    pdf.roundRect(margin, rl_y, w - margin * 2, header_h, 14, fill=1, stroke=0)
    pdf.setFillColor(colors.white)
    pdf.setFont("Helvetica-Bold", 26)
    pdf.drawString(margin + 16, rl_y + header_h - 28, "Reporting Ressources Humaines - OIS Safi")
    pdf.setFont("Helvetica-Bold", 18)
    pdf.drawString(margin + 16, rl_y + header_h - 52, title)
    cursor += header_h + gap

    # --- Subtitle ---
    rl_y = h - cursor - subtitle_h
    pdf.setFillColor(colors.HexColor("#475569"))
    pdf.setFont("Helvetica", 13)
    pdf.drawString(margin, rl_y + 4, subtitle)
    cursor += subtitle_h + gap

    # --- Metrics cards ---
    rl_y = h - cursor - metrics_h
    card_count = min(len(metrics), 5)
    box_w = (w - margin * 2 - gap * (card_count - 1)) / card_count if card_count else 0
    for idx, (label, value) in enumerate(metrics[:5]):
        cx = margin + idx * (box_w + gap)
        # Shadow
        pdf.setFillColor(colors.HexColor("#cbd5e1"))
        pdf.roundRect(cx + 2, rl_y - 2, box_w, metrics_h, 8, fill=1, stroke=0)
        # Card
        pdf.setFillColor(colors.white)
        pdf.roundRect(cx, rl_y, box_w, metrics_h, 8, fill=1, stroke=0)
        pdf.setStrokeColor(colors.HexColor("#cbd5e1"))
        pdf.roundRect(cx, rl_y, box_w, metrics_h, 8, fill=0, stroke=1)
        # Label
        pdf.setFillColor(colors.HexColor("#64748b"))
        pdf.setFont("Helvetica", 14)
        pdf.drawString(cx + 10, rl_y + metrics_h - 18, label)
        # Value
        pdf.setFillColor(colors.HexColor("#0f172a"))
        pdf.setFont("Helvetica-Bold", 19)
        pdf.drawString(cx + 10, rl_y + 10, value)
    cursor += metrics_h + gap

    # --- Charts (2-column grid) ---
    for idx, fig in enumerate(figures[:4]):
        row = idx // 2
        col = idx % 2
        cx = margin + col * (chart_w + gap)
        cy_top = cursor + row * (chart_h + gap)
        rl_y = h - cy_top - chart_h

        # Shadow
        pdf.setFillColor(colors.HexColor("#cbd5e1"))
        pdf.roundRect(cx + 3, rl_y - 3, chart_w, chart_h, 10, fill=1, stroke=0)
        # Background
        pdf.setFillColor(colors.white)
        pdf.roundRect(cx, rl_y, chart_w, chart_h, 10, fill=1, stroke=0)
        pdf.setStrokeColor(colors.HexColor("#dbeafe"))
        pdf.roundRect(cx, rl_y, chart_w, chart_h, 10, fill=0, stroke=1)

        # Render chart image
        export_fig = prepare_figure_for_pdf(fig)
        image_bytes = pio.to_image(export_fig, format="png", scale=2)
        pdf.drawImage(ImageReader(BytesIO(image_bytes)),
                      cx + 6, rl_y + 6,
                      width=chart_w - 12, height=chart_h - 12,
                      preserveAspectRatio=True, mask="auto")

    cursor += num_chart_rows * chart_h + max(num_chart_rows - 1, 0) * gap + gap

    # --- Table ---
    if has_table:
        table_width = w - margin * 2
        preview_name, preview_df = tables[0]
        preview = compact_table_for_export(preview_df, max_rows=5)

        # Title
        rl_title_y = h - cursor - 18
        pdf.setFillColor(colors.HexColor("#0f172a"))
        pdf.setFont("Helvetica-Bold", 14)
        pdf.drawString(margin, rl_title_y + 2, preview_name)
        cursor += 22

        rl_y = h - cursor - table_h
        # Shadow
        pdf.setFillColor(colors.HexColor("#cbd5e1"))
        pdf.roundRect(margin + 3, rl_y - 3, table_width, table_h, 8, fill=1, stroke=0)
        # Background
        pdf.setFillColor(colors.white)
        pdf.roundRect(margin, rl_y, table_width, table_h, 8, fill=1, stroke=0)
        pdf.setStrokeColor(colors.HexColor("#dbeafe"))
        pdf.roundRect(margin, rl_y, table_width, table_h, 8, fill=0, stroke=1)

        rows_data = [preview.columns.tolist()] + preview.astype(str).values.tolist()
        col_count = max(len(preview.columns), 1)
        col_w = (table_width - 24) / col_count
        row_h = min(20, (table_h - 16) / max(len(rows_data), 1))

        tbl = Table(rows_data, colWidths=[col_w] * col_count, rowHeights=[row_h] * len(rows_data))
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0f766e")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cbd5e1")),
            ("FONTSIZE", (0, 0), (-1, 0), 10),
            ("FONTSIZE", (0, 1), (-1, -1), 9),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("BACKGROUND", (0, 1), (-1, -1), colors.white),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]))
        tbl.wrapOn(pdf, table_width - 24, table_h - 10)
        tbl.drawOn(pdf, margin + 12, rl_y + 6)

    pdf.showPage()
    pdf.save()
    return buffer.getvalue()


def build_page_export(title: str, subtitle: str, figures: list[go.Figure], tables: list[tuple[str, pd.DataFrame]], metrics: list[tuple[str, str]], file_stem: str) -> None:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"{file_stem}_{timestamp}.pdf"
    if st.button("Generer le PDF", key=f"gen_pdf_{file_stem}"):
        st.session_state[f"pdf_ready_{file_stem}"] = build_pdf_export(title, subtitle, figures, tables, metrics)
    if f"pdf_ready_{file_stem}" in st.session_state:
        st.download_button(
            "Telecharger le PDF",
            data=st.session_state[f"pdf_ready_{file_stem}"],
            file_name=filename,
            mime="application/pdf",
            key=f"dl_pdf_{file_stem}",
        )


def format_int(value: float | int | None) -> str:
    if value is None:
        return "0"
    return f"{int(round(float(value))):,}".replace(",", " ")


def format_plain_int(value: float | int | None) -> str:
    if value is None:
        return "0"
    return str(int(round(float(value))))


def format_decimal(value: float | int | None, decimals: int = 1) -> str:
    if value is None:
        return f"0,{''.join(['0' for _ in range(decimals)])}" if decimals else "0"
    text = f"{float(value):,.{decimals}f}"
    return text.replace(",", " ").replace(".", ",")


def format_currency(value: float | int | None) -> str:
    return f"{format_decimal(value, 0)} DH"


def format_percent(value: float | int | None, decimals: int = 2) -> str:
    return f"{format_decimal(value, decimals)} %"


def compact_number(value: float | int | None, decimals: int = 1) -> str:
    if value is None:
        return "0"
    number = float(value)
    abs_number = abs(number)
    if abs_number >= 1_000_000_000:
        return f"{number / 1_000_000_000:.{decimals}f}B"
    if abs_number >= 1_000_000:
        return f"{number / 1_000_000:.{decimals}f}M"
    if abs_number >= 1_000:
        return f"{number / 1_000:.{decimals}f}k"
    return str(int(round(number))) if abs_number >= 10 else f"{number:.{decimals}f}"


def compact_currency(value: float | int | None, decimals: int = 1) -> str:
    return f"{compact_number(value, decimals)} DH"


CURRENCY_COLUMNS = {"masse_salariale", "montant_hs"}
PERCENT_COLUMNS = {"taux_absenteisme", "taux_heures_sup"}
INTEGER_COLUMNS = {"effectif_actif", "entrees", "sorties", "tamca", "oe", "year", "month", "matricule"}
PLAIN_INTEGER_COLUMNS = {"year", "month"}


def compact_table_for_export(df: pd.DataFrame, max_rows: int = 8) -> pd.DataFrame:
    preview = df.head(max_rows).copy()
    for column in preview.columns:
        if not pd.api.types.is_numeric_dtype(preview[column]):
            continue
        if column in CURRENCY_COLUMNS:
            preview[column] = preview[column].apply(lambda v: format_currency(v))
        elif column in PERCENT_COLUMNS:
            preview[column] = preview[column].apply(lambda v: format_percent(v, 2))
        elif column in INTEGER_COLUMNS:
            if column in PLAIN_INTEGER_COLUMNS:
                preview[column] = preview[column].apply(lambda v: format_plain_int(v))
            else:
                preview[column] = preview[column].apply(lambda v: format_int(v))
        else:
            preview[column] = preview[column].apply(lambda v: format_decimal(v, 1))
    return preview


def prepare_figure_for_pdf(fig: go.Figure) -> go.Figure:
    export_fig = go.Figure(fig)
    export_fig.update_layout(
        width=700,
        height=320,
        margin={"l": 64, "r": 26, "t": 64, "b": 64},
        title={"font": {"size": 22, "color": "#0f172a"}},
        legend={"font": {"size": 14, "color": "#0f172a"}, "y": 1.02, "bgcolor": "rgba(255,255,255,0.80)"},
        font={"size": 14, "color": "#0f172a"},
        paper_bgcolor="#ffffff",
        plot_bgcolor="#ffffff",
    )
    export_fig.update_xaxes(
        tickfont={"size": 16, "color": "#0f172a"},
        title_font={"size": 14, "color": "#0f172a"},
        tickangle=0,
        showticklabels=True,
    )
    export_fig.update_yaxes(
        tickfont={"size": 16, "color": "#0f172a"},
        title_font={"size": 14, "color": "#0f172a"},
        showticklabels=True,
    )
    export_fig.update_traces(textfont={"size": 12})
    return export_fig


def render_chart(fig: go.Figure, key: str) -> None:
    st.plotly_chart(fig, use_container_width=True, key=key)


def render_overview(df: pd.DataFrame, theme: dict[str, Any]) -> None:
    ytd_mode = bool(st.session_state.get("sidebar_ytd", False))
    st.title("Cockpit RH " + ("(cumul annuel)" if ytd_mode else "mensuel"))
    st.caption("Vision synthetique des effectifs, de la masse salariale, de l'absenteisme et des heures supplementaires.")
    df = df.copy()
    month_map = {1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "May", 6: "Jun", 7: "Jul", 8: "Aug", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec"}
    if "month" in df.columns:
        df["month_label"] = pd.Series(df["month"]).replace(month_map)
    else:
        df["month_label"] = df.get("label", "")
    if "taux_heures_sup" not in df.columns:
        df["taux_heures_sup"] = df.apply(
            lambda row: (row["heures_sup"] / row["worked_hours"] * 100) if row.get("worked_hours") not in (None, 0) else 0.0,
            axis=1,
        )
    visible_df = df[df["visible"]].copy()
    latest = visible_df.iloc[-1]
    if "masse_salariale" not in visible_df.columns:
        visible_df["masse_salariale"] = 0.0
    if "heures_sup" not in visible_df.columns:
        visible_df["heures_sup"] = 0.0
    if "absence_hours" not in visible_df.columns:
        visible_df["absence_hours"] = 0.0
    if "planned_hours" not in visible_df.columns:
        visible_df["planned_hours"] = 0.0
    if "worked_hours" not in visible_df.columns:
        visible_df["worked_hours"] = 0.0
    if ytd_mode:
        visible_df["cum_masse_salariale"] = pd.Series(visible_df["masse_salariale"]).fillna(0).cumsum()
        visible_df["cum_heures_sup"] = pd.Series(visible_df["heures_sup"]).fillna(0).cumsum()
        visible_df["cum_absence_hours"] = pd.Series(visible_df["absence_hours"]).fillna(0).cumsum()
        visible_df["cum_planned_hours"] = pd.Series(visible_df["planned_hours"]).fillna(0).cumsum()
        visible_df["cum_worked_hours"] = pd.Series(visible_df["worked_hours"]).fillna(0).cumsum()
        visible_df["taux_absenteisme_cum"] = visible_df.apply(
            lambda row: (row["cum_absence_hours"] / row["cum_planned_hours"] * 100) if row["cum_planned_hours"] else 0.0,
            axis=1,
        )
        visible_df["taux_heures_sup_cum"] = visible_df.apply(
            lambda row: (row["cum_heures_sup"] / row["cum_worked_hours"] * 100) if row["cum_worked_hours"] else 0.0,
            axis=1,
        )
        masse_value = float(visible_df.iloc[-1]["cum_masse_salariale"])
        hs_value = float(visible_df.iloc[-1]["cum_heures_sup"])
    else:
        masse_value = float(latest.get("masse_salariale") or 0.0)
        hs_value = float(latest.get("heures_sup") or 0.0)
    cols = st.columns(5)
    metrics = [
        ("Effectif actif", int(latest["effectif_actif"]), metric_delta(visible_df.loc[:, "effectif_actif"])),
        ("Entrees", int(latest["entrees"]), metric_delta(visible_df.loc[:, "entrees"])),
        ("Sorties", int(latest["sorties"]), metric_delta(visible_df.loc[:, "sorties"])),
        ("Masse salariale" + (" (cumul)" if ytd_mode else ""), format_currency(masse_value), None),
        ("Heures sup" + (" (cumul)" if ytd_mode else ""), format_decimal(hs_value, 1), None),
    ]
    for col, (label, value, delta) in zip(cols, metrics):
        col.metric(label, value, None if delta is None else format_decimal(delta, 1))

    chart_cols = st.columns(2)
    trend = px.line(df, x="month_label", y="effectif_actif", markers=True, text=[format_int(v) if pd.notna(v) else "" for v in df["effectif_actif"]], title="Evolution mensuelle de l'effectif actif")
    trend.update_traces(
        textposition="top center",
        line={"width": 4, "shape": "spline", "color": theme["series"]["effectif"]},
        marker={"size": 10, "color": theme["series"]["effectif_marker"], "line": {"width": 2, "color": theme["series"]["effectif"]}},
        name="Effectif actif",
        showlegend=True,
    )
    apply_chart_style(trend, theme, yaxis_title="Effectif")
    apply_month_ticks(trend, df)
    with chart_cols[0]:
        render_chart(trend, "overview_effectifs")
    if ytd_mode:
        payroll = px.line(
            visible_df,
            x="month_label",
            y="cum_masse_salariale",
            markers=True,
            text=[compact_currency(v) if pd.notna(v) else "" for v in visible_df["cum_masse_salariale"]],
            title="Cumul annuel de la masse salariale",
        )
        payroll.update_traces(
            textposition="top center",
            line={"width": 4, "shape": "spline", "color": theme["series"]["payroll"]},
            marker={"size": 9, "color": theme["series"]["payroll_border"], "line": {"width": 2, "color": theme["series"]["payroll"]}},
            name="Masse salariale (cumul)",
            showlegend=True,
        )
        apply_chart_style(payroll, theme, yaxis_title="DH", force_zero=True)
        apply_month_ticks(payroll, pd.DataFrame(visible_df))
    else:
        payroll = px.bar(df, x="month_label", y="masse_salariale", text=[compact_currency(v) if pd.notna(v) else "" for v in df["masse_salariale"]], title="Evolution mensuelle de la masse salariale")
        payroll.update_traces(
            marker_color=theme["series"]["payroll"],
            marker_line_color=theme["series"]["payroll_border"],
            marker_line_width=1.2,
            opacity=0.86,
        )
        payroll.update_traces(name="Masse salariale", showlegend=True, texttemplate="%{text}", textposition="inside", textangle=-90, insidetextanchor="middle")
        apply_chart_style(payroll, theme, yaxis_title="DH", force_zero=True)
        apply_month_ticks(payroll, df)
    with chart_cols[1]:
        render_chart(payroll, "overview_masse_salariale")

    chart_cols = st.columns(2)
    
    # Inputs pour les taux de référence
    ref_col1, ref_col2 = st.columns(2)
    with ref_col1:
        taux_ref_abs = st.number_input(
            "Taux de référence absenteisme (%)",
            min_value=0.0,
            max_value=100.0,
            value=st.session_state.get("taux_ref_abs", 10.0),
            step=0.5,
            key="taux_ref_abs_input"
        )
        st.session_state["taux_ref_abs"] = taux_ref_abs
    with ref_col2:
        taux_ref_hs = st.number_input(
            "Taux de référence heures supp (%)",
            min_value=0.0,
            max_value=100.0,
            value=st.session_state.get("taux_ref_hs", 20.0),
            step=0.5,
            key="taux_ref_hs_input"
        )
        st.session_state["taux_ref_hs"] = taux_ref_hs
    
    rate_df = visible_df if ytd_mode else df
    abs_y = "taux_absenteisme_cum" if ytd_mode else "taux_absenteisme"
    hs_y = "taux_heures_sup_cum" if ytd_mode else "taux_heures_sup"

    abs_chart = px.line(
        rate_df,
        x="month_label",
        y=abs_y,
        markers=True,
        title=("Cumul annuel du taux d'absenteisme" if ytd_mode else "Evolution mensuelle du taux d'absenteisme"),
    )
    abs_chart.update_traces(
        line={"width": 4, "shape": "spline", "color": theme["series"]["absence"]},
        marker={"size": 9, "color": theme["series"]["absence_marker"], "line": {"width": 2, "color": theme["series"]["absence"]}},
        name="Taux d'absenteisme",
        showlegend=True,
        text=[format_percent(v, 2) if pd.notna(v) else "" for v in rate_df[abs_y]],
        texttemplate="%{text}",
        textposition=["top center" if i % 2 == 0 else "bottom center" for i in range(len(rate_df))],
        textfont={"size": 10, "color": theme["series"]["absence"]},
        mode="lines+markers+text",
        cliponaxis=False,
        hovertemplate="Mois=%{x}<br>Taux=%{y:.2f}%<extra></extra>",
    )
    abs_chart.add_hline(
        y=taux_ref_abs,
        line_dash="dash",
        line_color="#dc2626",
        line_width=2,
        annotation_text=f"Ref: {taux_ref_abs}%",
        annotation_position="right",
        annotation_font_size=11,
        annotation_font_color="#dc2626"
    )
    apply_chart_style(abs_chart, theme, yaxis_title="%", force_zero=True)
    apply_month_ticks(abs_chart, pd.DataFrame(rate_df))
    with chart_cols[0]:
        render_chart(abs_chart, "overview_absenteisme")
    
    hs_rate_chart = px.line(
        rate_df,
        x="month_label",
        y=hs_y,
        markers=True,
        title=("Cumul annuel du taux des heures supplementaires" if ytd_mode else "Evolution mensuelle du taux des heures supplementaires"),
    )
    hs_rate_chart.update_traces(
        line={"width": 4, "shape": "spline", "color": theme["series"]["overtime"]},
        marker={"size": 9, "color": theme["series"]["overtime_marker"], "line": {"width": 2, "color": theme["series"]["overtime"]}},
        name="Taux des heures supplementaires",
        showlegend=True,
        text=[format_percent(v, 2) if pd.notna(v) else "" for v in rate_df[hs_y]],
        texttemplate="%{text}",
        textposition=["top center" if i % 2 == 0 else "bottom center" for i in range(len(rate_df))],
        textfont={"size": 10, "color": theme["series"]["overtime"]},
        mode="lines+markers+text",
        cliponaxis=False,
        hovertemplate="Mois=%{x}<br>Taux=%{y:.2f}%<extra></extra>",
    )
    hs_rate_chart.add_hline(
        y=taux_ref_hs,
        line_dash="dash",
        line_color="#dc2626",
        line_width=2,
        annotation_text=f"Ref: {taux_ref_hs}%",
        annotation_position="right",
        annotation_font_size=11,
        annotation_font_color="#dc2626"
    )
    apply_chart_style(hs_rate_chart, theme, yaxis_title="%", force_zero=True)
    apply_month_ticks(hs_rate_chart, pd.DataFrame(rate_df))
    with chart_cols[1]:
        render_chart(hs_rate_chart, "overview_taux_heures_sup")

    export_metrics = [
        ("Effectif actif", format_int(latest["effectif_actif"])),
        ("Entrees", format_int(latest["entrees"])),
        ("Sorties", format_int(latest["sorties"])),
        ("Masse salariale" + (" (cumul)" if ytd_mode else ""), format_currency(masse_value)),
        ("Heures supplementaires" + (" (cumul)" if ytd_mode else ""), format_decimal(hs_value, 1)),
    ]
    monthly_table = pd.DataFrame(visible_df.drop(columns=["visible"]))
    ordered_columns = [
        "year",
        "month",
        "month_key",
        "label",
        "entrees",
        "sorties",
        "effectif_actif",
        "tamca",
        "oe",
        "masse_salariale",
        "absence_hours",
        "planned_hours",
        "worked_hours",
        "heures_sup",
        "taux_absenteisme",
        "taux_heures_sup",
    ]
    monthly_table = pd.DataFrame(monthly_table[[column for column in ordered_columns if column in monthly_table.columns]])
    build_page_export(
        "Cockpit RH mensuel",
        "Vue d'ensemble de la periode selectionnee.",
        [trend, payroll, abs_chart, hs_rate_chart],
        [("Tableau mensuel", monthly_table)],
        export_metrics,
        "vue_ensemble_reporting_rh",
    )

    st.subheader("Tableau mensuel")
    render_table(style_dataframe(pd.DataFrame(monthly_table), theme), theme, use_container_width=True, hide_index=True)


def render_effectifs(month_key: str, org_level: str, scope_value: str | None, theme: dict[str, Any]) -> None:
    user = get_current_user()
    bundle = load_effectif(month_key, org_level, scope_value, user.locked_org_level if user else None, user.locked_scope_value if user else None)
    st.title("Effectifs")
    st.caption(scope_caption(org_level, scope_value))
    cols = st.columns(4)
    active = bundle["active"]
    exits = bundle["exits"]
    cols[0].metric("Effectif actif", format_int(len(active)))
    cols[1].metric("Sorties du mois", format_int(len(exits)))
    cols[2].metric("Age moyen", format_decimal(active['age'].mean(), 1) if not active.empty else "0,0")
    cols[3].metric("Anciennete moyenne", format_decimal(active['anciennete'].mean(), 1) if not active.empty else "0,0")

    c1, c2 = st.columns(2)
    by_org = bundle["by_org"].head(15)
    group_col = bundle["group_col"]
    fig_org = px.bar(by_org, x=group_col, y="effectif", title=f"Repartition de l'effectif par {axis_label(group_col)}")
    fig_org.update_traces(marker_color=theme["palette"][0], marker_line_color=theme["palette"][1], marker_line_width=1.2, opacity=0.88)
    fig_org.update_traces(name="Effectif", showlegend=True, texttemplate="%{y}", textposition="inside", textangle=-90, insidetextanchor="middle")
    apply_chart_style(fig_org, theme, yaxis_title="Effectif", force_zero=True)
    with c1:
        render_chart(fig_org, f"effectifs_repartition_{group_col}")
    fig_cat = px.pie(bundle["by_category"], names="category_family", values="effectif", title="Poids de l'effectif TAMCA / OE")
    fig_cat.update_traces(hole=0.48, marker={"colors": [theme["palette"][0], theme["palette"][2]], "line": {"color": "#ffffff", "width": 3}}, textinfo="label+percent")
    apply_chart_style(fig_cat, theme)
    with c2:
        render_chart(fig_cat, "effectifs_tamca_oe")
    c1, c2 = st.columns(2)
    fig_age = None
    fig_seniority = None
    if not active.empty:
        fig_age = px.histogram(active, x="age", nbins=12, title="Distribution des ages des collaborateurs")
        fig_age.update_traces(marker_color=theme["palette"][2], marker_line_color=theme["palette"][1], marker_line_width=1, name="Effectif", showlegend=True)
        fig_age.update_traces(texttemplate="%{y}", textposition="inside", textangle=-90, insidetextanchor="middle")
        apply_chart_style(fig_age, theme, yaxis_title="Effectif", force_zero=True)
        with c1:
            render_chart(fig_age, "effectifs_age")
        fig_seniority = px.histogram(active, x="anciennete", nbins=12, title="Distribution de l'anciennete des collaborateurs")
        fig_seniority.update_traces(marker_color=theme["palette"][4], marker_line_color=theme["palette"][1], marker_line_width=1, name="Effectif", showlegend=True)
        fig_seniority.update_traces(texttemplate="%{y}", textposition="inside", textangle=-90, insidetextanchor="middle")
        apply_chart_style(fig_seniority, theme, yaxis_title="Effectif", force_zero=True)
        with c2:
            render_chart(fig_seniority, "effectifs_anciennete")

    build_page_export(
        "Reporting Effectifs",
        scope_caption(org_level, scope_value),
        [fig_org, fig_cat] + ([fig_age, fig_seniority] if fig_age is not None and fig_seniority is not None else []),
        [
            ("Sorties du mois", exits[["matricule", "nom", "prenom", "categorie", "motif_lic", "date_lic", "entite_gestion"]]),
            ("Detail collaborateur", active[["matricule", "nom", "prenom", "org_site", "org_entite", "org_division", "org_service", "categorie", "category_family", "type_agent", "anciennete", "age"]]),
        ],
        [
            ("Effectif actif", format_int(len(active))),
            ("Sorties du mois", format_int(len(exits))),
            ("Age moyen", format_decimal(active['age'].mean(), 1) if not active.empty else "0,0"),
            ("Anciennete moyenne", format_decimal(active['anciennete'].mean(), 1) if not active.empty else "0,0"),
        ],
        "reporting_effectifs",
    )
    st.subheader("Sorties du mois")
    render_table(style_dataframe(exits[["matricule", "nom", "prenom", "categorie", "motif_lic", "date_lic", "entite_gestion"]], theme), theme, use_container_width=True)
    st.subheader("Detail collaborateur")
    render_table(style_dataframe(active[["matricule", "nom", "prenom", "org_site", "org_entite", "org_division", "org_service", "categorie", "category_family", "type_agent", "anciennete", "age"]], theme), theme, use_container_width=True, height=420)


def render_masse_salariale(month_key: str, org_level: str, scope_value: str | None, theme: dict[str, Any]) -> None:
    user = get_current_user()
    ytd_mode = bool(st.session_state.get("sidebar_ytd", False))
    bundle = (
        load_payroll_ytd(month_key, org_level, scope_value, user.locked_org_level if user else None, user.locked_scope_value if user else None)
        if ytd_mode
        else load_payroll(month_key, org_level, scope_value, user.locked_org_level if user else None, user.locked_scope_value if user else None)
    )
    detail = bundle["detail"]
    st.title("Masse salariale" + (" (cumul annuel)" if ytd_mode else ""))
    if ytd_mode:
        year = int(month_key[:4])
        month = int(month_key[5:7])
        st.caption(scope_caption(org_level, scope_value) + f" | Cumul {year:04d} (01/{year:04d} -> {month:02d}/{year:04d})")
    else:
        st.caption(scope_caption(org_level, scope_value))

    if (not detail.empty) and ("in_mass" in detail.columns):
        mass = detail[detail["in_mass"] == 1].copy()
    else:
        mass = pd.DataFrame(columns=detail.columns)
    masse_total = float(mass["valeur"].sum()) if (not mass.empty and "valeur" in mass.columns) else 0.0
    masse_matricules = int(mass["matricule"].nunique()) if (not mass.empty and "matricule" in mass.columns) else 0

    cols = st.columns(4)
    cols[0].metric("Masse salariale", format_currency(masse_total))
    cols[1].metric("Salaire moyen", format_currency(masse_total / max(masse_matricules, 1)))
    cols[2].metric("Montant HS", format_currency(detail.loc[detail['is_overtime_amount'] == 1, 'valeur'].sum()))
    cols[3].metric("Matricules payes", format_int(detail["matricule"].nunique()))
    c1, c2 = st.columns(2)
    by_org = bundle["by_org"].sort_values("masse_salariale", ascending=False).head(15)
    fig_salary = px.bar(by_org, x=bundle["group_col"], y="masse_salariale", title=f"Masse salariale par {axis_label(bundle['group_col'])}")
    fig_salary.update_traces(marker_color=theme["palette"][2], marker_line_color=theme["palette"][1], marker_line_width=1.2, opacity=0.9)
    fig_salary.update_traces(name="Masse salariale", showlegend=True, text=[compact_currency(v) for v in by_org["masse_salariale"]], texttemplate="%{text}", textposition="inside", textangle=-90, insidetextanchor="middle")
    apply_chart_style(fig_salary, theme, yaxis_title="DH", force_zero=True)
    with c1:
        render_chart(fig_salary, f"masse_salariale_{bundle['group_col']}")
    fig_type = px.pie(bundle["by_type"], names="type_paie", values="montant_total", title="Poids de la masse salariale par type de paie")
    fig_type.update_traces(hole=0.5, marker={"colors": [theme["palette"][2], theme["palette"][1]], "line": {"color": "#ffffff", "width": 3}}, textinfo="label+percent")
    apply_chart_style(fig_type, theme)
    with c2:
        render_chart(fig_type, "masse_salariale_type_paie")

    c1, c2 = st.columns(2)
    hs_by_org = bundle["by_org"].sort_values("montant_hs", ascending=False).head(15)
    fig_hs_amount = px.bar(hs_by_org, x=bundle["group_col"], y="montant_hs", title=f"Montant des heures supplementaires par {axis_label(bundle['group_col'])}")
    fig_hs_amount.update_traces(marker_color=theme["palette"][3], marker_line_color=theme["palette"][1], marker_line_width=1.2, opacity=0.9)
    fig_hs_amount.update_traces(name="Montant HS", showlegend=True, text=[compact_currency(v) for v in hs_by_org["montant_hs"]], texttemplate="%{text}", textposition="inside", textangle=-90, insidetextanchor="middle")
    apply_chart_style(fig_hs_amount, theme, yaxis_title="DH", force_zero=True)
    with c1:
        render_chart(fig_hs_amount, f"masse_hs_{bundle['group_col']}")

    # Evolution annuelle (12 mois) - masse salariale mensuelle
    year_overview = load_overview(
        month_key,
        org_level,
        scope_value,
        user.locked_org_level if user else None,
        user.locked_scope_value if user else None,
    ).copy()
    month_map = {1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "May", 6: "Jun", 7: "Jul", 8: "Aug", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec"}
    if "month" in year_overview.columns:
        year_overview["month_label"] = pd.Series(year_overview["month"]).replace(month_map)
    else:
        year_overview["month_label"] = year_overview.get("label", "")
    year_overview = year_overview.sort_values("month")
    year_overview["masse_salariale_chart"] = pd.Series(year_overview.get("masse_salariale", 0.0)).fillna(0.0)
    year_overview["has_data"] = pd.Series(year_overview.get("masse_salariale")).notna() if "masse_salariale" in year_overview.columns else False
    selected_month = int(month_key[5:7])
    colors = [theme["palette"][2] if int(m) == selected_month else theme["palette"][0] for m in year_overview["month"].tolist()]
    texts = [compact_currency(v) if ok else "" for v, ok in zip(year_overview["masse_salariale_chart"].tolist(), year_overview["has_data"].tolist())]
    fig_evo = px.bar(
        year_overview,
        x="month_label",
        y="masse_salariale_chart",
        title="Evolution mensuelle de la masse salariale (12 mois)",
        text=texts,
    )
    fig_evo.update_traces(
        marker_color=colors,
        marker_line_color=theme["series"]["payroll_border"],
        marker_line_width=1.1,
        opacity=0.9,
        name="Masse salariale",
        showlegend=True,
        texttemplate="%{text}",
        textposition="inside",
        textangle=-90,
        insidetextanchor="middle",
    )
    apply_chart_style(fig_evo, theme, yaxis_title="DH", force_zero=True)
    apply_month_ticks(fig_evo, year_overview)
    with c2:
        render_chart(fig_evo, "masse_evolution_12_mois")

    by_category = bundle.get("by_category", pd.DataFrame()).copy()
    if not by_category.empty and "montant_total" in by_category.columns:
        by_category = by_category.sort_values("montant_total", ascending=False)

    # Top collaborateurs par masse salariale (dans masse)
    top_collab = pd.DataFrame()
    if not mass.empty and {"matricule", "valeur"}.issubset(set(mass.columns)):
        group_cols = ["matricule"]
        if "month_key" in mass.columns:
            top_collab = (
                mass.groupby(group_cols, dropna=False)
                .agg(masse_salariale=("valeur", "sum"), lignes=("valeur", "count"), nb_mois=("month_key", pd.Series.nunique))
                .reset_index()
                .sort_values("masse_salariale", ascending=False)
                .head(30)
            )
        else:
            top_collab = (
                mass.groupby(group_cols, dropna=False)
                .agg(masse_salariale=("valeur", "sum"), lignes=("valeur", "count"))
                .reset_index()
                .sort_values("masse_salariale", ascending=False)
                .head(30)
            )

        # Enrich with identity from employees_monthly for selected month
        try:
            with connect() as connection:
                emp = pd.read_sql_query(
                    """
                    SELECT matricule, nom, prenom, org_site, org_entite, org_division, org_service
                    FROM employees_monthly
                    WHERE month_key = ?
                    """,
                    connection,
                    params=[month_key],
                )
            top_collab = top_collab.merge(emp, on="matricule", how="left")
            front = ["matricule", "nom", "prenom", "org_site", "org_entite", "org_division", "org_service"]
            rest = [c for c in top_collab.columns if c not in front]
            top_collab = top_collab[[c for c in front if c in top_collab.columns] + rest]
        except Exception:
            pass

    def build_category_pie(source: pd.DataFrame, title: str, key: str) -> go.Figure | None:
        if source.empty or not {"payroll_category", "montant_total"}.issubset(set(source.columns)):
            return None
        total = float(pd.Series(source["montant_total"]).fillna(0).sum() or 0.0)
        pct = (
            (pd.Series(source["montant_total"]).fillna(0) / total * 100.0)
            if total > 0
            else pd.Series([0.0] * len(source))
        )
        label_threshold = 8.0  # show labels only for large slices
        labels = [
            f"{cat}<br>{p:.1f}%" if (p >= label_threshold) else ""
            for cat, p in zip(source["payroll_category"].astype(str).tolist(), pct.tolist())
        ]
        fig = px.pie(
            source,
            names="payroll_category",
            values="montant_total",
            title=title,
            hole=0.55,
        )
        fig.update_traces(
            text=labels,
            textinfo="text",
            textposition="inside",
            insidetextorientation="radial",
            sort=False,
            marker={"colors": theme["palette"], "line": {"color": "#ffffff", "width": 3}},
            hovertemplate="Categorie=%{label}<br>Montant=%{value:,.0f} DH<br>Part=%{percent}<extra></extra>",
            textfont={"size": 12},
        )
        apply_chart_style(fig, theme)
        fig.update_layout(
            legend={
                "orientation": "v",
                "yanchor": "middle",
                "y": 0.5,
                "xanchor": "left",
                "x": 1.02,
                "bgcolor": "rgba(255,255,255,0.65)",
                "font": {"size": 11},
            },
            margin={"l": 24, "r": 180, "t": 80, "b": 30},
            uniformtext={"minsize": 9, "mode": "hide"},
        )
        render_chart(fig, key)
        return fig

    # Split category repartition by Type Paie: PM vs PJ
    fig_cat_pm = None
    fig_cat_pj = None
    if not mass.empty and {"type_paie", "payroll_category", "valeur"}.issubset(set(mass.columns)):
        tp = mass["type_paie"].fillna("").astype(str)
        tp_norm = tp.str.upper().str.strip()
        mask_pm = tp_norm.eq("PM") | tp_norm.str.contains("MENS", regex=False)
        mask_pj = tp_norm.eq("PJ") | tp_norm.str.contains("JOUR", regex=False)

        mass_pm = mass[mask_pm].copy()
        mass_pj = mass[mask_pj].copy()

        by_cat_pm = (
            mass_pm.groupby("payroll_category", dropna=False)
            .agg(montant_total=("valeur", "sum"))
            .reset_index()
            .sort_values("montant_total", ascending=False)
        )
        by_cat_pj = (
            mass_pj.groupby("payroll_category", dropna=False)
            .agg(montant_total=("valeur", "sum"))
            .reset_index()
            .sort_values("montant_total", ascending=False)
        )

        ccat1, ccat2 = st.columns(2)
        with ccat1:
            fig_cat_pm = build_category_pie(by_cat_pm, "Repartition masse salariale par categorie (PM)", "masse_salariale_par_categorie_pm")
        with ccat2:
            fig_cat_pj = build_category_pie(by_cat_pj, "Repartition masse salariale par categorie (PJ)", "masse_salariale_par_categorie_pj")

    build_page_export(
        "Reporting Masse salariale",
        scope_caption(org_level, scope_value),
        [fig_salary, fig_type, fig_hs_amount, fig_evo]
        + ([fig_cat_pm] if fig_cat_pm is not None else [])
        + ([fig_cat_pj] if fig_cat_pj is not None else []),
        [("Masse par categorie", pd.DataFrame(by_category)), ("Top collaborateurs (dans masse)", pd.DataFrame(top_collab))],
        [
            ("Masse salariale", format_currency(masse_total)),
            ("Salaire moyen", format_currency(masse_total / max(masse_matricules, 1))),
            ("Montant HS", format_currency(detail.loc[detail['is_overtime_amount'] == 1, 'valeur'].sum())),
            ("Matricules payes", format_int(detail['matricule'].nunique())),
        ],
        "reporting_masse_salariale",
    )

    st.subheader("Masse par categorie")
    render_table(style_dataframe(pd.DataFrame(by_category), theme), theme, use_container_width=True, height=320)
    st.subheader("Top collaborateurs (dans masse)")
    render_table(style_dataframe(pd.DataFrame(top_collab), theme), theme, use_container_width=True, height=420)

    if (not detail.empty) and ("in_mass" in detail.columns):
        excluded = detail[detail["in_mass"] != 1].copy()
        if not excluded.empty:
            excluded_summary = (
                excluded.groupby(["reporting_name", "nom_element"], dropna=False)
                .agg(montant_total=("valeur", "sum"), lignes=("matricule", "count"))
                .reset_index()
            )
            excluded_summary["abs_montant"] = excluded_summary["montant_total"].abs()
            excluded_summary = excluded_summary.sort_values("abs_montant", ascending=False).drop(columns=["abs_montant"]).head(25)
            with st.expander("Elements non inclus dans la masse (top 25)"):
                render_table(style_dataframe(excluded_summary, theme), theme, use_container_width=True, height=420)


def render_absenteisme(month_key: str, org_level: str, scope_value: str | None, theme: dict[str, Any]) -> None:
    user = get_current_user()
    ytd_mode = bool(st.session_state.get("sidebar_ytd", False))
    bundle = (
        load_pointage_ytd(month_key, org_level, scope_value, user.locked_org_level if user else None, user.locked_scope_value if user else None)
        if ytd_mode
        else load_pointage(month_key, org_level, scope_value, user.locked_org_level if user else None, user.locked_scope_value if user else None)
    )
    detail = bundle["detail"]
    if detail.empty:
        with connect() as connection:
            available = pd.read_sql_query(
                "SELECT DISTINCT month_key FROM pointage_daily ORDER BY month_key",
                connection,
            )
        options = available["month_key"].tolist() if not available.empty else []
        st.title("Absenteisme" + (" (cumul annuel)" if ytd_mode else ""))
        st.caption(scope_caption(org_level, scope_value))
        st.warning(
            "Aucune donnee Pointage pour cette periode. "
            + ("Periodes disponibles: " + ", ".join(options[-12:]) if options else "Aucune periode Pointage importee.")
        )
        return
    if "planned_hours" not in detail.columns:
        if "profil_horaire" in detail.columns:
            detail = detail.copy()
            detail["planned_hours"] = planned_hours_from_profile(pd.Series(detail["profil_horaire"]))
        else:
            detail = detail.copy()
            detail["planned_hours"] = 0.0
    st.title("Absenteisme" + (" (cumul annuel)" if ytd_mode else ""))
    if ytd_mode:
        year = int(month_key[:4])
        month = int(month_key[5:7])
        st.caption(scope_caption(org_level, scope_value) + f" | Cumul {year:04d} (01/{year:04d} -> {month:02d}/{year:04d})")
    else:
        st.caption(scope_caption(org_level, scope_value))
    cols = st.columns(4)
    absence_hours = detail["absence_hours"].fillna(0).sum()
    planned_hours = detail["planned_hours"].fillna(0).sum()
    cols[0].metric("Heures d'absence", format_decimal(absence_hours, 1))
    cols[1].metric("Taux d'absenteisme", format_percent((absence_hours / planned_hours * 100) if planned_hours else 0, 2))
    cols[2].metric("Heures planifiees", format_decimal(planned_hours, 1))
    cols[3].metric("Collaborateurs analyses", format_int(detail["matricule"].nunique()))
    c1, c2 = st.columns(2)

    by_org = bundle["by_org"].copy()
    if "planned_hours" not in by_org.columns:
        group_col = bundle["group_col"]
        planned_by_org = (
            detail.groupby(group_col, dropna=False)
            .agg(planned_hours=("planned_hours", "sum"))
            .reset_index()
        )
        by_org = by_org.merge(planned_by_org, on=group_col, how="left")
        by_org["planned_hours"] = by_org["planned_hours"].fillna(0.0)

    by_org_top = by_org.sort_values("taux_absenteisme", ascending=False).head(15).copy()
    fig_abs = px.bar(
        by_org_top,
        x=bundle["group_col"],
        y="taux_absenteisme",
        custom_data=["absence_hours", "planned_hours"],
        title=f"Taux d'absenteisme par {axis_label(bundle['group_col'])}",
    )
    fig_abs.update_traces(marker_color=theme["palette"][4], marker_line_color=theme["palette"][1], marker_line_width=1.2, opacity=0.9)
    fig_abs.update_traces(
        name="Taux d'absenteisme",
        showlegend=True,
        text=[format_percent(v, 2) for v in by_org_top["taux_absenteisme"]],
        texttemplate="%{text}",
        textposition="inside",
        textangle=-90,
        insidetextanchor="middle",
        hovertemplate=(
            "Perimetre=%{x}"
            "<br>Taux=%{y:.2f}%"
            "<br>Heures absence=%{customdata[0]:.1f}"
            "<br>Heures planifiees=%{customdata[1]:.1f}"
            "<extra></extra>"
        ),
    )
    apply_chart_style(fig_abs, theme, yaxis_title="%", force_zero=True)
    with c1:
        render_chart(fig_abs, f"absenteisme_{bundle['group_col']}")
    fig_event = None
    if not bundle["by_event"].empty:
        fig_event = px.pie(bundle["by_event"], names="code_evenement", values="heures_absence", title="Repartition des heures d'absence par evenement")
        fig_event.update_traces(hole=0.46, marker={"colors": theme["palette"], "line": {"color": "#ffffff", "width": 3}}, textinfo="label+percent")
        apply_chart_style(fig_event, theme)
        with c2:
            render_chart(fig_event, "absenteisme_evenements")
    else:
        c2.info("Aucun code evenement explicite sur la periode. Le taux s'appuie sur les retenues/evenements du pointage.")
    export_figs = [fig_abs] + ([fig_event] if fig_event is not None else [])

    preferred_abs_cols = ["matricule", "nom", "prenom", "absence_hours"]
    top_abs_display = pd.DataFrame(bundle.get("top_absence", pd.DataFrame())).copy()
    if not top_abs_display.empty:
        top_abs_display = top_abs_display[[c for c in preferred_abs_cols if c in top_abs_display.columns]]
    else:
        top_abs_display = pd.DataFrame(columns=pd.Index(preferred_abs_cols))

    def top_by_event(code: str) -> pd.DataFrame:
        cols = pd.Index(preferred_abs_cols)
        if detail.empty or "code_evenement" not in detail.columns:
            return pd.DataFrame(columns=cols)
        subset = detail[detail["code_evenement"].fillna("").astype(str).str.upper().str.strip() == code].copy()
        if subset.empty:
            return pd.DataFrame(columns=cols)
        df_top = (
            subset.groupby(["matricule", "nom", "prenom"], dropna=False)
            .agg(absence_hours=("absence_hours", "sum"))
            .reset_index()
            .sort_values("absence_hours", ascending=False)
            .head(20)
        )
        return df_top[[c for c in preferred_abs_cols if c in df_top.columns]]

    top_irr = top_by_event("IRR")
    top_rm = top_by_event("RM")

    build_page_export(
        "Reporting Absenteisme",
        scope_caption(org_level, scope_value),
        export_figs,
        [
            ("Top absences", pd.DataFrame(top_abs_display)),
            ("Top IRR", pd.DataFrame(top_irr)),
            ("Top RM", pd.DataFrame(top_rm)),
        ],
        [
            ("Heures d'absence", format_decimal(absence_hours, 1)),
            ("Taux d'absenteisme", format_percent((absence_hours / planned_hours * 100) if planned_hours else 0, 2)),
            ("Heures planifiees", format_decimal(planned_hours, 1)),
            ("Collaborateurs analyses", format_int(detail['matricule'].nunique())),
        ],
        "reporting_absenteisme",
    )
    st.subheader("Top absences")
    render_table(style_dataframe(pd.DataFrame(top_abs_display), theme), theme, use_container_width=True, height=320)
    c_irr, c_rm = st.columns(2)
    with c_irr:
        st.subheader("Top IRR")
        if top_irr.empty:
            st.caption("Aucune absence IRR sur la periode.")
        else:
            render_table(style_dataframe(top_irr, theme), theme, use_container_width=True, height=320)
    with c_rm:
        st.subheader("Top RM")
        if top_rm.empty:
            st.caption("Aucune absence RM sur la periode.")
        else:
            render_table(style_dataframe(top_rm, theme), theme, use_container_width=True, height=320)

    


def render_heures_sup(month_key: str, org_level: str, scope_value: str | None, theme: dict[str, Any]) -> None:
    user = get_current_user()
    ytd_mode = bool(st.session_state.get("sidebar_ytd", False))
    pointage = (
        load_pointage_ytd(month_key, org_level, scope_value, user.locked_org_level if user else None, user.locked_scope_value if user else None)
        if ytd_mode
        else load_pointage(month_key, org_level, scope_value, user.locked_org_level if user else None, user.locked_scope_value if user else None)
    )
    if pointage["detail"].empty:
        with connect() as connection:
            available = pd.read_sql_query(
                "SELECT DISTINCT month_key FROM pointage_daily ORDER BY month_key",
                connection,
            )
        options = available["month_key"].tolist() if not available.empty else []
        st.title("Heures supplementaires" + (" (cumul annuel)" if ytd_mode else ""))
        st.caption(scope_caption(org_level, scope_value))
        st.warning(
            "Aucune donnee Pointage pour cette periode. "
            + ("Periodes disponibles: " + ", ".join(options[-12:]) if options else "Aucune periode Pointage importee.")
        )
        return
    st.title("Heures supplementaires" + (" (cumul annuel)" if ytd_mode else ""))
    if ytd_mode:
        year = int(month_key[:4])
        month = int(month_key[5:7])
        st.caption(scope_caption(org_level, scope_value) + f" | Cumul {year:04d} (01/{year:04d} -> {month:02d}/{year:04d})")
    else:
        st.caption(scope_caption(org_level, scope_value))
    cols = st.columns(4)
    cols[0].metric("Heures HS pointage", format_decimal(pointage['detail']['overtime_hours'].sum(), 1))
    cols[1].metric("Jours avec HS", format_int(pointage["detail"]["is_overtime_day"].sum()))
    cols[2].metric("Collaborateurs avec HS", format_int((pointage["detail"].groupby("matricule")["overtime_hours"].sum() > 0).sum()))
    cols[3].metric("Heures HS moyennes", format_decimal(pointage['detail']['overtime_hours'].sum() / max(pointage['detail']['matricule'].nunique(), 1), 2))
    c1, c2 = st.columns(2)
    fig_hs = px.bar(pointage["by_org"].sort_values("heures_sup", ascending=False).head(15), x=pointage["group_col"], y="heures_sup", title=f"HS par {axis_label(pointage['group_col'])} (pointage)")
    fig_hs.update_traces(marker_color=theme["palette"][3], marker_line_color=theme["palette"][1], marker_line_width=1.2, opacity=0.9)
    fig_hs.update_traces(name="Heures supplementaires", showlegend=True, text=[compact_number(v, 1) for v in pointage["by_org"].sort_values("heures_sup", ascending=False).head(15)["heures_sup"]], texttemplate="%{text}", textposition="inside", textangle=-90, insidetextanchor="middle")
    apply_chart_style(fig_hs, theme, yaxis_title="Heures", force_zero=True)
    with c1:
        render_chart(fig_hs, f"heures_sup_{pointage['group_col']}")
    detail = pointage["detail"].copy()
    hs_fetes = float(pd.Series(detail.get("hs_fete_50", 0.0)).fillna(0).sum()) + float(pd.Series(detail.get("hs_fete_100", 0.0)).fillna(0).sum())
    hs_struct = float(pd.Series(detail.get("hs_struct_25", 0.0)).fillna(0).sum()) + float(pd.Series(detail.get("hs_struct_50", 0.0)).fillna(0).sum())
    hs_conj = float(pd.Series(detail.get("hs_conjoncturelle", 0.0)).fillna(0).sum())
    hs_components = [
        ("Conjoncturelles", hs_conj),
        ("Structurelles", hs_struct),
        ("Fetes", hs_fetes),
    ]
    hs_components_df = pd.DataFrame({"rubrique": [item[0] for item in hs_components], "heures": [item[1] for item in hs_components]})
    hs_components_df = hs_components_df[hs_components_df["heures"] > 0]
    fig_hs_pie = px.pie(hs_components_df, names="rubrique", values="heures", title="Repartition des heures HS (types)")
    fig_hs_pie.update_traces(
        hole=0.5,
        marker={"colors": [theme["palette"][3], theme["palette"][2], theme["palette"][6]], "line": {"color": "#ffffff", "width": 3}},
        textinfo="label+percent",
    )
    apply_chart_style(fig_hs_pie, theme)
    with c2:
        render_chart(fig_hs_pie, "heures_sup_repartition")
    build_page_export(
        "Reporting Heures supplementaires",
        scope_caption(org_level, scope_value),
        [fig_hs, fig_hs_pie],
        [("Top collaborateurs en HS", pointage["top_hs"])],
        [
            ("Heures HS pointage", format_decimal(pointage['detail']['overtime_hours'].sum(), 1)),
            ("Jours avec HS", format_int(pointage['detail']['is_overtime_day'].sum())),
            ("Collaborateurs avec HS", format_int((pointage['detail'].groupby('matricule')['overtime_hours'].sum() > 0).sum())),
            ("Heures HS moyennes", format_decimal(pointage['detail']['overtime_hours'].sum() / max(pointage['detail']['matricule'].nunique(), 1), 2)),
        ],
        "reporting_heures_supplementaires",
    )
    st.subheader("Top collaborateurs en HS")
    render_table(style_dataframe(pointage["top_hs"], theme), theme, use_container_width=True, height=320)


def render_quality() -> None:
    st.title("Qualite & Import")
    active_theme = THEMES.get(st.session_state.get("theme_name", load_saved_theme()), THEMES["Jour"])

    tab_labels = ["Importer", "Etat & Suppression", "Coherence & Historique"]
    active_tab = "Importer"
    tab_container = None
    if sac is not None:
        try:
            items: list[Any] = list(tab_labels)
            active_tab = str(
                sac.tabs(
                    items=items,
                    index=0,
                    align="start",
                    size="sm",
                    key="quality_tabs",
                )
            )
        except Exception:
            active_tab = "Importer"
    if sac is None or active_tab not in tab_labels:
        st_tabs = st.tabs(tab_labels)
        tab_container = {name: st_tabs[i] for i, name in enumerate(tab_labels)}
    else:
        tab_container = {active_tab: st.container()}

    # --- TAB: Importer ---
    with tab_container.get("Importer", st.container()):
        st.subheader("Importer des fichiers (independants)")
        st.caption("Chaque fichier se charge separement. Le format (entetes) est controle avant import.")

        # Maintenance: purge old uploads
        removed = purge_uploads(UPLOADS_DIR, max_age_days=30)
        if removed:
            st.caption(f"Nettoyage: {removed} fichiers temporaires supprimes (uploads > 30 jours).")

        # Compact layout: 3 columns, each file block self-contained.
        c_base, c_paie, c_pntg = st.columns(3)

        with c_base:
            st.markdown("### Base")
            base_uploads = st.file_uploader(
                "Fichiers Base oracle",
                type=["xlsx", "xlsm"],
                key="upload_base",
                accept_multiple_files=True,
            )
            if base_uploads:
                base_items: list[tuple[str, Path, str | None]] = []
                for i, up in enumerate(base_uploads):
                    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                    path = UPLOADS_DIR / f"{ts}_{i}__{Path(up.name).name}"
                    path.write_bytes(up.getvalue())
                    issue = validate_base_format(path)
                    mf = parse_monthly_file(Path(up.name))
                    mk = mf.month_key if mf else ""
                    label = f"{up.name} | {mk} | {up.size/1024/1024:.2f}MB"
                    st.caption(("OK: " if not issue else "KO: ") + label)
                    base_items.append((mk, path, issue))

                if st.button(f"Importer {len(base_items)} fichier(s)", type="primary", key="import_base_btn"):
                    bad = [it for it in base_items if it[2]]
                    if bad:
                        st.error("Import bloque: certains fichiers Base ont un format invalide.")
                        return
                    imported: list[str] = []
                    total_rows = 0
                    with st.spinner("Import Base (batch)..."):
                        for mk, path, _ in base_items:
                            res = import_base_file(path)
                            imported.append(str(res.get("month_key") or mk))
                            total_rows += int(str(res.get("rows") or 0))
                            actor = get_current_user()
                            log_event(
                                "import_base",
                                actor_username=actor.username if actor else None,
                                target=str(res.get("month_key") or mk),
                                details={"rows": int(str(res.get("rows") or 0))},
                            )
                    load_periods.clear(); load_periods_all.clear(); load_overview.clear(); load_scope_options.clear(); load_effectif.clear(); load_payroll.clear(); load_payroll_ytd.clear(); load_pointage.clear(); load_pointage_ytd.clear(); load_quality.clear(); load_history.clear()
                    last_mk = imported[-1] if imported else ""
                    set_flash(f"Base importee (batch): {len(imported)} fichiers, {total_rows} lignes")
                    if last_mk:
                        st.session_state["nav_target_month_key"] = last_mk
                        st.session_state["nav_target_page"] = "Vue d'ensemble"
                    request_scroll_top()
                    st.rerun()
            else:
                st.caption("Upload un ou plusieurs fichiers .xlsx/.xlsm")

        with c_paie:
            st.markdown("### Paie")
            paie_uploads = st.file_uploader(
                "Fichiers Paie",
                type=["xlsx", "xlsm", "txt", "csv"],
                key="upload_paie",
                accept_multiple_files=True,
            )
            if paie_uploads:
                paie_items: list[tuple[str, Path, str | None]] = []
                for i, up in enumerate(paie_uploads):
                    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                    path = UPLOADS_DIR / f"{ts}_{i}__{Path(up.name).name}"
                    path.write_bytes(up.getvalue())
                    issue = validate_paie_format(path)
                    period_label = ""
                    if not issue:
                        if path.suffix.lower() in {".txt", ".csv"}:
                            try:
                                y, m = detect_paie_period_from_delimited_file(path)
                                period_label = f"{y:04d}-{m:02d}"
                            except Exception as exc:
                                issue = f"Periode non detectee: {exc}"
                        else:
                            mf = parse_monthly_file(Path(up.name))
                            period_label = mf.month_key if mf else ""
                    st.caption(("OK: " if not issue else "KO: ") + f"{up.name} | {period_label} | {up.size/1024/1024:.2f}MB")
                    paie_items.append((period_label, path, issue))

                st.caption("Suppression avant import par (type_paie, date_paie).")
                if st.button(f"Importer {len(paie_items)} fichier(s)", type="primary", key="import_paie_btn"):
                    bad = [it for it in paie_items if it[2]]
                    if bad:
                        st.error("Import bloque: certains fichiers Paie ont un format/periode invalide.")
                        return
                    imported: list[str] = []
                    total_rows = 0
                    with st.spinner("Import Paie (batch)..."):
                        for mk, path, _ in paie_items:
                            res = import_paie_file(path)
                            imported.append(str(res.get("month_key") or mk))
                            total_rows += int(str(res.get("rows") or 0))
                            actor = get_current_user()
                            log_event(
                                "import_paie",
                                actor_username=actor.username if actor else None,
                                target=str(res.get("month_key") or mk),
                                details={
                                    "rows": int(str(res.get("rows") or 0)),
                                    "deleted_groups": int(str(res.get("deleted_groups") or 0)),
                                },
                            )
                    load_periods.clear(); load_periods_all.clear(); load_overview.clear(); load_scope_options.clear(); load_effectif.clear(); load_payroll.clear(); load_payroll_ytd.clear(); load_pointage.clear(); load_pointage_ytd.clear(); load_quality.clear(); load_history.clear()
                    last_mk = imported[-1] if imported else ""
                    set_flash(f"Paie importee (batch): {len(imported)} fichiers, {total_rows} lignes")
                    if last_mk:
                        st.session_state["nav_target_month_key"] = last_mk
                        st.session_state["nav_target_page"] = "Vue d'ensemble"
                    request_scroll_top()
                    st.rerun()
            else:
                st.caption("Upload un ou plusieurs .xlsx/.xlsm ou .txt/.csv delimite ';'")

        with c_pntg:
            st.markdown("### Pointage")
            pntg_uploads = st.file_uploader(
                "Fichiers pntg",
                type=["xlsx", "xlsm"],
                key="upload_pntg",
                accept_multiple_files=True,
            )
            if pntg_uploads:
                pntg_items: list[tuple[str, Path, str | None]] = []
                for i, up in enumerate(pntg_uploads):
                    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                    path = UPLOADS_DIR / f"{ts}_{i}__{Path(up.name).name}"
                    path.write_bytes(up.getvalue())
                    issue = validate_pntg_format(path)
                    period_label = ""
                    if not issue:
                        try:
                            months = detect_pntg_periods_from_excel(path)
                            if len(months) == 1:
                                period_label = months[0]
                            else:
                                period_label = f"{months[0]}..{months[-1]} ({len(months)} mois)"
                        except Exception:
                            mf = parse_monthly_file(Path(up.name))
                            if mf is not None:
                                period_label = mf.month_key
                            else:
                                try:
                                    y, m = detect_pntg_period_from_excel(path)
                                    period_label = f"{y:04d}-{m:02d}"
                                except Exception as exc:
                                    issue = f"Periode non detectee: {exc}"
                    st.caption(("OK: " if not issue else "KO: ") + f"{up.name} | {period_label} | {up.size/1024/1024:.2f}MB")
                    pntg_items.append((period_label, path, issue))

                st.caption("Remplacement par (month_key, matricule, date_pointage).")
                if st.button(f"Importer {len(pntg_items)} fichier(s)", type="primary", key="import_pntg_btn"):
                    bad = [it for it in pntg_items if it[2]]
                    if bad:
                        st.error("Import bloque: certains fichiers Pointage ont un format/periode invalide.")
                        return
                    imported: list[str] = []
                    total_rows = 0
                    with st.spinner("Import Pointage (batch)..."):
                        for mk, path, _ in pntg_items:
                            res = import_pntg_file(path)
                            imported.append(str(res.get("month_key") or mk))
                            total_rows += int(str(res.get("rows") or 0))
                            actor = get_current_user()
                            log_event(
                                "import_pntg",
                                actor_username=actor.username if actor else None,
                                target=str(res.get("month_key") or mk),
                                details={"rows": int(str(res.get("rows") or 0))},
                            )
                    load_periods.clear(); load_periods_all.clear(); load_overview.clear(); load_scope_options.clear(); load_effectif.clear(); load_payroll.clear(); load_payroll_ytd.clear(); load_pointage.clear(); load_pointage_ytd.clear(); load_quality.clear(); load_history.clear()
                    last_mk = imported[-1] if imported else ""
                    set_flash(f"Pointage importe (batch): {len(imported)} fichiers, {total_rows} lignes")
                    if last_mk:
                        st.session_state["nav_target_month_key"] = last_mk
                        st.session_state["nav_target_page"] = "Vue d'ensemble"
                    request_scroll_top()
                    st.rerun()
            else:
                st.caption("Upload un ou plusieurs fichiers .xlsx/.xlsm")

    # --- TAB: Etat & Suppression ---
    with tab_container.get("Etat & Suppression", st.container()):
        st.subheader("Etat des periodes dans la base")
        periods = load_periods_all()
        if periods.empty:
            st.info("Aucune periode dans la base.")
            return

        with connect() as connection:
            base_counts = pd.read_sql_query(
                "SELECT month_key, COUNT(*) AS base_rows FROM employees_monthly GROUP BY month_key",
                connection,
            )
            paie_counts = pd.read_sql_query(
                "SELECT month_key, COUNT(*) AS paie_rows FROM payroll_lines GROUP BY month_key",
                connection,
            )
            pntg_counts = pd.read_sql_query(
                "SELECT month_key, COUNT(*) AS pntg_rows FROM pointage_daily GROUP BY month_key",
                connection,
            )

        status = periods[["year", "month", "month_key", "label"]].copy()
        status = status.merge(base_counts, on="month_key", how="left")
        status = status.merge(paie_counts, on="month_key", how="left")
        status = status.merge(pntg_counts, on="month_key", how="left")
        status[["base_rows", "paie_rows", "pntg_rows"]] = status[["base_rows", "paie_rows", "pntg_rows"]].fillna(0).astype(int)
        status["complet"] = (status["base_rows"] > 0) & (status["paie_rows"] > 0) & (status["pntg_rows"] > 0)
        status["statut"] = status["complet"].map(lambda ok: "OK" if ok else "Incomplet")
        render_table(style_dataframe(status.drop(columns=["complet"]), active_theme), active_theme, use_container_width=True, hide_index=True)

        st.divider()
        st.subheader("Supprimer une periode")
        all_marker = "__ALL__"
        options = [all_marker] + periods["month_key"].tolist()
        period_to_delete = st.selectbox(
            "Periode a supprimer",
            options,
            format_func=lambda key: (
                "Toutes les periodes (vider la base + supprimer les fichiers upload/exports)"
                if key == all_marker
                else periods.loc[periods["month_key"] == key, "label"].iloc[0]
            ),
            key="delete_period_select",
        )
        is_delete_all = period_to_delete == all_marker
        confirm_delete = st.checkbox(
            (
                "Je confirme la suppression definitive de TOUTES les periodes + suppression des fichiers uploads/exports."
                if is_delete_all
                else "Je confirme la suppression definitive de cette periode (toutes les donnees associees)."
            ),
            value=False,
            key="delete_period_confirm",
        )

        delete_clicked = st.button(
            "Supprimer" if is_delete_all else "Supprimer la periode",
            disabled=not confirm_delete,
            key="delete_period_btn",
        )

        if delete_clicked:
            if not period_to_delete:
                st.error("Aucune periode selectionnee.")
                return
            try:
                with st.spinner("Suppression en cours..."):
                    if is_delete_all:
                        totals = {"employees_monthly": 0, "payroll_lines": 0, "pointage_daily": 0, "import_runs": 0}
                        for mk in periods["month_key"].tolist():
                            d = delete_period(str(mk))
                            for k in totals:
                                totals[k] += int(d.get(k) or 0)

                        def _clear_dir(root: Path) -> int:
                            if not root.exists():
                                return 0
                            n = 0
                            for p in root.iterdir():
                                if p.is_file():
                                    try:
                                        p.unlink(missing_ok=True)
                                        n += 1
                                    except OSError:
                                        continue
                            return n

                        uploads_deleted = _clear_dir(UPLOADS_DIR)
                        exports_deleted = _clear_dir(EXPORTS_DIR)
                        deleted = {
                            **totals,
                            "uploads_deleted": uploads_deleted,
                            "exports_deleted": exports_deleted,
                            "periods_deleted": int(len(periods)),
                        }
                    else:
                        deleted = delete_period(period_to_delete)
            except Exception as exc:
                st.error(f"Suppression annulee: {exc}")
                return

            load_periods.clear()
            load_periods_all.clear()
            load_overview.clear()
            load_scope_options.clear()
            load_effectif.clear()
            load_payroll.clear()
            load_payroll_ytd.clear()
            load_pointage.clear()
            load_pointage_ytd.clear()
            load_quality.clear()
            load_history.clear()

            if is_delete_all:
                set_flash(
                    "Nettoyage termine. "
                    f"periodes={deleted['periods_deleted']}, employees={deleted['employees_monthly']}, paie={deleted['payroll_lines']}, "
                    f"pntg={deleted['pointage_daily']}, uploads={deleted['uploads_deleted']}, exports={deleted['exports_deleted']}",
                    "success",
                )
            else:
                set_flash(
                    "Periode supprimee. "
                    f"employees={deleted['employees_monthly']}, paie={deleted['payroll_lines']}, pntg={deleted['pointage_daily']}",
                    "success",
                )
            actor = get_current_user()
            log_event(
                "period_delete_all" if is_delete_all else "period_delete",
                actor_username=actor.username if actor else None,
                target=str(period_to_delete),
                details={k: int(v) for k, v in deleted.items()},
            )
            request_scroll_top()
            st.rerun()

    # --- TAB: Coherence & Historique ---
    with tab_container.get("Coherence & Historique", st.container()):
        st.subheader("Controle de coherence")
        render_table(style_dataframe(load_quality(), active_theme), active_theme, use_container_width=True)

        st.subheader("Paie: elements non mappes (hors masse)")
        month_key = st.session_state.get("sidebar_month_key")
        if month_key:
            unmapped = payroll_unmapped_summary(str(month_key))
            if unmapped.empty:
                st.caption("Aucun element non mappe detecte pour cette periode.")
            else:
                render_table(style_dataframe(unmapped, active_theme), active_theme, use_container_width=True, hide_index=True, height=420)
        else:
            st.caption("Selectionne une periode pour afficher les elements non mappes.")

        st.subheader("Historique des imports")
        render_table(style_dataframe(load_history(), active_theme), active_theme, use_container_width=True, height=360)


def main() -> None:
    st.set_page_config(page_title="Reporting RH", layout="wide", page_icon="RH")
    initialize_database()
    # Anchor used by scroll-to-top JS.
    st.markdown("<div id='rh-top'></div>", unsafe_allow_html=True)
    default_theme = st.session_state.get("theme_name", load_saved_theme())
    theme_names = ["Jour", "Nuit"]
    default_index = theme_names.index(default_theme) if default_theme in theme_names else 0
    theme_name = st.sidebar.selectbox("Theme", theme_names, index=default_index, key="sidebar_theme")
    st.session_state["theme_name"] = theme_name
    save_theme(str(theme_name))
    theme = apply_theme(str(theme_name))
    # Scroll to top on first load.
    if not st.session_state.get("_did_first_render"):
        st.session_state["_did_first_render"] = True
        request_scroll_top()
    render_flash()
    # --- Authentication gate ---
    user = get_current_user()
    if user is None:
        st.title("Connexion")
        if not users_exist():
            st.subheader("Initialiser le compte administrateur")
            with st.form("setup_admin"):
                username = st.text_input("Identifiant", value="admin")
                full_name = st.text_input("Nom complet", value="Administrateur")
                password = st.text_input("Mot de passe", type="password")
                password2 = st.text_input("Confirmer le mot de passe", type="password")
                submitted = st.form_submit_button("Creer le compte admin", type="primary")
            if submitted:
                if not username.strip() or not password:
                    st.error("Identifiant et mot de passe requis.")
                    return
                if password != password2:
                    st.error("Les mots de passe ne correspondent pas.")
                    return
                issues = validate_password(password)
                if issues:
                    st.error("Mot de passe invalide: " + ", ".join(issues))
                    return
                try:
                    create_user(
                        username=username,
                        full_name=full_name,
                        password=password,
                        role="admin",
                        allowed_pages=ALL_PAGES,
                        locked_org_level=None,
                        locked_scope_value=None,
                        is_active=True,
                    )
                except Exception as exc:
                    st.error(f"Creation impossible: {exc}")
                    return
                set_flash("Compte admin cree. Connecte-toi.", "success")
                request_scroll_top()
                st.rerun()
            return

        with st.form("login_form"):
            username = st.text_input("Identifiant")
            password = st.text_input("Mot de passe", type="password")
            submitted = st.form_submit_button("Se connecter", type="primary")
        if submitted:
            authed = authenticate(username, password)
            if authed is None:
                st.error("Identifiants invalides (ou compte temporairement bloque apres trop d'essais).")
                return
            set_current_user(authed)
            log_event("login", actor_username=authed.username)
            set_flash("Connexion reussie.", "success")
            st.session_state["nav_target_page"] = "Vue d'ensemble"
            request_scroll_top()
            st.rerun()
        return

    with st.sidebar:
        st.caption(f"Connecte: {user.username}")
        if st.button("Deconnexion", key="logout_btn"):
            log_event("logout", actor_username=user.username)
            logout()
            request_scroll_top()
            st.rerun()

    periods = load_periods_all()
    if periods.empty:
        st.warning("Aucune donnee chargee. Ouvre l'onglet 'Qualite & Import' puis lance une reconstruction.")
        render_quality()
        return
    # Navigation targets (set by actions like imports)
    if "nav_target_month_key" in st.session_state:
        st.session_state["sidebar_month_key"] = st.session_state.pop("nav_target_month_key")
    if "nav_target_page" in st.session_state:
        st.session_state["sidebar_page"] = st.session_state.pop("nav_target_page")

    month_keys = periods["month_key"].tolist()

    # Default month = last complete month (base+paie+pointage all present).
    with connect() as connection:
        base_counts = pd.read_sql_query(
            "SELECT month_key, COUNT(*) AS base_rows FROM employees_monthly GROUP BY month_key",
            connection,
        )
        paie_counts = pd.read_sql_query(
            "SELECT month_key, COUNT(*) AS paie_rows FROM payroll_lines GROUP BY month_key",
            connection,
        )
        pntg_counts = pd.read_sql_query(
            "SELECT month_key, COUNT(*) AS pntg_rows FROM pointage_daily GROUP BY month_key",
            connection,
        )
    status = periods[["month_key"]].copy()
    status = status.merge(base_counts, on="month_key", how="left")
    status = status.merge(paie_counts, on="month_key", how="left")
    status = status.merge(pntg_counts, on="month_key", how="left")
    status[["base_rows", "paie_rows", "pntg_rows"]] = status[["base_rows", "paie_rows", "pntg_rows"]].fillna(0).astype(int)
    complete_keys = status[(status["base_rows"] > 0) & (status["paie_rows"] > 0) & (status["pntg_rows"] > 0)]["month_key"].tolist()
    last_complete = complete_keys[-1] if complete_keys else (month_keys[-1] if month_keys else None)

    preferred_month_key = st.session_state.get("sidebar_month_key")
    user_picked = bool(st.session_state.get("_did_user_pick_month", False))
    if (preferred_month_key is None) and last_complete:
        st.session_state["sidebar_month_key"] = last_complete
        preferred_month_key = last_complete
    if (not user_picked) and preferred_month_key and (preferred_month_key not in complete_keys) and last_complete:
        # Auto-correct to last complete unless the user explicitly chose.
        st.session_state["sidebar_month_key"] = last_complete
        preferred_month_key = last_complete

    if preferred_month_key in month_keys:
        default_month_index = month_keys.index(preferred_month_key)
    else:
        default_month_index = month_keys.index(last_complete) if (last_complete in month_keys) else (len(month_keys) - 1)

    def _mark_user_month_pick() -> None:
        st.session_state["_did_user_pick_month"] = True
    month_key = st.sidebar.selectbox(
        "Periode",
        month_keys,
        format_func=lambda key: periods.loc[periods["month_key"] == key, "label"].iloc[0],
        index=default_month_index,
        key="sidebar_month_key",
        on_change=_mark_user_month_pick,
    )
    prev_month_key = st.session_state.get("_prev_month_key")
    if prev_month_key is not None and prev_month_key != month_key:
        request_scroll_top()
    st.session_state["_prev_month_key"] = month_key
    ytd_value = bool(st.session_state.get("sidebar_ytd", False))
    st.sidebar.toggle("Cumul de l'annee (YTD)", value=ytd_value, key="sidebar_ytd")
    if month_key is None:
        st.warning("Aucune periode selectionnee.")
        return
    # Pages permitted for this user
    allowed_pages = user.allowed_pages or [p for p in ALL_PAGES if p != "Administration"]
    if user.role != "admin":
        allowed_pages = [p for p in allowed_pages if p != "Administration"]
    else:
        if "Administration" not in allowed_pages:
            allowed_pages = allowed_pages + ["Administration"]
    allowed_pages = [p for p in allowed_pages if p in ALL_PAGES]
    if not allowed_pages:
        st.error("Aucun volet autorise pour ce compte. Contacte l'administrateur.")
        return
    if st.session_state.get("sidebar_page") not in allowed_pages:
        st.session_state["sidebar_page"] = allowed_pages[0]

    prev_page = st.session_state.get("_prev_page")
    override_page = st.session_state.get("_page_override")
    hide_volet = bool(st.session_state.get("_hide_volet", False))
    if hide_volet and isinstance(override_page, str) and override_page in allowed_pages:
        page = override_page
        st.session_state["sidebar_page"] = page
    else:
        page = st.sidebar.radio(
            "Volet",
            allowed_pages,
            index=0,
            key="sidebar_page",
        )
    if prev_page is not None and prev_page != page:
        # Reliable scroll-to-top: switch to dedicated Streamlit page.
        if not hide_volet:
            page_map = {
                "Vue d'ensemble": "01_Vue_d_ensemble.py",
                "Effectifs": "02_Effectifs.py",
                "Masse salariale": "03_Masse_salariale.py",
                "Absenteisme": "04_Absenteisme.py",
                "Heures supplementaires": "05_Heures_supplementaires.py",
                "Qualite & Import": "06_Qualite_Import.py",
                "Administration": "07_Administration.py",
            }
            target = page_map.get(page)
            if target:
                try:
                    # Streamlit expects a path to a file inside `pages/`.
                    st.switch_page(str(Path("pages") / target).replace("\\", "/"))
                    return
                except Exception:
                    # If pages were added while the app is running, Streamlit may need a restart.
                    set_flash("Navigation multi-pages non initialisee. Redemarre l'application Streamlit.", "warning")
        request_scroll_top()
    st.session_state["_prev_page"] = page
    locked_org_level = user.locked_org_level
    locked_scope_value = user.locked_scope_value

    org_levels = ["Global"] + ORG_LEVELS.copy()
    if locked_org_level in ORG_LEVELS and locked_scope_value:
        # Users can drill down within their locked scope.
        org_levels = [lvl for lvl in org_levels if lvl != "Global"]
        start_idx = org_levels.index(locked_org_level)
        org_levels = org_levels[start_idx:]

    # Keep org_level stable and default to Global
    preferred_org_level = st.session_state.get("sidebar_org_level")
    if preferred_org_level not in org_levels:
        preferred_org_level = "Global" if "Global" in org_levels else ("Site" if "Site" in org_levels else org_levels[0])
    org_level = st.sidebar.selectbox(
        "Niveau organisationnel",
        org_levels,
        index=org_levels.index(preferred_org_level),
        key="sidebar_org_level",
    )

    scope_value = None
    if locked_org_level and locked_scope_value:
        st.sidebar.caption(f"Acces limite: {locked_org_level} = {locked_scope_value}")

    if org_level == "Global":
        scope_value = "Global"
    else:
        options = load_scope_options(month_key, org_level, locked_org_level, locked_scope_value)  # UI options
        if options and not (locked_org_level and locked_scope_value and org_level == locked_org_level):
            preferred_scope = st.session_state.get("sidebar_scope_value")
            if preferred_scope not in options:
                auto_default = get_default_scope_value(month_key, org_level, locked_org_level, locked_scope_value)
                preferred_scope = auto_default if auto_default in options else options[0]
            scope_value = st.sidebar.selectbox(
                "Perimetre",
                options,
                index=options.index(preferred_scope),
                key="sidebar_scope_value",
            )
        elif locked_org_level and locked_scope_value and org_level == locked_org_level:
            scope_value = locked_scope_value

    overview = load_overview(month_key, org_level, scope_value, locked_org_level, locked_scope_value)

    # Guardrail: avoid confusing "OIS" as Division/Service scope
    if org_level in {"Division", "Service"} and scope_value == "OIS":
        st.warning(
            "Filtre actuel: Division/Service = 'OIS' (perimetre racine). "
            "Cela peut reduire fortement les effectifs. "
            "Passe sur 'Site' si tu veux l'ensemble OIS."
        )

    if page == "Vue d'ensemble":
        render_overview(overview, theme)
    elif page == "Effectifs":
        render_effectifs(month_key, org_level, scope_value, theme)
    elif page == "Masse salariale":
        render_masse_salariale(month_key, org_level, scope_value, theme)
    elif page == "Absenteisme":
        render_absenteisme(month_key, org_level, scope_value, theme)
    elif page == "Heures supplementaires":
        render_heures_sup(month_key, org_level, scope_value, theme)
    elif page == "Administration":
        if user.role != "admin":
            st.error("Acces reserve a l'administrateur.")
            return
        render_admin(theme)
    else:
        render_quality()

    # Scroll-to-top should run after page content exists.
    render_scroll_top()


def render_admin(theme: dict[str, Any]) -> None:
    st.title("Administration")
    st.caption("Gestion des comptes, profils et perimetres.")

    periods = load_periods()
    ref_month_key = None
    if not periods.empty:
        month_keys = periods["month_key"].tolist()
        ref_month_key = st.selectbox(
            "Periode de reference (listes perimetres)",
            month_keys,
            format_func=lambda key: periods.loc[periods["month_key"] == key, "label"].iloc[0],
            index=len(month_keys) - 1,
            key="admin_ref_period",
        )

    users = list_users()
    df = pd.DataFrame(users)

    admin_tab_labels = ["Utilisateurs", "Creer", "Modifier", "Supprimer", "Audit"]
    admin_active = "Utilisateurs"
    admin_containers: dict[str, Any]
    if sac is not None:
        try:
            items: list[Any] = list(admin_tab_labels)
            admin_active = str(
                sac.tabs(
                    items=items,
                    index=0,
                    align="start",
                    size="sm",
                    key="admin_tabs",
                )
            )
            admin_containers = {admin_active: st.container()}
        except Exception:
            admin_containers = {}
    else:
        admin_containers = {}

    if not admin_containers:
        st_tabs = st.tabs(admin_tab_labels)
        admin_containers = {name: st_tabs[i] for i, name in enumerate(admin_tab_labels)}

    with admin_containers.get("Utilisateurs", st.container()):
        if df.empty:
            st.info("Aucun utilisateur.")
        else:
            render_table(style_dataframe(df, theme), theme, use_container_width=True, hide_index=True)

    with admin_containers.get("Creer", st.container()):
        st.subheader("Creer un compte")
        # NOTE: not using st.form here so cascade updates immediately.
        username = st.text_input("Identifiant (email)", key="create_username")
        full_name = st.text_input("Nom complet", key="create_full_name")
        password = st.text_input("Mot de passe", type="password", key="create_password")
        role = st.selectbox("Profil", ["viewer", "manager", "admin"], index=0, key="create_role")
        allowed = st.multiselect(
            "Volets autorises",
            [p for p in ALL_PAGES if p != "Administration"],
            default=["Vue d'ensemble"],
            disabled=(role == "admin"),
            key="create_allowed_pages",
        )
        locked_org_level = st.selectbox("Perimetre verrouille (niveau)", ["(aucun)"] + ORG_LEVELS, index=0, key="create_locked_level")

        locked_scope_value = ""
        if locked_org_level != "(aucun)":
            if not ref_month_key:
                st.warning("Choisis une 'Periode de reference' pour activer la selection en cascade.")
                locked_scope_value = st.text_input("Valeur perimetre (saisie)", key="create_locked_value_manual")
            else:
                site_options = admin_org_options(ref_month_key, "Site", None, None, None) or ["(aucun)"]
                site_value = st.selectbox("Site", site_options, index=0, key="create_scope_site")
                site_value = None if site_value == "(aucun)" else site_value

                entite_value = None
                if locked_org_level in ("Entite", "Division", "Service"):
                    entite_options = admin_org_options(ref_month_key, "Entite", site_value, None, None) or ["(aucun)"]
                    entite_value = st.selectbox(
                        "Entite",
                        entite_options,
                        index=0,
                        key=f"create_scope_entite__{site_value}",
                    )
                    entite_value = None if entite_value == "(aucun)" else entite_value

                division_value = None
                if locked_org_level in ("Division", "Service"):
                    division_options = admin_org_options(ref_month_key, "Division", site_value, entite_value, None) or ["(aucun)"]
                    division_value = st.selectbox(
                        "Division",
                        division_options,
                        index=0,
                        key=f"create_scope_division__{site_value}__{entite_value}",
                    )
                    division_value = None if division_value == "(aucun)" else division_value

                service_value = None
                if locked_org_level == "Service":
                    service_options = admin_org_options(ref_month_key, "Service", site_value, entite_value, division_value) or ["(aucun)"]
                    service_value = st.selectbox(
                        "Service",
                        service_options,
                        index=0,
                        key=f"create_scope_service__{site_value}__{entite_value}__{division_value}",
                    )
                    service_value = None if service_value == "(aucun)" else service_value

                locked_scope_value = {
                    "Site": site_value,
                    "Entite": entite_value,
                    "Division": division_value,
                    "Service": service_value,
                }.get(locked_org_level) or ""

        is_active = st.checkbox("Actif", value=True, key="create_is_active")

        submitted = st.button("Creer", type="primary", key="create_submit")
        if submitted:
            if not username.strip() or not password:
                st.error("Identifiant et mot de passe requis.")
                return
            issues = validate_password(password)
            if issues:
                st.error("Mot de passe invalide: " + ", ".join(issues))
                return
            lvl = None if locked_org_level == "(aucun)" else locked_org_level
            val = locked_scope_value.strip() or None
            if lvl and not val:
                st.error("Perimetre verrouille: selectionner une valeur.")
                return
            allowed_pages = ALL_PAGES if role == "admin" else allowed
            if role != "admin" and not allowed_pages:
                st.error("Selectionner au moins un volet autorise.")
                return
            try:
                create_user(
                    username=username,
                    full_name=full_name,
                    password=password,
                    role=role,
                    allowed_pages=allowed_pages,
                    locked_org_level=lvl,
                    locked_scope_value=val,
                    is_active=is_active,
                )
            except Exception as exc:
                st.error(f"Creation impossible: {exc}")
                return
            actor = get_current_user()
            log_event("user_create", actor_username=actor.username if actor else None, target=username.strip(), details={"role": role, "locked_org_level": lvl, "locked_scope_value": val})
            st.success("Compte cree.")
            set_flash(f"Utilisateur cree: {username.strip()}", "success")
            request_scroll_top()
            st.rerun()

    with admin_containers.get("Modifier", st.container()):
        if df.empty:
            st.info("Aucun utilisateur a modifier.")
            return
        st.subheader("Modifier un compte")
        selected_username = st.selectbox("Utilisateur", df["username"].tolist(), key="admin_edit_user")
        if not selected_username:
            st.info("Aucun utilisateur selectionne.")
            return
        selected = df[df["username"] == selected_username].iloc[0].to_dict()
        selected_user = get_user_by_username(selected_username)
        if selected_user is None:
            st.error("Utilisateur introuvable.")
            return

        # NOTE: not using st.form here so cascade updates immediately.
        full_name = st.text_input("Nom complet", value=str(selected.get("full_name") or ""), key=f"edit_full_name_{selected_username}")
        role = st.selectbox(
            "Profil",
            ["viewer", "manager", "admin"],
            index=["viewer", "manager", "admin"].index(str(selected.get("role") or "viewer")),
            key=f"edit_role_{selected_username}",
        )
        allowed = st.multiselect(
            "Volets autorises",
            [p for p in ALL_PAGES if p != "Administration"],
            default=[p for p in selected_user.allowed_pages if p != "Administration"],
            disabled=(role == "admin"),
            key=f"edit_allowed_{selected_username}",
        )
        locked_org_level = st.selectbox(
            "Perimetre verrouille (niveau)",
            ["(aucun)"] + ORG_LEVELS,
            index=0 if not selected_user.locked_org_level else (["(aucun)"] + ORG_LEVELS).index(selected_user.locked_org_level),
            key=f"edit_locked_level_{selected_username}",
        )

        locked_scope_value = ""
        parents = infer_org_parents(selected_user.locked_scope_value)
        if locked_org_level != "(aucun)":
            if not ref_month_key:
                st.warning("Choisis une 'Periode de reference' pour activer la selection en cascade.")
                locked_scope_value = st.text_input(
                    "Valeur perimetre (saisie)",
                    value=str(selected_user.locked_scope_value or ""),
                    key=f"edit_locked_value_manual_{selected_username}",
                )
            else:
                site_options = admin_org_options(ref_month_key, "Site", None, None, None) or ["(aucun)"]
                parent_site = parents.get("Site")
                site_default = parent_site if isinstance(parent_site, str) and parent_site in site_options else (site_options[0] if site_options else "(aucun)")
                site_value = st.selectbox(
                    "Site",
                    site_options,
                    index=site_options.index(site_default),
                    key=f"edit_scope_site_{selected_username}",
                )
                site_value = None if site_value == "(aucun)" else site_value

                entite_value = None
                if locked_org_level in ("Entite", "Division", "Service"):
                    entite_options = admin_org_options(ref_month_key, "Entite", site_value, None, None) or ["(aucun)"]
                    parent_entite = parents.get("Entite")
                    entite_default = parent_entite if isinstance(parent_entite, str) and parent_entite in entite_options else (entite_options[0] if entite_options else "(aucun)")
                    entite_value = st.selectbox(
                        "Entite",
                        entite_options,
                        index=entite_options.index(entite_default),
                        key=f"edit_scope_entite_{selected_username}__{site_value}",
                    )
                    entite_value = None if entite_value == "(aucun)" else entite_value

                division_value = None
                if locked_org_level in ("Division", "Service"):
                    division_options = admin_org_options(ref_month_key, "Division", site_value, entite_value, None) or ["(aucun)"]
                    parent_division = parents.get("Division")
                    division_default = parent_division if isinstance(parent_division, str) and parent_division in division_options else (division_options[0] if division_options else "(aucun)")
                    division_value = st.selectbox(
                        "Division",
                        division_options,
                        index=division_options.index(division_default),
                        key=f"edit_scope_division_{selected_username}__{site_value}__{entite_value}",
                    )
                    division_value = None if division_value == "(aucun)" else division_value

                service_value = None
                if locked_org_level == "Service":
                    service_options = admin_org_options(ref_month_key, "Service", site_value, entite_value, division_value) or ["(aucun)"]
                    parent_service = parents.get("Service")
                    service_default = parent_service if isinstance(parent_service, str) and parent_service in service_options else (service_options[0] if service_options else "(aucun)")
                    service_value = st.selectbox(
                        "Service",
                        service_options,
                        index=service_options.index(service_default),
                        key=f"edit_scope_service_{selected_username}__{site_value}__{entite_value}__{division_value}",
                    )
                    service_value = None if service_value == "(aucun)" else service_value

                locked_scope_value = {
                    "Site": site_value,
                    "Entite": entite_value,
                    "Division": division_value,
                    "Service": service_value,
                }.get(locked_org_level) or ""
        else:
            locked_scope_value = st.text_input("Valeur perimetre", value=str(selected_user.locked_scope_value or ""), key=f"edit_locked_value_{selected_username}")

        is_active = st.checkbox("Actif", value=int(selected.get("is_active") or 0) == 1, key=f"edit_active_{selected_username}")
        new_password = st.text_input("Nouveau mot de passe (optionnel)", type="password", key=f"edit_new_password_{selected_username}")
        submitted = st.button("Enregistrer", type="primary", key=f"edit_submit_{selected_username}")

        if submitted:
            user_id = int(selected["id"])
            lvl = None if locked_org_level == "(aucun)" else locked_org_level
            val = locked_scope_value.strip() or None
            if lvl and not val:
                st.error("Perimetre verrouille: selectionner une valeur.")
                return
            allowed_pages = ALL_PAGES if role == "admin" else allowed
            if role != "admin" and not allowed_pages:
                st.error("Selectionner au moins un volet autorise.")
                return
            update_user_access(
                user_id=user_id,
                full_name=full_name,
                role=role,
                allowed_pages=allowed_pages,
                locked_org_level=lvl,
                locked_scope_value=val,
                is_active=is_active,
            )
            if new_password:
                issues = validate_password(new_password)
                if issues:
                    st.error("Mot de passe invalide: " + ", ".join(issues))
                    return
                set_password(user_id, new_password)
            actor = get_current_user()
            log_event(
                "user_update",
                actor_username=actor.username if actor else None,
                target=selected_username,
                details={"role": role, "locked_org_level": lvl, "locked_scope_value": val, "password_changed": bool(new_password)},
            )
            set_flash(f"Compte mis a jour: {selected_username}", "success")
            request_scroll_top()
            st.rerun()

    with admin_containers.get("Supprimer", st.container()):
        if df.empty:
            st.info("Aucun utilisateur a supprimer.")
            return
        st.subheader("Supprimer un compte")
        selected_username = st.selectbox("Utilisateur a supprimer", df["username"].tolist(), key="admin_delete_user")
        if not selected_username:
            st.info("Aucun utilisateur selectionne.")
            return
        selected = df[df["username"] == selected_username].iloc[0].to_dict()
        user_id = int(selected["id"])
        current = get_current_user()
        if current and current.username == selected_username:
            st.warning("Impossible de supprimer l'utilisateur connecte.")
        typed = st.text_input("Confirmer en tapant l'identifiant", value="", key="admin_delete_confirm")
        confirm = st.checkbox("Je confirme la suppression definitive", value=False, key="admin_delete_check")
        disabled = (typed.strip() != selected_username) or (not confirm) or (current and current.username == selected_username)
        if st.button("Supprimer", type="primary", disabled=disabled, key="admin_delete_btn"):
            # Prevent deleting last active admin
            selected_role = str(selected.get("role") or "")
            selected_active = int(selected.get("is_active") or 0) == 1
            if selected_role == "admin" and selected_active and count_active_admins() <= 1:
                st.error("Impossible: dernier administrateur actif.")
                return
            delete_user(user_id)
            actor = get_current_user()
            log_event("user_delete", actor_username=actor.username if actor else None, target=selected_username)
            set_flash(f"Utilisateur supprime: {selected_username}", "success")
            request_scroll_top()
            st.rerun()

    with admin_containers.get("Audit", st.container()):
        st.subheader("Journal d'audit")
        with connect() as connection:
            actors_df = pd.read_sql_query(
                "SELECT DISTINCT actor_username FROM audit_log WHERE actor_username IS NOT NULL ORDER BY actor_username",
                connection,
            )
            actions_df = pd.read_sql_query(
                "SELECT DISTINCT action FROM audit_log ORDER BY action",
                connection,
            )
        actor_options = ["(tous)"] + [str(v) for v in actors_df["actor_username"].tolist() if v]
        action_options = ["(tous)"] + [str(v) for v in actions_df["action"].tolist() if v]

        c1, c2, c3, c4 = st.columns([1, 1, 1.5, 0.8])
        with c1:
            actor = st.selectbox("Utilisateur", actor_options, index=0, key="audit_actor")
        with c2:
            action = st.selectbox("Action", action_options, index=0, key="audit_action")
        with c3:
            target_contains = st.text_input("Cible contient", value="", key="audit_target")
        with c4:
            limit = st.number_input("Limite", min_value=50, max_value=2000, value=200, step=50, key="audit_limit")

        df_audit = load_audit_log(
            limit=int(limit),
            actor=None if actor == "(tous)" else actor,
            action=None if action == "(tous)" else action,
            target_contains=target_contains.strip() or None,
        )
        if df_audit.empty:
            st.info("Aucun evenement.")
        else:
            render_table(style_dataframe(df_audit, theme), theme, use_container_width=True, hide_index=True, height=420)


def render_app(*, page_override: str | None = None, show_volet: bool = True) -> None:
    """Render the app.

    - show_volet=True: show sidebar volet selector (single-page mode)
    - show_volet=False + page_override set: render a specific volet (multipage mode)
    """
    # Run the existing main flow, but optionally override the selected page.
    # This also hides the volet selector when used from multipage scripts.
    if (not show_volet) and page_override:
        st.session_state["_page_override"] = page_override
        st.session_state["_hide_volet"] = True
    else:
        st.session_state.pop("_page_override", None)
        st.session_state.pop("_hide_volet", None)
    main()


if __name__ == "__main__":
    main()
