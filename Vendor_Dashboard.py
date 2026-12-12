from pathlib import Path as _live_path
import streamlit as _live_st
if not globals().get("_LIVE_EXEC_ACTIVE", False):
    _live_file = _live_path(__file__).resolve()
    _live_scope = {"__name__": __name__, "__file__": str(_live_file), "__package__": __package__, "_LIVE_EXEC_ACTIVE": True}
    exec(compile(_live_file.read_bytes(), str(_live_file), "exec"), _live_scope)
    _live_st.stop()

from pathlib import Path
from io import BytesIO
import html
import re
from urllib.parse import urlencode

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="Vendor Log Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

BASE = Path(__file__).resolve().parent
DEFAULT_SOURCE = BASE / "Document Status Report_EPC1&EPC2 VENDOR LOG.xlsx"
SHEET_NAME = "Vendor Log Detail"

NAVY = "#0B2F5B"
BLUE = "#1677F2"
TEAL = "#00A6A6"
ORANGE = "#F59E0B"
RED = "#DC2626"
GRAY = "#64748B"
STATUS_COLORS = {
    "Awaiting Employer Response": BLUE,
    "Code 1": TEAL,
    "Code 2": ORANGE,
    "Code 3": RED,
    "Code 4": "#7C8DA6",
    "Pending Publication": "#8B5CF6",
    "No Status": "#CBD5E1",
}

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Montserrat:wght@700&display=swap');
    .hero h1,.section-title,.kpi-label,h1,h2,h3,h4,
    div[data-testid="stMultiSelect"] label,div[data-testid="stTextInput"] label {
        font-family:'Montserrat',Arial,sans-serif !important;font-weight:700 !important;
    }
    .kpi-ring div,.kpi-value,.kpi-note {font-family:'Inter',Arial,sans-serif !important;}
    [data-testid="stAppViewContainer"] {background: linear-gradient(135deg,#F3F7FB 0%,#E9F0F7 100%);}
    [data-testid="stHeader"] {background: transparent;}
    .block-container {max-width:100%; padding-top:.35rem; padding-bottom:1rem;}
    .hero {background: linear-gradient(100deg,#0B2F5B,#155A91); color:white; padding:3px 10px;
           border-radius:8px; box-shadow:0 6px 20px rgba(11,47,91,.18); margin-bottom:3px;}
    .hero h1 {font-size:clamp(19px,1.45vw,25px); margin:0; line-height:1.0; font-weight:850; text-align:center;}
    .hero p {display:none;}
    .kpi {background:linear-gradient(135deg,var(--kpi-color),color-mix(in srgb,var(--kpi-color) 78%, #0B1F33)); border:1px solid rgba(255,255,255,.22); border-radius:8px; padding:9px 14px; text-align:center; display:flex; flex-direction:column; align-items:center; justify-content:center;
          box-shadow:0 3px 12px rgba(15,54,88,.07); height:92px; min-height:92px; margin:0 6px; box-sizing:border-box; overflow:hidden;}
    .kpi-form {margin:0; padding:0; width:100%;}
    .kpi-form button.kpi {width:calc(100% - 12px); color:white; cursor:pointer; font-family:inherit;}
    .kpi-form button.kpi:hover {transform:translateY(-1px); filter:brightness(1.05); box-shadow:0 6px 16px rgba(15,54,88,.18);}
    .kpi-label {color:#FFFFFF; text-align:center; width:100%; min-height:28px; display:flex; align-items:center; justify-content:center; line-height:1.05; font-size:12px; font-weight:800; letter-spacing:.03em; text-transform:uppercase;}
    .kpi-value {color:#FFFFFF; text-align:center; width:100%; line-height:1; font-size:27px; line-height:1.15; font-weight:900; margin-top:3px;}
    .kpi-note {color:rgba(255,255,255,.88); text-align:center; width:100%; font-size:11px; margin-top:4px;}
    .section-title {color:#082F49; font-size:15px; font-weight:850; margin:1px 0 4px;}
    [data-testid="stSidebar"] {display:none;}
    [data-testid="collapsedControl"] {display:none;}
    div[data-baseweb="select"] > div {min-height:28px !important;font-size:11px !important;}
    div[data-testid="stMultiSelect"] label, div[data-testid="stTextInput"] label {font-size:10px !important;font-weight:800 !important;color:#334155 !important;}
    [data-testid="stDataFrame"] {border:1px solid #D9E3EC; border-radius:10px; overflow:hidden;}

    div.stButton > button {
        min-height:36px !important; border-radius:9px !important;
        font-size:12px !important; font-weight:800 !important; letter-spacing:.02em !important;
        border:1px solid #B8CAD8 !important; box-shadow:0 2px 7px rgba(15,54,88,.10) !important;
    }

    .kpi {flex-direction:row !important; justify-content:space-between !important; gap:8px !important;}
    .kpi-main {flex:1; min-width:0; text-align:center;}
    .kpi-ring {width:54px;height:54px;min-width:54px;border-radius:50%;display:grid;place-items:center;
        background:conic-gradient(#FFFFFF 0 var(--pct), rgba(255,255,255,.24) var(--pct) 360deg);
        box-shadow:inset 0 0 0 1px rgba(255,255,255,.15);}
    .kpi-ring::before {content:"";grid-area:1/1;width:39px;height:39px;border-radius:50%;background:var(--kpi-color);}
    .kpi-ring div {grid-area:1/1;z-index:1;color:#FFFFFF;font-size:11px;font-weight:900;letter-spacing:-.02em;}
    </style>
    """,
    unsafe_allow_html=True,
)


def clean_text(series: pd.Series) -> pd.Series:
    return series.astype("string").fillna("").str.strip()


def find_col(columns, *candidates):
    lookup = {re.sub(r"\s+", " ", str(c).strip().upper()): c for c in columns}
    for candidate in candidates:
        key = re.sub(r"\s+", " ", candidate.strip().upper())
        if key in lookup:
            return lookup[key]
    return None


@st.cache_data(show_spinner=False)
def load_data(source_bytes=None, source_path=None, source_version=None):
    source = BytesIO(source_bytes) if source_bytes is not None else source_path
    df = pd.read_excel(source, sheet_name=SHEET_NAME, dtype=object, engine="openpyxl")
    df.columns = [re.sub(r"\s+", " ", str(c).strip()) for c in df.columns]
    df = df.dropna(how="all").copy()

    aliases = {
        "Project": ["PROJE", "PROJECT"],
        "Awaiting": ["AWATING", "AWAITING"],
        "Document No": ["Document No", "DOCUMENT NUMBER", "DRAWING NUMBER"],
        "Revision": ["Rev.", "REV", "REVISION"],
        "Title": ["Title", "DOCUMENT TITLE"],
        "Category": ["Category"],
        "Status": ["S.R.Status", "STATUS", "S.R. STATUS"],
        "Originator": ["Originator", "VENDOR"],
        "Transmittal Number": ["Transmittal Number", "TRANSMITTAL NO"],
        "Transmittal Date": ["Transmittal Date"],
        "Response Transmittal": ["Response Transmittal"],
        "Code": ["Code"],
        "Response Date": ["Response Date"],
        "Unit": ["Unit"],
        "Speciality": ["Speciality", "SPECIALTY", "DISCIPLINE"],
        "Subject": ["Subject"],
        "Equipment": ["Equipment"],
    }
    rename_map = {}
    for standard, candidates in aliases.items():
        found = find_col(df.columns, *candidates)
        if found is not None:
            rename_map[found] = standard
    df = df.rename(columns=rename_map)

    required = ["Project", "Document No", "Status", "Originator"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError("Vendor Log Detail sayfasında gerekli sütunlar bulunamadı: " + ", ".join(missing))

    text_cols = [
        "Project", "Awaiting", "Document No", "Revision", "Title", "Category", "Status",
        "Originator", "Transmittal Number", "Response Transmittal", "Code", "Unit",
        "Speciality", "Subject", "Equipment"
    ]
    for col in text_cols:
        if col not in df.columns:
            df[col] = ""
        df[col] = clean_text(df[col])

    df["Project"] = df["Project"].str.replace(r"\s+", "", regex=True).str.upper()
    df["Status"] = df["Status"].replace("", "No Status")
    df["Originator"] = df["Originator"].replace("", "Unknown Originator")
    df["Category"] = df["Category"].replace("", "Unspecified")
    df["Unit"] = df["Unit"].replace("", "Unspecified")
    df["Speciality"] = df["Speciality"].replace("", "Unspecified")
    df = df[df["Document No"].ne("")].copy()

    for col in ["Transmittal Date", "Response Date"]:
        if col in df.columns:
            dt = pd.to_datetime(df[col], errors="coerce")
            df[col] = dt.dt.strftime("%d.%m.%Y").fillna(clean_text(df[col]))
        else:
            df[col] = ""
    return df


def unique_count(frame, col="Document No"):
    return int(frame[col].nunique()) if col in frame.columns else 0


def fmt(value):
    return f"{int(value):,}".replace(",", ".")


def kpi(label, value, note="", color="#0B2F5B", percent=None, target=None, preserved_params=None):
    pct = 0 if percent is None else max(0.0, min(float(percent), 100.0))
    pct_html = "" if percent is None else (
        f'<div class="kpi-ring" style="--pct:{pct*3.6}deg"><div>{pct:.1f}%</div></div>'
    )
    hidden = "".join(
        f'<input type="hidden" name="{html.escape(str(name), quote=True)}" value="{html.escape(str(value), quote=True)}">'
        for name, value in (preserved_params or [])
    )
    target_value = html.escape(str(target or label), quote=True)
    st.markdown(
        f'<form class="kpi-form" method="get" action="">{hidden}'
        f'<button class="kpi" type="submit" name="kpi" value="{target_value}" style="--kpi-color:{color}" '
        f'title="Open {html.escape(label, quote=True)} document list">'
        f'<div class="kpi-main"><div class="kpi-label">{label}</div><div class="kpi-value">{fmt(value)}</div></div>'
        f'{pct_html}</button></form>',
        unsafe_allow_html=True,
    )


def multiselect_filter(label, frame, column, key):
    values = sorted(v for v in frame[column].dropna().astype(str).unique() if v)
    selected = st.multiselect(label, values, key=key)
    return selected


uploaded = None
try:
    if DEFAULT_SOURCE.exists():
        data = load_data(source_path=str(DEFAULT_SOURCE), source_version=(DEFAULT_SOURCE.stat().st_mtime_ns, DEFAULT_SOURCE.stat().st_size))
        source_label = DEFAULT_SOURCE.name
    else:
        st.error("Vendor Log Excel file was not found in the application folder.")
        st.stop()
except Exception as exc:
    st.error(f"File could not be read: {exc}")
    st.stop()

def clear_all_filters():
    for key in ["f_project", "f_unit", "f_status", "f_speciality", "f_originator"]:
        st.session_state[key] = []
    st.session_state["search_document"] = ""

def refresh_dashboard():
    load_data.clear()

def get_query_values():
    """Read query parameters with support for both current and older Streamlit releases."""
    try:
        query = st.query_params
        return {key: query.get_all(key) for key in query.keys()}
    except Exception:
        try:
            return st.experimental_get_query_params()
        except Exception:
            return {}


query_values = get_query_values()
filter_params = [
    ("project", "f_project", "Project"),
    ("unit", "f_unit", "Unit"),
    ("status", "f_status", "Status"),
    ("speciality", "f_speciality", "Speciality"),
    ("originator", "f_originator", "Originator"),
]
for param_name, state_key, column in filter_params:
    if state_key not in st.session_state:
        incoming = query_values.get(param_name, [])
        if not isinstance(incoming, list):
            incoming = [incoming]
        allowed = set(data[column].dropna().astype(str).unique())
        st.session_state[state_key] = [value for value in incoming if value in allowed]
if "search_document" not in st.session_state:
    incoming_search = query_values.get("search", [""])
    if not isinstance(incoming_search, list):
        incoming_search = [incoming_search]
    st.session_state["search_document"] = incoming_search[0] if incoming_search else ""

incoming_kpi = query_values.get("kpi", [])
if not isinstance(incoming_kpi, list):
    incoming_kpi = [incoming_kpi]
active_kpi = incoming_kpi[0] if incoming_kpi else ""
valid_kpis = {"__TOTAL__", "Awaiting Employer Response", "Code 1", "Code 2", "Code 3", "Code 4", "M - VOID", "Pending Publication"}
if active_kpi not in valid_kpis:
    active_kpi = ""

if active_kpi:
    project_sel = st.session_state.get("f_project", [])
    unit_sel = st.session_state.get("f_unit", [])
    status_sel = st.session_state.get("f_status", [])
    speciality_sel = st.session_state.get("f_speciality", [])
    originator_sel = st.session_state.get("f_originator", [])
    search_text = st.session_state.get("search_document", "")
else:
    st.markdown('<div class="section-title">FILTERS</div>', unsafe_allow_html=True)
    f1,f2,f3,f4 = st.columns(4)
    with f1:
        project_sel=multiselect_filter("PROJECT",data,"Project","f_project")
        unit_sel=multiselect_filter("UNIT",data,"Unit","f_unit")
    with f2:
        status_sel=multiselect_filter("DOCUMENT STATUS",data,"Status","f_status")
        speciality_sel=multiselect_filter("Speciality",data,"Speciality","f_speciality")
    with f3:
        originator_sel=multiselect_filter("ORIGINATOR / VENDOR",data,"Originator","f_originator")
        search_text=st.text_input("SEARCH DOCUMENT NO / TITLE",placeholder="E.g. CAL-0001",key="search_document")
    with f4:
        st.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)
        b1, b2 = st.columns(2, gap="small")
        with b1:
            st.button("↻ REFRESH", use_container_width=True, type="primary", on_click=refresh_dashboard)
        with b2:
            st.button("✕ CLEAR FILTERS", use_container_width=True, on_click=clear_all_filters)

filtered = data.copy()
for col, selected in [
    ("Project", project_sel), ("Status", status_sel), ("Originator", originator_sel),
    ("Unit", unit_sel), ("Speciality", speciality_sel),
]:
    if selected:
        filtered = filtered[filtered[col].isin(selected)]
if search_text.strip():
    term = re.escape(search_text.strip())
    mask = filtered["Document No"].str.contains(term, case=False, na=False, regex=True)
    mask |= filtered["Title"].str.contains(term, case=False, na=False, regex=True)
    filtered = filtered[mask]

preserved_params = []
for param_name, values in [
    ("project", project_sel), ("unit", unit_sel), ("status", status_sel),
    ("speciality", speciality_sel), ("originator", originator_sel),
]:
    preserved_params.extend((param_name, value) for value in values)
if search_text.strip():
    preserved_params.append(("search", search_text.strip()))

if active_kpi and active_kpi != "__TOTAL__":
    filtered = filtered[filtered["Status"].eq(active_kpi)]

if active_kpi:
    detail_title = "TOTAL DOCUMENT" if active_kpi == "__TOTAL__" else active_kpi.upper()
    back_query = urlencode(preserved_params, doseq=True)
    back_href = "?" + back_query if back_query else "?"
    st.markdown(
        '<div class="hero" style="display:flex;align-items:center;justify-content:space-between;padding:8px 12px">'
        f'<h1 style="flex:1">{html.escape(detail_title)} DOCUMENT LIST</h1>'
        f'<a href="{html.escape(back_href, quote=True)}" target="_self" '
        'style="background:#fff;color:#0B2F5B;text-decoration:none;border-radius:7px;padding:8px 13px;'
        'font-size:12px;font-weight:850;white-space:nowrap">← BACK TO DASHBOARD</a></div>',
        unsafe_allow_html=True,
    )
else:
    st.markdown(
        '<div class="hero"><h1>VENDOR DETAIL DASHBOARD</h1></div>',
        unsafe_allow_html=True,
    )

if not active_kpi:
    status_kpi_order = ["Awaiting Employer Response", "Code 1", "Code 2", "Code 3", "Code 4", "M - VOID", "Pending Publication"]
    status_kpi_values = [(name, unique_count(filtered[filtered["Status"].eq(name)])) for name in status_kpi_order if filtered["Status"].eq(name).any()]
    kpi_cols = st.columns(1 + len(status_kpi_values))
    kpi_color_map = {
        "Total Document":"#0B2F5B",
        "Awaiting Employer Response":"#2563EB",
        "Code 1":"#059669",
        "Code 2":"#F59E0B",
        "Code 3":"#DC2626",
        "Code 4":"#059669",
        "M - VOID":"#92400E",
        "Pending Publication":"#7C3AED",
    }
    total_docs = max(unique_count(filtered), 1)
    with kpi_cols[0]:
        kpi("Total Document", unique_count(filtered), "", kpi_color_map["Total Document"], None, "__TOTAL__", preserved_params)
    for idx, (name, value) in enumerate(status_kpi_values, start=1):
        with kpi_cols[idx]:
            kpi(name, value, "", kpi_color_map.get(name,"#0B2F5B"), value / total_docs * 100, name, preserved_params)

    st.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)
    chart_col, epc_col = st.columns([2.35, 1], gap="medium")
    with chart_col:
        status_counts=(filtered.groupby("Status")["Document No"].nunique().reset_index(name="Documents").sort_values("Documents",ascending=True))
        total_status=max(int(status_counts["Documents"].sum()),1)
        status_counts["Share"]=(status_counts["Documents"]/total_status*100).round(1)
        status_counts["Label"]=status_counts.apply(lambda r: f'{int(r["Documents"]):,}  •  {r["Share"]:.1f}%'.replace(',', '.'),axis=1)
        colors={"Code 1":"#059669","Code 2":"#F59E0B","Code 3":"#DC2626","Code 4":"#059669","Awaiting Employer Response":"#2563EB","M - VOID":"#92400E","Pending Publication":"#7C3AED","No Status":"#64748B"}
        fig=go.Figure(go.Bar(x=status_counts["Documents"],y=status_counts["Status"],orientation="h",text=status_counts["Label"],textposition="outside",cliponaxis=False,marker=dict(color=[colors.get(v,"#347CC5") for v in status_counts["Status"]],line=dict(width=0)),hovertemplate="<b>%{y}</b><br>Documents: %{x:,}<extra></extra>"))
        fig.update_layout(title=dict(text="STATUS",x=.02,font=dict(size=20,color="#12385B",family="Montserrat")),height=390,showlegend=False,margin=dict(l=20,r=145,t=55,b=20),paper_bgcolor="#F8FAFD",plot_bgcolor="#F8FAFD",xaxis=dict(visible=False),yaxis=dict(title=None,showgrid=False,tickmode="array",tickvals=status_counts["Status"],ticktext=[f"<b>{v}</b>" for v in status_counts["Status"]],tickfont=dict(size=15,color="#102A43",family="Inter"),automargin=True),bargap=.28)
        fig.update_traces(textfont=dict(size=14,color="#0B2F5B",family="Inter"))
        st.plotly_chart(fig,use_container_width=True,config={"displayModeBar":False})
    with epc_col:
        project_col = "Project" if "Project" in filtered.columns else None
        if project_col:
            epc_counts=(filtered[filtered[project_col].isin(["EPC1","EPC2"])].groupby(project_col)["Document No"].nunique().reindex(["EPC1","EPC2"],fill_value=0))
            total=int(epc_counts.sum())
            epc_fig=go.Figure(go.Pie(labels=["EPC1","⚓ EPC2"],values=epc_counts.values,hole=.60,sort=False,direction="clockwise",textinfo="label+value",textposition="inside",texttemplate="<b>%{label}</b><br><b>%{value:,}</b>",insidetextorientation="horizontal",textfont=dict(size=19,color="#FFFFFF",family="Inter"),marker=dict(colors=["#155C8A","#5BB6E6"],line=dict(color="#F8FAFD",width=5)),hovertemplate="<b>%{label}</b><br>Documents: %{value:,}<extra></extra>"))
            epc_fig.add_annotation(text=f"<b>{total:,}</b><br><span style='font-size:11px'>TOTAL</span>".replace(',', '.'),x=.5,y=.5,showarrow=False,font=dict(size=24,color="#12385B",family="Inter"))
            epc_fig.update_layout(title=dict(text="PROJECT",x=.5,xanchor="center",font=dict(size=20,color="#12385B",family="Montserrat")),height=390,showlegend=False,margin=dict(l=10,r=10,t=55,b=20),paper_bgcolor="#F8FAFD")
            st.plotly_chart(epc_fig,use_container_width=True,config={"displayModeBar":False})
        else:
            st.warning("PROJECT column not found in source data.")

st.markdown('<div class="section-title">DOCUMENT DETAIL</div>', unsafe_allow_html=True)
display_cols = [
    "Project", "Document No", "Revision", "Title", "Category", "Status", "Originator",
    "Transmittal Number", "Transmittal Date", "Response Transmittal", "Code", "Response Date",
    "Unit", "Speciality", "Subject", "Equipment"
]
detail = filtered[[c for c in display_cols if c in filtered.columns]].copy()
# Fast colored detail table with client-side paging and filtered XLSX export.
import html as _html
import json as _json
import streamlit.components.v1 as components

def render_detail_table(frame):
    cols=list(frame.columns)
    names={"Project":"PROJECT","Document No":"DOCUMENT NO","Revision":"REV","Status":"STATUS","Originator":"ORIGINATOR"}
    # Satir renkleri STATUS'tan bagimsizdir; her satir sirayla farkli pastel renk alir.
    row_colors=["#E8F3FF", "#E8F8EE", "#FFF5DD", "#F5EAFE", "#E6F8F8", "#FFECEE"]
    data=[]
    for index,row in enumerate(frame.itertuples(index=False,name=None)):
        values=['' if pd.isna(v) else str(v) for v in row]
        data.append([values,row_colors[index % len(row_colors)]])
    payload=_json.dumps(data,ensure_ascii=False,separators=(',',':')).replace('<','\u003c').replace('>','\u003e').replace('&','\u0026')
    headers=''.join('<th data-date="'+('1' if 'date' in c.lower() else '0')+'">'+_html.escape(names.get(c,c))+' <span class="arrow">↕</span></th>' for c in cols)
    inputs=''.join('<th><input type="search" aria-label="'+_html.escape(c)+' filter"></th>' for c in cols)
    return r"""<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Montserrat:wght@700&display=swap');
    thead tr:first-child th {font-family:'Montserrat',Arial,sans-serif !important;font-weight:700 !important;}

    *{box-sizing:border-box}body{margin:0;font:13px 'Inter',Arial,sans-serif;color:#14283d}
    td,input,.bar,.pager,button {font-family:'Inter',Arial,sans-serif !important;}
    .bar{display:flex;justify-content:space-between;align-items:center;margin-bottom:7px;gap:10px;font-weight:600}
    .actions{display:flex;align-items:center;gap:7px}
    #export{background:#0b6bcb;color:white;border-color:#0b6bcb;font-weight:700}
    button{background:white;border:1px solid #b9cfe0;border-radius:6px;padding:6px 10px;color:#12385b;cursor:pointer}
    .viewport{height:720px;overflow:auto;border:1px solid #b9cfe0;border-radius:8px}
    table{border-collapse:separate;border-spacing:0;width:max-content;min-width:100%}
    th,td{white-space:nowrap;text-align:left;border-right:1px solid #d7e0e8;border-bottom:1px solid #d7e0e8}
    thead tr:first-child th{position:sticky;top:0;z-index:3;background:#12385b;color:#fff;height:38px;padding:8px;cursor:pointer}
    thead tr:nth-child(2) th{position:sticky;top:38px;z-index:3;background:#d9e9f7;padding:4px}
    input{width:100%;min-width:0;height:29px;border:1px solid #9abbd2;border-radius:4px;padding:5px}
    td{background:var(--bg);height:33px;padding:7px 8px;max-width:350px;overflow:hidden;text-overflow:ellipsis}
    tbody tr:hover td{filter:brightness(.95)}.arrow{font-size:11px;color:#bed7ed}
    th:nth-child(1){min-width:0}th:nth-child(2){min-width:290px}th:nth-child(3){min-width:0}
    th:nth-child(4){min-width:320px}th:nth-child(6){min-width:220px}th:nth-child(7){min-width:260px}
    /* Compact columns in DOCUMENT DETAIL, including their filter fields. */
    table th:nth-child(1),table td:nth-child(1){width:85px;min-width:85px;max-width:85px}
    table th:nth-child(3),table td:nth-child(3){width:62px;min-width:62px;max-width:62px}
    table th:nth-child(5),table td:nth-child(5){width:85px;min-width:85px;max-width:85px}
    table th:nth-child(9),table td:nth-child(9){width:130px;min-width:130px;max-width:130px}
    table th:nth-child(11),table td:nth-child(11){width:100px;min-width:100px;max-width:100px}
    table th:nth-child(12),table td:nth-child(12){width:130px;min-width:130px;max-width:130px}
    .bottom{display:flex;justify-content:flex-end;align-items:center;margin-top:8px;gap:8px}
    .pager{display:flex;align-items:center;gap:6px;white-space:nowrap}
    </style><div class="bar"><span id="count"></span><div class="actions"><button id="export" type="button">DOWNLOAD FILTERED TABLE AS EXCEL</button><button id="clear" type="button">CLEAR FILTERS</button></div></div>
    <div class="viewport"><table><thead><tr class="titles">"""+headers+"</tr><tr class='filters'>"+inputs+"</tr></thead><tbody id='body'></tbody></table></div>"+r"""
    <div class="bottom"><div class="pager"><button id="prev" type="button">◀</button><span id="page"></span><button id="next" type="button">▶</button></div></div>
    <script>
    const allRows="""+payload+r""";
    const inputs=Array.from(document.querySelectorAll('.filters input'));
    const heads=Array.from(document.querySelectorAll('.titles th'));
    const tbody=document.getElementById('body');
    const dateCols=new Set(heads.flatMap((h,i)=>h.dataset.date==='1'?[i]:[]));
    let filtered=allRows.slice(),page=0,sortIdx=-1,ascending=true;
    const PAGE_SIZE=500;
    function escapeHTML(v){return String(v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');}
    function dateValue(v){const m=String(v).trim().match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{4})$/);
      if(m)return Date.UTC(+m[3],+m[2]-1,+m[1]);const iso=String(v).match(/^(\d{4})-(\d{2})-(\d{2})/);
      return iso?Date.UTC(+iso[1],+iso[2]-1,+iso[3]):null;}
    function sortRows(){if(sortIdx<0)return;const i=sortIdx,dir=ascending?1:-1;
      filtered.sort((a,b)=>{const av=a[0][i],bv=b[0][i];if(dateCols.has(i)){
        const ad=dateValue(av),bd=dateValue(bv);if(ad===null&&bd===null)return 0;
        if(ad===null)return 1;if(bd===null)return -1;return (ad-bd)*dir;}
        return av.localeCompare(bv,'tr',{numeric:true})*dir;});}
    function draw(){const pages=Math.max(1,Math.ceil(filtered.length/PAGE_SIZE));page=Math.max(0,Math.min(page,pages-1));
      const part=filtered.slice(page*PAGE_SIZE,(page+1)*PAGE_SIZE);
      tbody.innerHTML=part.map(r=>'<tr style="--bg:'+r[1]+'">'+r[0].map(v=>'<td title="'+escapeHTML(v)+'">'+escapeHTML(v)+'</td>').join('')+'</tr>').join('');
      document.getElementById('count').textContent='DOCUMENT DETAIL: '+filtered.length+' / '+allRows.length+' rows';
      document.getElementById('page').textContent=(page+1)+' / '+pages;
      document.getElementById('prev').disabled=page===0;document.getElementById('next').disabled=page===pages-1;}
    function filter(){const terms=inputs.map(i=>i.value.trim().toLocaleLowerCase('tr'));
      filtered=allRows.filter(r=>terms.every((t,i)=>!t||r[0][i].toLocaleLowerCase('tr').includes(t)));
      page=0;sortRows();draw();}
    let debounce;inputs.forEach(i=>i.addEventListener('input',()=>{clearTimeout(debounce);debounce=setTimeout(filter,180);}));
    document.getElementById('clear').addEventListener('click',()=>{inputs.forEach(i=>i.value='');filter();});
    heads.forEach((h,i)=>h.addEventListener('click',()=>{ascending=sortIdx===i?!ascending:true;sortIdx=i;
      heads.forEach(x=>x.querySelector('.arrow').textContent='↕');h.querySelector('.arrow').textContent=ascending?'▲':'▼';sortRows();page=0;draw();}));
    document.getElementById('prev').addEventListener('click',()=>{page--;draw();});
    document.getElementById('next').addEventListener('click',()=>{page++;draw();});
    function xml(v){return escapeHTML(v).replace(/&#39;/g,'&apos;');}
    function col(i){let r='';for(let n=i+1;n>0;n=Math.floor((n-1)/26))r=String.fromCharCode(65+(n-1)%26)+r;return r;}
    function sheet(data){let body='';data.forEach((row,ri)=>{body+='<row r="'+(ri+1)+'">';row.forEach((v,ci)=>{
      body+='<c r="'+col(ci)+(ri+1)+'" t="inlineStr"><is><t xml:space="preserve">'+xml(v)+'</t></is></c>';});body+='</row>';});
      return '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+body+'</sheetData></worksheet>';}
    const u16=n=>[n&255,(n>>>8)&255],u32=n=>[n&255,(n>>>8)&255,(n>>>16)&255,(n>>>24)&255];
    const crcTable=Array.from({length:256},(_,i)=>{let c=i;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;return c>>>0;});
    function crc(bytes){let c=0xFFFFFFFF;for(const b of bytes)c=crcTable[(c^b)&255]^(c>>>8);return (c^0xFFFFFFFF)>>>0;}
    function zip(files){const enc=new TextEncoder(),chunks=[],central=[];let off=0;
      for(const [path,content] of files){const name=enc.encode(path),data=enc.encode(content),c=crc(data);
        const local=Uint8Array.from([...u32(0x04034b50),...u16(20),...u16(0x800),...u16(0),...u16(0),...u16(0),...u32(c),...u32(data.length),...u32(data.length),...u16(name.length),...u16(0),...name]);
        chunks.push(local,data);central.push(Uint8Array.from([...u32(0x02014b50),...u16(20),...u16(20),...u16(0x800),...u16(0),...u16(0),...u16(0),...u32(c),...u32(data.length),...u32(data.length),...u16(name.length),...u16(0),...u16(0),...u16(0),...u16(0),...u32(0),...u32(off),...name]));off+=local.length+data.length;}
      const size=central.reduce((a,b)=>a+b.length,0);const end=Uint8Array.from([...u32(0x06054b50),...u16(0),...u16(0),...u16(files.length),...u16(files.length),...u32(size),...u32(off),...u16(0)]);
      return new Blob([...chunks,...central,end],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});}
    document.getElementById('export').addEventListener('click',()=>{
      const labels=heads.map(h=>h.textContent.replace(/[↕▲▼]/g,'').trim());
      const data=[labels,...filtered.map(r=>r[0])];
      const files=[
      ['[Content_Types].xml','<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'],
      ['_rels/.rels','<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ['xl/workbook.xml','<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Filtered Vendor Log" sheetId="1" r:id="rId1"/></sheets></workbook>'],
      ['xl/_rels/workbook.xml.rels','<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'],
      ['xl/worksheets/sheet1.xml',sheet(data)]];
      const blob=zip(files),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download='Vendor_Log_Filtered.xlsx';
      document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),10000);
    });
    draw();
    </script>"""

components.html(render_detail_table(detail), height=810, scrolling=False)

st.markdown(
    "<div style='color:#64748B;font-size:11px;text-align:right;margin-top:8px'>"
    "Vendor Log Detail · Unique document anahtarı: Document No</div>",
    unsafe_allow_html=True,
)
