from pathlib import Path
from io import BytesIO
import re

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
    [data-testid="stAppViewContainer"] {background: linear-gradient(135deg,#F3F7FB 0%,#E9F0F7 100%);}
    [data-testid="stHeader"] {background: transparent;}
    .block-container {max-width:100%; padding-top:.35rem; padding-bottom:1rem;}
    .hero {background: linear-gradient(100deg,#0B2F5B,#155A91); color:white; padding:3px 10px;
           border-radius:8px; box-shadow:0 6px 20px rgba(11,47,91,.18); margin-bottom:3px;}
    .hero h1 {font-size:clamp(19px,1.45vw,25px); margin:0; line-height:1.0; font-weight:850; text-align:center;}
    .hero p {display:none;}
    .kpi {background:linear-gradient(135deg,var(--kpi-color),color-mix(in srgb,var(--kpi-color) 78%, #0B1F33)); border:1px solid rgba(255,255,255,.22); border-radius:8px; padding:9px 14px; text-align:center; display:flex; flex-direction:column; align-items:center; justify-content:center;
          box-shadow:0 3px 12px rgba(15,54,88,.07); height:92px; min-height:92px; margin:0 6px; box-sizing:border-box; overflow:hidden;}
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
def load_data(source_bytes=None, source_path=None):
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


def kpi(label, value, note="", color="#0B2F5B", percent=None):
    pct = 0 if percent is None else max(0.0, min(float(percent), 100.0))
    pct_html = "" if percent is None else (
        f'<div class="kpi-ring" style="--pct:{pct*3.6}deg"><div>{pct:.1f}%</div></div>'
    )
    st.markdown(
        f'<div class="kpi" style="--kpi-color:{color}">'
        f'<div class="kpi-main"><div class="kpi-label">{label}</div><div class="kpi-value">{fmt(value)}</div></div>'
        f'{pct_html}</div>',
        unsafe_allow_html=True,
    )


def multiselect_filter(label, frame, column, key):
    values = sorted(v for v in frame[column].dropna().astype(str).unique() if v)
    selected = st.multiselect(label, values, key=key)
    return selected


uploaded = None
try:
    if DEFAULT_SOURCE.exists():
        data = load_data(source_path=str(DEFAULT_SOURCE))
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

# Button actions use callbacks so widget session state is changed BEFORE
# Streamlit instantiates the widgets on the next run.




st.markdown(
    '<div class="hero"><h1>VENDOR DETAIL DASHBOARD</h1>'
    '</div>',
    unsafe_allow_html=True,
)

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
    kpi("Total Document", unique_count(filtered), "", kpi_color_map["Total Document"], None)
for idx, (name, value) in enumerate(status_kpi_values, start=1):
    with kpi_cols[idx]:
        kpi(name, value, "", kpi_color_map.get(name,"#0B2F5B"), value / total_docs * 100)

st.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)
chart_col, epc_col = st.columns([2.35, 1], gap="medium")
with chart_col:
    status_counts=(filtered.groupby("Status")["Document No"].nunique().reset_index(name="Documents").sort_values("Documents",ascending=True))
    total_status=max(int(status_counts["Documents"].sum()),1)
    status_counts["Share"]=(status_counts["Documents"]/total_status*100).round(1)
    status_counts["Label"]=status_counts.apply(lambda r: f'{int(r["Documents"]):,}  •  {r["Share"]:.1f}%'.replace(',', '.'),axis=1)
    colors={"Code 1":"#059669","Code 2":"#F59E0B","Code 3":"#DC2626","Code 4":"#059669","Awaiting Employer Response":"#2563EB","M - VOID":"#92400E","Pending Publication":"#7C3AED","No Status":"#64748B"}
    fig=go.Figure(go.Bar(x=status_counts["Documents"],y=status_counts["Status"],orientation="h",text=status_counts["Label"],textposition="outside",cliponaxis=False,marker=dict(color=[colors.get(v,"#347CC5") for v in status_counts["Status"]],line=dict(width=0)),hovertemplate="<b>%{y}</b><br>Documents: %{x:,}<extra></extra>"))
    fig.update_layout(title=dict(text="STATUS",x=.02,font=dict(size=20,color="#12385B")),height=390,showlegend=False,margin=dict(l=20,r=145,t=55,b=20),paper_bgcolor="#F8FAFD",plot_bgcolor="#F8FAFD",xaxis=dict(visible=False),yaxis=dict(title=None,showgrid=False,tickmode="array",tickvals=status_counts["Status"],ticktext=[f"<b>{v}</b>" for v in status_counts["Status"]],tickfont=dict(size=15,color="#102A43",family="Segoe UI"),automargin=True),bargap=.28)
    fig.update_traces(textfont=dict(size=14,color="#0B2F5B",family="Segoe UI"))
    st.plotly_chart(fig,use_container_width=True,config={"displayModeBar":False})
with epc_col:
    project_col = "Project" if "Project" in filtered.columns else None
    if project_col:
        epc_counts=(filtered[filtered[project_col].isin(["EPC1","EPC2"])].groupby(project_col)["Document No"].nunique().reindex(["EPC1","EPC2"],fill_value=0))
        total=int(epc_counts.sum())
        epc_fig=go.Figure(go.Pie(labels=["EPC1","⚓ EPC2"],values=epc_counts.values,hole=.60,sort=False,direction="clockwise",textinfo="label+value",textposition="inside",texttemplate="<b>%{label}</b><br><b>%{value:,}</b>",insidetextorientation="horizontal",textfont=dict(size=19,color="#FFFFFF",family="Segoe UI"),marker=dict(colors=["#155C8A","#5BB6E6"],line=dict(color="#F8FAFD",width=5)),hovertemplate="<b>%{label}</b><br>Documents: %{value:,}<extra></extra>"))
        epc_fig.add_annotation(text=f"<b>{total:,}</b><br><span style='font-size:11px'>TOTAL</span>".replace(',', '.'),x=.5,y=.5,showarrow=False,font=dict(size=24,color="#12385B",family="Arial"))
        epc_fig.update_layout(title=dict(text="PROJECT",x=.5,xanchor="center",font=dict(size=20,color="#12385B")),height=390,showlegend=False,margin=dict(l=10,r=10,t=55,b=20),paper_bgcolor="#F8FAFD")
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
st.markdown("""
<style>
[data-testid="stDataFrame"] {border:1px solid #C8D8E6 !important; border-radius:10px !important; overflow:hidden;}
[data-testid="stDataFrame"] div[role="columnheader"] {background:#12385B !important; color:#FFFFFF !important; font-weight:700 !important;}
</style>
""", unsafe_allow_html=True)
st.dataframe(
    detail,
    use_container_width=True,
    height=520,
    hide_index=True,
    column_config={
        "Status": st.column_config.TextColumn("STATUS"),
        "Project": st.column_config.TextColumn("PROJECT"),
        "Document No": st.column_config.TextColumn("DOCUMENT NO"),
        "Revision": st.column_config.TextColumn("REV"),
        "Originator": st.column_config.TextColumn("ORIGINATOR"),
    },
)

@st.cache_data(show_spinner=False)
def make_excel(frame):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        frame.to_excel(writer, sheet_name="Filtered Vendor Log", index=False)
        ws = writer.book["Filtered Vendor Log"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = cell.font.copy(bold=True, color="FFFFFF")
            cell.fill = cell.fill.copy(fill_type="solid", fgColor="0B2F5B")
        for column_cells in ws.columns:
            max_len = min(max(len(str(cell.value or "")) for cell in column_cells) + 2, 45)
            ws.column_dimensions[column_cells[0].column_letter].width = max(11, max_len)
    return output.getvalue()

st.download_button(
    "Download filtered table as Excel",
    data=make_excel(detail),
    file_name="Vendor_Log_Filtered.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
)

st.markdown(
    "<div style='color:#64748B;font-size:11px;text-align:right;margin-top:8px'>"
    "Vendor Log Detail · Unique document anahtarı: Document No</div>",
    unsafe_allow_html=True,
)
