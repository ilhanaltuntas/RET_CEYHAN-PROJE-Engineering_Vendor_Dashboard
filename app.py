"""RET Engineering ve Vendor dashboard'lari icin ortak navigasyon giris noktasi.

Dashboard kaynak dosyalari degistirilmeden calistirilir. Bu dosya yalnizca
Streamlit sol menusuyle iki dashboard arasinda gecis saglar.
"""

import streamlit as st

pages = [
    st.Page(
        "RET_Engineering_Dashboard.py",
        title="RET Engineering Dashboard",
        icon="📐",
        default=True,
    ),
    st.Page(
        "Vendor_Dashboard.py",
        title="Vendor Dashboard",
        icon="📦",
    ),
]

navigation = st.navigation(pages, position="sidebar", expanded=True)

# Keep each dashboard's Streamlit widget filters when navigating between pages.
# The backup is stored under a non-widget session-state key so Streamlit does
# not remove it when widgets from an inactive page disappear.
_FILTER_KEYS = (
    "f_project", "f_unit", "f_status", "f_speciality",
    "f_originator", "search_document",
)
_PAGE_FILTER_BACKUP = "_dashboard_page_filter_backup"
page_id = navigation.title
backups = st.session_state.setdefault(_PAGE_FILTER_BACKUP, {})
for widget_key, saved_value in backups.get(page_id, {}).items():
    if widget_key not in st.session_state:
        st.session_state[widget_key] = saved_value

# Kaynak dashboard'lardaki eski CSS, Streamlit yan menusunu gizleyebiliyor.
# Bu son CSS yalnizca ortak navigasyonu ve yeniden acma okunu gorunur tutar;
# dashboard icerigi, filtreleri, grafikleri ve hesaplamalari degistirmez.
st.markdown(
    """
    <style>
    section[data-testid="stSidebar"], [data-testid="stSidebar"] {
        display: block !important;
        visibility: visible !important;
        opacity: 1 !important;
    }
    [data-testid="stSidebarCollapseButton"],
    [data-testid="collapsedControl"],
    [data-testid="stSidebarCollapsedControl"] {
        display: flex !important;
        visibility: visible !important;
        opacity: 1 !important;
        pointer-events: auto !important;
    }
    [data-testid="stSidebarNav"] {display:block !important; visibility:visible !important;}
    [data-testid="stHeader"] {
        visibility: visible !important;
        height: auto !important;
        background: transparent !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

navigation.run()

# Save after the page widgets have rendered, before the inactive-page widgets
# are cleaned up at the end of the Streamlit run.
backups[page_id] = {
    key: st.session_state[key]
    for key in _FILTER_KEYS if key in st.session_state
}


