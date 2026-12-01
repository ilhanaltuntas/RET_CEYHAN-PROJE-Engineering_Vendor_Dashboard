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
navigation.run()

# Kaynak dashboard'lardaki eski CSS, Streamlit yan menusunu gizleyebiliyor.
# Bu son CSS yalnizca ortak navigasyonu ve yeniden acma okunu gorunur tutar;
# dashboard icerigi, filtreleri, grafikleri ve hesaplamalari degistirmez.
st.markdown(
    """
    <style>
    [data-testid="stSidebar"] {
        display: block !important;
        visibility: visible !important;
    }
    [data-testid="collapsedControl"],
    [data-testid="stSidebarCollapsedControl"] {
        display: flex !important;
        visibility: visible !important;
        opacity: 1 !important;
        pointer-events: auto !important;
    }
    [data-testid="stHeader"] {
        visibility: visible !important;
        height: auto !important;
        background: transparent !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)
