import streamlit as st

st.set_page_config(
    page_title="Assistente de Laudos Vasculares",
    page_icon="🩺",
    layout="wide"
)

pg = st.navigation([
    st.Page("Inicio.py",                          title="Início",             icon="🏠"),
    st.Page("pages/01_Arterial_Carotidas.py",     title="Arterial Carótidas", icon="⚕️"),
    st.Page("pages/02_Venoso_MMII.py",            title="Venoso MMII",        icon="🌀"),
    st.Page("pages/03_Arterial_MMII.py",          title="Arterial MMII",      icon="🫀"),
    st.Page("pages/04_Arterias_Renais.py",        title="Artérias Renais",    icon="🫘"),
    st.Page("pages/05_Cavo_Iliaco.py",            title="Cavo-Ilíaco",        icon="🩸"),
    st.Page("pages/06_Aorta_Iliacas.py",          title="Aorta e Ilíacas",    icon="🫀"),
    st.Page("pages/07_Arterias_Temporais.py",     title="Artérias Temporais", icon="🩺"),
])
pg.run()
