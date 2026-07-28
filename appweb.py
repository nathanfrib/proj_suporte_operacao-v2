import streamlit as st

st.set_page_config(layout="wide")

pg = st.navigation([
    st.Page(page=".app/1_⚡_analise_disp_energia_wtg.py", title="Rotina - Disponibilidade em Energia"),
    st.Page(page=".app/2_⏱️_analise_disp_tempo_wtg.py", title="Rotina - Disponibilidade no Tempo (WTG)"),
    st.Page(page=".app/3_🖥️_analise_sgteleasst.py", title="Rotina - SGTELEASST"),
    #st.Page(page=".app/4_📊_analise_sager_v2.py", title="Rotina - SAGER"),
    #st.Page(page=".app/5_📊_analise_sager_v3.py", title="Rotina - SAGER"),
    st.Page(page=".app/5_📊_analise_sager_v4.py", title="Rotina - SAGER"),
    st.Page(page=".app/6_📊_conferencia_eventos_cog.py", title="Rotina - Análise de Eventos"),])

pg.run()

