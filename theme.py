import streamlit as st

# Paleta de Cores da Organização
COLORS = [
    "#2596be", # Azul principal
    "#00d28d", # Verde água
    "#74add5", # Azul claro
    "#16989f", # Teal
    "#4468bf", # Azul escuro
    "#09ba94"  # Verde esmeralda
]

def apply_custom_styles():
    """
    Injeta CSS customizado para padronizar o visual da aplicação.
    Oculta elementos não desejados e formata métricas e contêineres.
    """
    st.markdown("""
    <style>
    /* Esconde elementos padrão do Streamlit como botões de deploy e menu superior direito */
    .st-emotion-cache-1i55tjj.e1obcldf18 {
        visibility: hidden;
    }   
    .st-emotion-cache-2qqdmp.e1obcldf17 {
        visibility: hidden;
    }

    /* Estilo para os cartões de métricas */
    [data-testid="stMetric"] {
        border: 1px solid #e0e0e0;
        border-radius: 8px;
        padding: 15px;
        margin-bottom: 15px;
        box-shadow: 2px 2px 8px rgba(0,0,0,0.05);
        background-color: #ffffff;
    }

    /* Estilo para o valor da métrica (números) */
    [data-testid="stMetricValue"] {
        font-size: 1.5em !important;
        font-weight: bold;
        color: #262730;
    }

    /* Garante que o texto delta não seja afetado negativamente */
    [data-testid="stMetricDelta"] {
        font-size: 1em !important;
    }
    
    /* Melhoria no scroll e visuais de tabelas */
    .stDataFrame {
        border-radius: 8px;
        overflow: hidden;
        border: 1px solid #e0e0e0;
    }
    </style>
    """, unsafe_allow_html=True)
