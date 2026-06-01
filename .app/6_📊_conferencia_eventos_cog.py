import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime
from streamlit_echarts import st_echarts

# 1. Imports do seu ecossistema existente
from theme import apply_custom_styles, COLORS
from transform_eventos import get_data, process_data, filter_for_kpi, build_operator_table

# 2. Configurações da página para alinhar com o ecossistema multipáginas
st.set_page_config(
    page_title="COG - Conferência de Eventos",
    page_icon="📊",
    layout="wide"
)

# Injeta a folha de estilos padrão (oculta menus, formata st.metric e stDataFrame)
apply_custom_styles()

# ── CARREGAMENTO INTELIGENTE DOS DADOS ────────────────────────────────────────
def _gerar_mock(n=400) -> pd.DataFrame:
    rng = np.random.default_rng(42)
    ops = ['CARLOS MENDES','FERNANDA LIMA','JORGE SANTOS','ALINE COSTA',
           'ROBERTO NEVES','PATRICIA ALVES','DIEGO RAMOS','SUZANA TORRES',
           'MARCOS VIEIRA','BEATRIZ CUNHA']
    locais = ['WTG-001','WTG-003','WTG-007','WTG-012','BOP-A1','BOP-B2','BOP-C3']
    tipos  = [
        'GERAÇÃO > OCORRÊNCIA > WTG > COM DESLIGAMENTO',
        'GERAÇÃO > OCORRÊNCIA > WTG > SEM DESLIGAMENTO',
        'GERAÇÃO > OCORRÊNCIA > BOP > COM DESLIGAMENTO',
        'GERAÇÃO > OCORRÊNCIA > BOP > SEM DESLIGAMENTO',
        'GERAÇÃO > INTERVENÇÃO > WTG > COM DESLIGAMENTO',
        'GERAÇÃO > INTERVENÇÃO > SISTÊMICA (BOP) > COM DESLIGAMENTO',
    ]
    complexos = ['Quixaba','Morgado','Papagaios','Água Doce','Bom Jardim', 'ENERGIMP']
    erros_div = [
        'Ativo/Tipo divergente',
        'Causa não preenchida',
        'Atendimento não informado',
        'Duração negativa do atendimento',
        'Ativo/Tipo divergente e causa não preenchida',
        'Atendimento não informado e causa não preenchida',
    ]
    turnos = ['Turno A', 'Turno B', 'Turno C']

    base = pd.Timestamp("2025-01-01")
    dts  = [base + pd.Timedelta(days=int(d)) for d in rng.integers(0,365,n)]

    tipo_erros = []
    for _ in range(n):
        r = rng.random()
        if r < 0.25:   tipo_erros.append(rng.choice(erros_div))
        elif r < 0.30: tipo_erros.append('Evento p/ Atenção')
        else:          tipo_erros.append('Sem Erro')

    local_arr    = rng.choice(locais, n)
    criador_arr  = rng.choice(ops, n)
    fechador_arr = rng.choice(ops, n)

    df = pd.DataFrame({
        'cod_evento':        list(range(8000, 8000+n)),
        'desc_localizacao':  local_arr,
        'text_evento_tipo':  rng.choice(tipos, n),
        'Tipo_Ocorr_Interv': ['Ocorrência' if 'OCORRÊNCIA' in t else 'Intervenção'
                               for t in rng.choice(tipos, n)],
        'subtipo':           ['WTG' if 'WTG' in l else 'BOP' for l in local_arr],
        'Complexo':          rng.choice(complexos, n),
        'Criador':           criador_arr,
        'Fechador':          fechador_arr,
        'Turno Criação':     rng.choice(turnos, n),
        'Turno Fechamento':  rng.choice(turnos, n),
        'Tipo_Erro':         tipo_erros,
        'data_inicio':       dts,
        'Duracao_horas':     rng.uniform(0.5, 48, n).round(2),
        'desc_causa':        [None if rng.random()<0.3 else 'Causa X' for _ in range(n)],
        'desc_causa_pai':    [None if rng.random()<0.3 else 'Causa Pai Y' for _ in range(n)],
        'Ano_Mes':           [d.strftime('%b/%Y').lower() for d in dts],
        'mes_str':           [d.strftime('%Y-%m') for d in dts],
        'cod_instalacao':    rng.choice(['Inst 01','Inst 02','Inst 03'], n),
        'DesligamentoAutDivergeEquip_2': [False]*n,
        'EquipamentoDivergeTipoWTGBOP_1': [False]*n,
        'Inspecao_Atendimento_nao_informado': [False]*n,
        'Causa_Nao_Preenchida': [False]*n,
        'Duracao_negativa_atendimento': [False]*n,
    })
    
    # Simulate mutually exclusive for mock
    for idx, r in df.iterrows():
        if r['Tipo_Erro'] == 'Sem Erro' or r['Tipo_Erro'] == 'Evento p/ Atenção': continue
        rnd = rng.random()
        if rnd < 0.25: df.at[idx, 'EquipamentoDivergeTipoWTGBOP_1'] = True
        elif rnd < 0.5: df.at[idx, 'Inspecao_Atendimento_nao_informado'] = True
        elif rnd < 0.75: df.at[idx, 'Causa_Nao_Preenchida'] = True
        else: df.at[idx, 'Duracao_negativa_atendimento'] = True

    df['Divergente'] = ~df['Tipo_Erro'].isin(['Sem Erro','Evento p/ Atenção'])
    return df

@st.cache_data(ttl=3600)  # Mantém em cache por 1 hora para performance
def carregar_e_processar_dados():
    try:
        # Tenta extrair diretamente do banco EQM_BI_ENERGIMP
        df_evt, df_carac, df_ativo, df_hist = get_data()
        df = process_data(df_evt, df_carac, df_ativo, df_hist)
        status_carga = "Banco de Dados Real"
    except Exception as e:
        # Fallback idêntico à sua API: se o banco falhar, gera os dados de simulação
        st.sidebar.warning("⚠️ Conexão com banco indisponível. Utilizando carga simulada.")
        #from api import _gerar_mock
        df = _gerar_mock()
        status_carga = "Dados Simulados (Contingência)"
    
    # Aplica o filtro de exclusão padrão de KPIs
    df_kpi = filter_for_kpi(df)
    return df_kpi, status_carga

df_completo, origem_dados = carregar_e_processar_dados()

# ── CONFIGURAÇÃO DOS FILTROS DA SIDEBAR ───────────────────────────────────────
st.sidebar.header("Filtros Globais")

# Filtro 1: Período por Data de Início
df_completo['data_inicio'] = pd.to_datetime(df_completo['data_inicio'])
min_date = df_completo['data_inicio'].min().date() if not df_completo.empty else datetime.today().date()
max_date = df_completo['data_inicio'].max().date() if not df_completo.empty else datetime.today().date()

data_sel = st.sidebar.date_input(
    "Período de Análise",
    value=[min_date, max_date],
    min_value=min_date,
    max_value=max_date
)

# Filtro 2: Complexos Eólicos (Removendo 'ENERGIMP' conforme regra da sua API)
complexos_disponiveis = sorted([c for c in df_completo['Complexo'].dropna().unique() if str(c).upper() != 'ENERGIMP'])
complexos_sel = st.sidebar.multiselect("Complexo", options=complexos_disponiveis, default=complexos_disponiveis)

# Filtro 3: Operador (Unificação de Criador e Fechador conforme regra de negócio)
todos_operadores = sorted(list(set(df_completo['Criador'].dropna().tolist() + df_completo['Fechador'].dropna().tolist()) - {'Desconhecido', ''}))
operador_sel = st.sidebar.selectbox("Operador Responsável", ["Todos os Operadores"] + todos_operadores)

# ── APLICAÇÃO DINÂMICA DOS FILTROS ───────────────────────────────────────────
df_filtrado = df_completo.copy()

# Aplica filtro de data se o range estiver preenchido corretamente
if len(data_sel) == 2:
    df_filtrado = df_filtrado[
        (df_filtrado['data_inicio'].dt.date >= data_sel[0]) & 
        (df_filtrado['data_inicio'].dt.date <= data_sel[1])
    ]

# Aplica filtro de Complexo
if complexos_sel:
    df_filtrado = df_filtrado[df_filtrado['Complexo'].isin(complexos_sel)]

# Aplica filtro de Operador (Regra 'OU' mapeada fielmente da sua API)
if operador_sel != "Todos os Operadores":
    df_filtrado = df_filtrado[(df_filtrado['Criador'] == operador_sel) | (df_filtrado['Fechador'] == operador_sel)]


# ── CORPO PRINCIPAL DO DASHBOARD ──────────────────────────────────────────────
st.title("📊 Conferência de Eventos — COG")
st.caption(f"Status da Origem: **{origem_dados}** | Atualizado dinamicamente via Streamlit.")

# Cálculo exato das métricas com base no Tipo_Erro (Fiel à sua API)
# CÓDIGO NOVO (Blindado):
if 'is_open' in df_filtrado.columns:
    df_fechados = df_filtrado[~df_filtrado['is_open'].fillna(False)]
else:
    # Se a coluna não existir por erro de carga, assume que se tem 'data_fim' preenchida, o evento está fechado
    df_fechados = df_filtrado[df_filtrado['data_fim'].notna()] if 'data_fim' in df_filtrado.columns else df_filtrado
    
total_fechados = len(df_fechados)

qtd_divergentes = int((~df_fechados['Tipo_Erro'].isin(['Sem Erro', 'Evento p/ Atenção'])).sum())
qtd_atencao = int((df_filtrado['Tipo_Erro'] == 'Evento p/ Atenção').sum())
qtd_corretos = total_fechados - qtd_divergentes - int((df_fechados['Tipo_Erro'] == 'Evento p/ Atenção').sum())
pct_erro = round((qtd_divergentes / total_fechados) * 100, 1) if total_fechados > 0 else 0

# Grid de Métricas (Herdando o estilo CSS do seu theme.py)
m1, m2, m3, m4 = st.columns(4)
with m1:
    st.metric("Total Fechados (KPI)", f"{total_fechados} evts")
with m2:
    st.metric("Eventos Divergentes", f"{qtd_divergentes} evts", f"{pct_erro}% do total", delta_color="inverse")
with m3:
    st.metric("Eventos para Atenção", f"{qtd_atencao} ocorr.")
with m4:
    st.metric("Eventos 100% Corretos", f"{qtd_corretos} evts")

# Separador visual
st.markdown("---")

# Definição das Abas de Trabalho
aba_geral, aba_operador = st.tabs(["🌎 Visão Consolidada do Centro", "👤 Detalhamento por Operador"])

with aba_geral:
    c_graf1, c_graf2 = st.columns([1, 1])
    
    with c_graf1:
        st.markdown("##### Distribuição por Complexo Regional")
        # Agrupamento idêntico ao endpoint /api/complexo
        df_comp_chart = df_fechados[~df_fechados['Tipo_Erro'].isin(['Sem Erro', 'Evento p/ Atenção'])]
        cnt_comp = df_comp_chart.groupby('Complexo').size().reset_index(name='qtd')
        
        options_complexo = {
            "tooltip": {"trigger": "item", "formatter": "{b}: {c} ({d}%)"},
            "color": COLORS,
            "series": [{
                "name": "Complexos",
                "type": "pie",
                "radius": ["30%", "65%"],
                "itemStyle": {"borderRadius": 6, "borderColor": "#fff", "borderWidth": 2},
                "data": [{"value": int(row['qtd']), "name": str(row['Complexo'])} for _, row in cnt_comp.iterrows()]
            }]
        }
        st_echarts(options=options_complexo, height="320px")

    with c_graf2:
        st.markdown("##### Erros por Turno de Criação")
        # Ordenação rígida baseada no endpoint /api/turno
        ordem_turnos = ['Turno A', 'Turno B', 'Turno C']
        cnt_turno = df_fechados[~df_fechados['Tipo_Erro'].isin(['Sem Erro', 'Evento p/ Atenção'])].groupby('Turno Criação').size().reindex(ordem_turnos, fill_value=0)
        
        options_turno = {
            "tooltip": {"trigger": "axis", "axisPointer": {"type": "shadow"}},
            "xAxis": {"type": "category", "data": ordem_turnos},
            "yAxis": {"type": "value"},
            "series": [{
                "data": cnt_turno.tolist(),
                "type": "bar",
                "color": COLORS[1], # Segundo tom do seu padrão técnico
                "itemStyle": {"borderRadius": [4, 4, 0, 0]}
            }]
        }
        st_echarts(options=options_turno, height="320px")

    # Tabela consolidada abaixo dos gráficos (Com estilização nativa tratada no tema)
# ── CÓDIGO CORRIGIDO E BLINDADO PARA A TABELA ──────────────────────────────
    st.markdown("##### 📋 Histórico Detalhado dos Eventos (Filtro Ativo)")
    
    # Identifica dinamicamente qual coluna de identificação existe no DataFrame ativo
    id_col = 'desc_num_evento' if 'desc_num_evento' in df_filtrado.columns else 'cod_evento'
    
    # Monta a lista de exibição adaptável
    cols_exibicao = [id_col, 'cod_instalacao', 'desc_localizacao', 'Tipo_Ocorr_Interv', 'Complexo', 'Criador', 'Turno Criação', 'Tipo_Erro', 'Duracao_horas']
    
    # Garante que só vai tentar exibir colunas que realmente existam no DataFrame para evitar qualquer KeyError
    cols_existentes = [c for c in cols_exibicao if c in df_filtrado.columns]
    
    # Renderiza a tabela com segurança
    st.dataframe(df_filtrado[cols_existentes].fillna(''), use_container_width=True, hide_index=True)
    
with aba_operador:
    st.markdown("##### Ranking de Inconformidades por Operador do COG")
    
    # Utilizando o Helper de Negócio exato do seu transform.py
    df_op_ranking = build_operator_table(df_filtrado)
    
    if not df_op_ranking.empty:
        # Gráfico de barras horizontal para o ranking de operadores
        options_ranking = {
            "tooltip": {"trigger": "axis", "axisPointer": {"type": "shadow"}},
            "grid": {"left": "3%", "right": "4%", "bottom": "3%", "containLabel": True},
            "xAxis": {"type": "value"},
            "yAxis": {"type": "category", "data": df_op_ranking['NomeOperador'].tolist()[::-1]}, # Inverte para o maior ficar no topo
            "series": [{
                "name": "Eventos Divergentes",
                "type": "bar",
                "data": df_op_ranking['Qtd_Eventos_Divergentes'].tolist()[::-1],
                "color": COLORS[0], # Cor principal azul do theme.py
                "itemStyle": {"borderRadius": [0, 4, 4, 0]}
            }]
        }
        st_echarts(options=options_ranking, height="400px")
        
        # Exibe a tabela auxiliar do ranking calculada pelo build_operator_table
        st.markdown("##### Resumo Numérico por Operador")
        st.dataframe(df_op_ranking, use_container_width=True, hide_index=True)
    else:
        st.info("Nenhuma divergência encontrada para os operadores selecionados neste período.")