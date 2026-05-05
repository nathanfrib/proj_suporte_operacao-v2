import pandas as pd
import numpy as np
import zipfile
import streamlit as st
from streamlit_echarts import st_echarts, JsCode
import io
import time
import gc

from theme import COLORS, apply_custom_styles

# Configuração da Página
st.set_page_config(page_title="Rotina - Disponibilidade em Energia", page_icon="⚡", layout="wide")
apply_custom_styles()

# ==========================================
# FUNÇÕES DE PROCESSAMENTO (OTIMIZADAS)
# ==========================================

def carregar_base_inicial(uploaded_file, log_container):
    """
    Lê a Base e faz a primeira redução dos dados.
    """
    log_container.write("📂 Abrindo arquivo ZIP...")
    with zipfile.ZipFile(uploaded_file, "r") as zip_ref:
        file_names = zip_ref.namelist()
        csv_files = [f for f in file_names if f.endswith(".csv")]
        parquet_files = [f for f in file_names if f.endswith(".parquet")]

        if not csv_files:
        # Arquivo Parquet
            print(f"📄 Lendo PARQUET: {parquet_files[0]}...")
            with zip_ref.open(parquet_files[0]) as parquet_file:
                df = pd.read_parquet(parquet_file)
        else: 
        # Arquivo CSV
            print(f"📄 Lendo CSV: {csv_files[0]}...")
            with zip_ref.open(csv_files[0]) as csv_file:
                # Tenta usar engine pyarrow (muito mais rápido), se falhar usa padrão
                try:
                    df = pd.read_csv(csv_file, engine="pyarrow")
                except:
                    df = pd.read_csv(csv_file)

    df.reset_index(inplace=True)

    log_container.write(f"🧹 Limpando dados e removendo 'Info Unavailable'...")
    # 1. Filtro Inicial
    df = df[df["op_status"] != "Info Unavailable"].copy()

    # 2. Conversões Vetorizadas
    log_container.write("🧮 Calculando indicador para cada agregação...")
    df["rectime"] = pd.to_datetime(df["rectime"])
    
    # Divisão direta (vetorizada)
    cols_pw = ["actual_pw", "potential_pw", "lost_pw"]
    df[cols_pw] = df[cols_pw].astype(float) / 6_000_000

    # 3. Definição de Hierarquias
    df["mes"] = df["rectime"].dt.month
    df["trimestre"] = "T" + ((df["mes"] - 1) // 3 + 1).astype(str)
    
    df["complex2"] = np.where(df["complex"].isin(["Morgado", "Papagaios"]), "Papagaios/Morgado", df["complex"])
    df["regional"] = np.where(df["complex"].isin(["Água Doce", "Bom Jardim"]), "SC", "CE")

    # 4. Pré-cálculo de Perdas (Colunas auxiliares para somar depois)
    df["loss_ppc_full"] = np.where(df["op_status"] == "PPC Full Curtailment", df["lost_pw"], 0.0)
    df["loss_ppc_partial"] = np.where(df["op_status"] == "PPC Partial Curtailment", df["lost_pw"], 0.0)
    df["loss_ppc_total"] = np.where(df["op_status"].isin(["PPC Partial Curtailment", "PPC Full Curtailment"]), df["lost_pw"], 0.0)

    mes_ref = df["rectime"].dt.month.max()
    ano_ref = df["rectime"].dt.year.max()

    log_container.write("📉 Agrupando dados...")
    # 5. AGREGAÇÃO BASE (Reduz milhões de linhas para milhares)
    cols_group = ["mes", "trimestre", "regional", "complex", "complex2", "plant"]
    cols_sum = ["actual_pw", "potential_pw", "lost_pw", "loss_ppc_full", "loss_ppc_partial", "loss_ppc_total"]
    
    df_base = df.groupby(cols_group)[cols_sum].sum().reset_index()
    
    # === OTIMIZAÇÃO CRÍTICA DE MEMÓRIA ===
    del df  # Deleta o dataframe gigante da memória
    gc.collect()  # Força o Python a limpar a memória RAM agora
    # =====================================

    log_container.write(f"✅ Base carregada! Reduzida para {len(df_base)} linhas.")
    
    return df_base, mes_ref, ano_ref


def calcular_metricas(df_grouped, group_cols, time_col=None, accumulated=False):
    """Calcula Disponibilidade e Perdas dado um agrupamento"""
    
    cols_sum = ["actual_pw", "potential_pw", "lost_pw", "loss_ppc_full", "loss_ppc_partial", "loss_ppc_total"]

    # Se for acumulado, ordena e soma acumulado
    if accumulated and time_col:
        # Ordena para garantir que o acumulado siga a linha do tempo
        df_grouped = df_grouped.sort_values([time_col] + group_cols)
        
        # Primeiro passo: Agrupa por (Grupo + Tempo) e soma
        df_temp = df_grouped.groupby(group_cols + [time_col])[cols_sum].sum()
        
        # Segundo passo: Acumula (Cumsum)
        if not group_cols:
            # Caso Portifólio (lista vazia), acumula direto na série temporal
            df_sum = df_temp.cumsum().reset_index()
        else:
            # Caso Normal (Regionais/Parques): Agrupa pela entidade (level) e acumula no tempo
            df_sum = df_temp.groupby(level=group_cols).cumsum().reset_index()
            
    else:
        # Soma simples (Mensal ou Trimestral)
        cols_final_group = [time_col] + group_cols if time_col else group_cols
        df_sum = df_grouped.groupby(cols_final_group)[cols_sum].sum().reset_index()

    # KPI Calculation
    df_sum["Produção Total"] = df_sum["actual_pw"]
    df_sum["Produção Potencial"] = df_sum["potential_pw"]
    df_sum["Perdas Total"] = df_sum["lost_pw"]
    
    # Tratamento de divisão por zero
    df_sum["Disponibilidade"] = np.where(df_sum["potential_pw"] > 0, 
                                         1 - (df_sum["lost_pw"] / df_sum["potential_pw"]), 
                                         1.0)
    df_sum["Disponibilidade"] = df_sum["Disponibilidade"].round(4)
    
    indisponibilidade_ppc = np.where(df_sum["potential_pw"] > 0,
                                     df_sum["loss_ppc_total"] / df_sum["potential_pw"],
                                     0.0)
                                     
    df_sum["Disponibilidade Gerenciável"] = (df_sum["Disponibilidade"] + indisponibilidade_ppc).round(4)

    # Renomear e Limpar
    rename_map = {
        "loss_ppc_full": "Perdas Total PPC Full Curtailment",
        "loss_ppc_partial": "Perdas Total PPC Partial Curtailment",
        "loss_ppc_total": "Perdas Total PPC Full + Partial Curtailment"
    }
    df_sum.rename(columns=rename_map, inplace=True)
    df_sum.drop(columns=["actual_pw", "potential_pw", "lost_pw"], inplace=True)
    
    # --- CORREÇÃO: REMOVIDO O BLOCO DE SET_INDEX QUE CAUSAVA O ERRO ---
    # O dataframe deve permanecer "plano" (flat) para que a ordenação abaixo funcione
    
    # Ordenar linhas
    colunas_ordenacao = []
    
    # Se tiver coluna de tempo (mes/trimestre), adiciona ela primeiro na prioridade
    if time_col:
        colunas_ordenacao.append(time_col)
    
    # Adiciona as colunas de grupo (Regional, Complexo, etc) se existirem
    if group_cols:
        colunas_ordenacao.extend(group_cols)
    
    # Aplica a ordenação
    if colunas_ordenacao:
        df_sum = df_sum.sort_values(by=colunas_ordenacao)
    
    return df_sum

def processar_todas_visoes(df_base, log_container):
    """Gera todos os 12 DataFrames"""
    resultados = {}
    
    visoes = {
        "Portifólio": [],
        "Regionais": ["regional"],
        "Complexos": ["complex"], 
        "Parques": ["plant"]
    }

    # 1. Mensal
    log_container.write("📅 Calculando visões Mensais...")
    for nome, cols in visoes.items():
        resultados[f"{nome}_Mensal"] = calcular_metricas(df_base, cols, time_col="mes", accumulated=False)
        
        # Lógica especial para Papagaios/Morgado nos Complexos
        if nome == "Complexos":
            df_ppg = calcular_metricas(df_base[df_base["complex2"]=="Papagaios/Morgado"], ["complex2"], time_col="mes", accumulated=False)
            df_ppg.rename(columns={"complex2": "complex"}, inplace=True)
            resultados[f"{nome}_Mensal"] = pd.concat([resultados[f"{nome}_Mensal"], df_ppg], ignore_index=True)

    # 2. Trimestral
    log_container.write("📊 Calculando visões Trimestrais...")
    for nome, cols in visoes.items():
        resultados[f"{nome}_Trim"] = calcular_metricas(df_base, cols, time_col="trimestre", accumulated=False)
        
        if nome == "Complexos":
            df_ppg = calcular_metricas(df_base[df_base["complex2"]=="Papagaios/Morgado"], ["complex2"], time_col="trimestre", accumulated=False)
            df_ppg.rename(columns={"complex2": "complex"}, inplace=True)
            resultados[f"{nome}_Trim"] = pd.concat([resultados[f"{nome}_Trim"], df_ppg], ignore_index=True)

    # 3. Acumulado
    log_container.write("📈 Calculando visões Acumuladas...")
    for nome, cols in visoes.items():
        resultados[f"{nome}_Acum"] = calcular_metricas(df_base, cols, time_col="mes", accumulated=True)
        
        if nome == "Complexos":
            df_ppg = calcular_metricas(df_base[df_base["complex2"]=="Papagaios/Morgado"], ["complex2"], time_col="mes", accumulated=True)
            df_ppg.rename(columns={"complex2": "complex"}, inplace=True)
            resultados[f"{nome}_Acum"] = pd.concat([resultados[f"{nome}_Acum"], df_ppg], ignore_index=True)

    return resultados

# ==========================================
# FUNÇÃO DE VISUALIZAÇÃO
# ==========================================
def exibir_grafico(df_input, titulo="", time_col="mes"):
    if df_input is None or df_input.empty: return
    
    df = df_input.copy()
    
    col_periodo = "periodo"
    if time_col == "mes":
        meses_ordem = {1: "jan", 2: "fev", 3: "mar", 4: "abr", 5: "mai", 6: "jun", 7: "jul", 8: "ago", 9: "set", 10: "out", 11: "nov", 12: "dez"}
        df[col_periodo] = df["mes"].map(meses_ordem)
        df[col_periodo] = pd.Categorical(df[col_periodo], categories=list(meses_ordem.values()), ordered=True)
    else:
        df[col_periodo] = df["trimestre"].astype(str)
    
    df = df.sort_values(col_periodo)
    
    eixo_x = df[col_periodo].tolist()
    disp = df["Disponibilidade"].tolist()
    disp_ger = df["Disponibilidade Gerenciável"].tolist()
    
    options = {
        "title": {
            "text": titulo,
            "left": "left",
            "textStyle": {"fontSize": 18, "fontWeight": "normal", "color": "#333"}
        },
        "tooltip": {
            "trigger": "axis",
            "axisPointer": {"type": "shadow"},
            "formatter": JsCode(
                """
                function(params) {
                    var result = params[0].name + '<br/>';
                    params.forEach(function(item) {
                        var val = (item.value * 100).toFixed(2) + '%';
                        result += item.marker + ' ' + item.seriesName + ': <b>' + val + '</b><br/>';
                    });
                    return result;
                }
                """
            )
        },
        "legend": {
            "data": ["Disponibilidade", "Disponibilidade Gerenciável"],
            "bottom": 0
        },
        "grid": {
            "left": "3%",
            "right": "4%",
            "bottom": "15%",
            "containLabel": True
        },
        "xAxis": {
            "type": "category",
            "data": eixo_x,
            "axisTick": {"alignWithLabel": True}
        },
        "yAxis": {
            "type": "value",
            "axisLabel": {
                "formatter": JsCode("function(value) { return (value * 100).toFixed(0) + '%'; }")
            },
            "min": 0.8,
            "max": 1.05
        },
        "series": [
            {
                "name": "Disponibilidade",
                "type": "bar",
                "itemStyle": {"color": COLORS[2]},
                "label": {
                    "show": True,
                    "position": "top",
                    "formatter": JsCode("function(params) { return (params.value * 100).toFixed(1) + '%'; }")
                },
                "data": disp
            },
            {
                "name": "Disponibilidade Gerenciável",
                "type": "bar",
                "itemStyle": {"color": COLORS[0]},
                "label": {
                    "show": True,
                    "position": "top",
                    "formatter": JsCode("function(params) { return (params.value * 100).toFixed(1) + '%'; }")
                },
                "data": disp_ger
            }
        ]
    }
    
    with st.container():
        st_echarts(options=options, height="450px", key=f"chart_{titulo}")

# ==========================================
# SIDEBAR (MANTIDA ORIGINAL)
# ==========================================
uploaded_file = st.sidebar.file_uploader("Faça o upload do arquivo *lost_power.zip*", type=["zip"])
st.sidebar.markdown("## Sobre") 
st.sidebar.markdown("Esta aplicação permite apoiar a conferência dos dados de **Disponibilidade Baseada em Energia**.")
st.title("Rotina - Disponibilidade em Energia")
st.write("**Obs**: A **Disponibilidade Gerenciável** não considera momentos de *Curtailment* por Solicitações do ONS ou Controle do MUST, enquanto a **Disponibilidade** os considera.")

# ==========================================
# LÓGICA PRINCIPAL COM LOGS VISUAIS
# ==========================================

if uploaded_file is not None:
    # Identificador único do arquivo para evitar reprocessamento
    file_id = f"{uploaded_file.name}_{uploaded_file.size}"
    
    # Se o ID mudou, reseta e processa de novo
    if "file_id" not in st.session_state or st.session_state.file_id != file_id:
        st.session_state.clear()
        st.session_state.file_id = file_id
        
        # --- AQUI ESTÁ O STATUS LOG ---
        with st.status("🚀 Iniciando processamento...", expanded=True) as status:
            start_time = time.time()
            
            # 1. Carga
            df_base, m_ref, a_ref = carregar_base_inicial(uploaded_file, status)
            
            if df_base is not None:
                # 2. Processamento das Visões
                resultados = processar_todas_visoes(df_base, status)
                
                # 3. Gerando Excel
                status.write("💾 Gerando arquivo Excel consolidado...")
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    for nome_sheet, df_sheet in resultados.items():
                        # Limita nome da aba a 31 chars (limite do Excel)
                        safe_name = nome_sheet[:31]
                        df_sheet.to_excel(writer, sheet_name=safe_name, index=False)
                output.seek(0)
                
                # Salva no estado
                st.session_state.resultados = resultados
                st.session_state.mes_referencia = m_ref
                st.session_state.ano_referencia = a_ref
                st.session_state.excel_data = output.getvalue()
                
                end_time = time.time()
                status.write(f"⏱️ Tempo total: {end_time - start_time:.2f} segundos")
                status.update(label="Processamento Concluído com Sucesso!", state="complete", expanded=False)
            else:
                status.update(label="Erro: Nenhum CSV encontrado.", state="error")

    # ==========================================
    # EXIBIÇÃO DOS RESULTADOS (DASHBOARD)
    # ==========================================
    if "resultados" in st.session_state:
        st.sidebar.success("Dados carregados com sucesso!")
        
        res = st.session_state.resultados
        
        agregacao = st.selectbox("Selecione a agregação", 
                                 options=("Portifólio", "Regionais", "Complexos", "Parques"),
                                 label_visibility="collapsed")

        if agregacao == "Portifólio":
            exibir_grafico(res["Portifólio_Acum"], titulo="Acumulado", time_col="mes")
            exibir_grafico(res["Portifólio_Mensal"], titulo="Mensal", time_col="mes")
            exibir_grafico(res["Portifólio_Trim"], titulo="Trimestral", time_col="trimestre")
            
        elif agregacao == "Regionais":
            df_r = res["Regionais_Acum"]
            regional = st.selectbox("Selecione a Regional", options=(df_r["regional"].unique()), label_visibility="collapsed")
            
            exibir_grafico(res["Regionais_Acum"][res["Regionais_Acum"]["regional"] == regional], "Acumulado", "mes")
            exibir_grafico(res["Regionais_Mensal"][res["Regionais_Mensal"]["regional"] == regional], "Mensal", "mes")
            exibir_grafico(res["Regionais_Trim"][res["Regionais_Trim"]["regional"] == regional], "Trimestral", "trimestre")
            
        elif agregacao == "Complexos":
            df_c = res["Complexos_Acum"]
            complexo = st.selectbox("Selecione o Complexo", options=(df_c["complex"].unique()), label_visibility="collapsed")
            
            exibir_grafico(res["Complexos_Acum"][res["Complexos_Acum"]["complex"] == complexo], "Acumulado", "mes")
            exibir_grafico(res["Complexos_Mensal"][res["Complexos_Mensal"]["complex"] == complexo], "Mensal", "mes")
            exibir_grafico(res["Complexos_Trim"][res["Complexos_Trim"]["complex"] == complexo], "Trimestral", "trimestre")
            
        elif agregacao == "Parques":
            df_p = res["Parques_Acum"]
            parque = st.selectbox("Selecione o Parque", options=(df_p["plant"].unique()), label_visibility="collapsed")
            
            exibir_grafico(res["Parques_Acum"][res["Parques_Acum"]["plant"] == parque], "Acumulado", "mes")
            exibir_grafico(res["Parques_Mensal"][res["Parques_Mensal"]["plant"] == parque], "Mensal", "mes")
            exibir_grafico(res["Parques_Trim"][res["Parques_Trim"]["plant"] == parque], "Trimestral", "trimestre")

        # Botão de Download
        st.download_button(
            label="📥 Baixar Disponibilidade Consolidada", 
            data=st.session_state.excel_data, 
            file_name=f"Disp_Consolidada_Energia_{st.session_state.mes_referencia:02}_{st.session_state.ano_referencia}.xlsx", 
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

else:
    st.info("Por favor, faça o upload do arquivo solicitado na barra lateral para iniciar.")