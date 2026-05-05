import pandas as pd
import streamlit as st
from streamlit_echarts import st_echarts, JsCode
from theme import COLORS, apply_custom_styles

st.set_page_config(page_title="Rotina - SGTELEASST", page_icon="🖥️", layout="wide")
apply_custom_styles()

def carregar_base_scada(uploaded_file):
    """Função para carregar a base de dados do Scada"""
    
    df = pd.read_excel(uploaded_file, engine='openpyxl')

    df = df.loc[df['Mes'] > '2021-06-01']

    # Converte a coluna 'Mes' para datetime
    df['Mes'] = pd.to_datetime(df['Mes'], format='%m/%Y')

    # Encontra o mês mínimo e máximo (mes atual - 1)
    mes_min = df['Mes'].min()
    mes_max = (pd.to_datetime('today') - pd.DateOffset(months=1)).replace(day=1).strftime('%m/%Y')

    # Cria uma sequência de meses
    meses_sequencia = pd.date_range(start=mes_min, end=mes_max, freq='MS').strftime('%m/%Y')

    # Obtem regionais únicas da tabela original
    regionais_unicas = df['Regional'].unique()

    # Cria todas as combinações de meses e regionais
    combinacoes = pd.MultiIndex.from_product([meses_sequencia, regionais_unicas], names=["Mes", "Regional"])
    df_scada = pd.DataFrame(index=combinacoes).reset_index()

    # Converter 'Mes' da nova tabela para datetime
    df_scada['Mes'] = pd.to_datetime(df_scada['Mes'], format='%m/%Y')

    # Merge de df_scada com df (preenche valores ausentes de df como zero)
    df_scada = df_scada.merge(df, how='left', on=['Mes', 'Regional']).fillna(0)

    # Ajustar os tipos de dados
    df_scada['TempoFalhaSegundos'] = df_scada['TempoFalhaSegundos'].astype(float)
    df_scada['QuantidadeFalhas'] = df_scada['QuantidadeFalhas'].astype(int)
    df_scada['TempoFalhaMinutos'] = df_scada['TempoFalhaMinutos'].astype(float)
    
    # Preencher a coluna SE onde este valor estiver nulo evintando Nan
    for regional in regionais_unicas:
        se_value = df.loc[df['Regional'] == regional, 'SE'].iloc[0]
        df_scada.loc[df_scada['Regional'] == regional, 'SE'] = df_scada.loc[df_scada['Regional'] == regional, 'SE'].replace(0, se_value)

    # Reorganizar colunas para melhor visualização
    df_scada = df_scada[['Mes', 'Regional', 'SE', 'TempoFalhaSegundos', 'QuantidadeFalhas', 'TempoFalhaMinutos']]

    # Dia referente ao Mes
    df_scada['DiasdoMes'] = df_scada['Mes'].dt.days_in_month

    # Formatando a coluna 'Mes'
    df_scada['Mes'] = df_scada['Mes'].dt.strftime('%m/%Y')

    return df_scada


# Função para calcular Dias do Mês Ajustados
def calcular_dias_tempo_ajustados(df):
    dias_acumulados, tempo_acumulados, qtd_falhas_acumulados = [], [], []
    for i in range(len(df)):
        if i < 12:  # Para os primeiros 12 meses
            dias_acumulados.append(df["DiasdoMes"].iloc[:i + 1].sum())
            tempo_acumulados.append(df["TempoFalhaMinutos"].iloc[:i + 1].sum())
            qtd_falhas_acumulados.append(df["QuantidadeFalhas"].iloc[:i + 1].sum())
        else:  # A partir do 13º mês, entra a janela móvel
            dias_acumulados.append(df["DiasdoMes"].iloc[i - 12:i + 1].sum())
            tempo_acumulados.append(df["TempoFalhaMinutos"].iloc[i - 12:i + 1].sum())
            qtd_falhas_acumulados.append(df["QuantidadeFalhas"].iloc[i - 12:i + 1].sum())
    return dias_acumulados, tempo_acumulados, qtd_falhas_acumulados

def calcular_indicadores(df):
    """Função para calcular os indicadores TELEASST e FPTELEASST"""
    df_acumulado = pd.DataFrame()
    for usina in df["SE"].unique():
        df_usina = df[df["SE"] == usina]
        print(df_usina)
        df_usina["DiasdoMesAcumulado"], df_usina["TempoFalhaMinutosAcumulado"], df_usina["QuantidadeFalhasAcumulado"] = calcular_dias_tempo_ajustados(df_usina)
        df_acumulado = pd.concat([df_acumulado, df_usina])
        
    df_acumulado["Valor_TELEASST"] = 100 * (1 - (df_acumulado["TempoFalhaMinutosAcumulado"] / (1440 * df_acumulado["DiasdoMesAcumulado"])))
    df_acumulado["Valor_FPTELEASST"] = df_acumulado["QuantidadeFalhasAcumulado"] / 12
    df_acumulado = df_acumulado.rename(columns={'Valor_TELEASST': 'TELEASST', 'Valor_FPTELEASST': 'FPTELEASST'})
    df_acumulado2 = pd.melt(
        df_acumulado,
        id_vars=[col for col in df_acumulado.columns if col not in ['TELEASST', 'FPTELEASST']],
        value_vars=['TELEASST', 'FPTELEASST'],
        var_name='Indicador',
        value_name='Valor'
    )
    df_acumulado2 = df_acumulado2[["Mes", "SE", "Indicador", "Valor"]]
    return df_acumulado2

def exibir_grafico_teleasst(df_ind, se_selecionada):
    df_se = df_ind[df_ind['SE'] == se_selecionada].copy()
    
    # Extrair listas
    meses = df_se['Mes'].drop_duplicates().tolist()
    teleasst_vals = df_se[df_se['Indicador'] == 'TELEASST']['Valor'].round(2).tolist()
    fpteleasst_vals = df_se[df_se['Indicador'] == 'FPTELEASST']['Valor'].round(2).tolist()
    
    options = {
        "color": [COLORS[0], COLORS[1]],
        "tooltip": {
            "trigger": "axis",
            "axisPointer": {"type": "cross"}
        },
        "legend": {
            "data": ["TELEASST (%)", "FPTELEASST"],
            "bottom": 0
        },
        "grid": {
            "left": "5%",
            "right": "5%",
            "bottom": "15%",
            "containLabel": True
        },
        "xAxis": [
            {
                "type": "category",
                "data": meses,
                "axisPointer": {"type": "shadow"}
            }
        ],
        "yAxis": [
            {
                "type": "value",
                "name": "TELEASST (%)",
                "min": 85,
                "max": 105,
                "axisLabel": {"formatter": "{value} %"}
            },
            {
                "type": "value",
                "name": "FPTELEASST",
                "min": 0,
                "max": 5
            }
        ],
        "series": [
            {
                "name": "TELEASST (%)",
                "type": "bar",
                "yAxisIndex": 0,
                "data": teleasst_vals,
                "label": {"show": True, "position": "insideTop", "formatter": JsCode("function(params) { return params.value + '%'; }") }
            },
            {
                "name": "FPTELEASST",
                "type": "line",
                "yAxisIndex": 1,
                "data": fpteleasst_vals,
                "lineStyle": {"width": 3},
                "itemStyle": {"borderWidth": 2},
                "label": {"show": True, "position": "top"}
            }
        ]
    }
    st_echarts(options=options, height="450px")

uploaded_file = st.sidebar.file_uploader("Fazer o upload do arquivo *.xlsx* do **Scada**", type=["xlsx", "xls"])
st.sidebar.markdown("### Sobre")
st.sidebar.markdown("Esta aplicação permite apoiar no cálculo dos indicadores de Teleassistência das usinas para registro no **SGTELEASST (Sistema de Gestão da Teleasssitência)**.")
st.title("Rotina - SGTELEASST")

# Carregar os dados apenas uma vez e armazenar no session_state
# Verifica se o arquivo foi carregado

if uploaded_file is not None:
    if 'df_scada' not in st.session_state:
        with st.spinner("Carregando dados do Scada..."):
            df_scada = carregar_base_scada(uploaded_file)
            st.session_state.df_scada = df_scada
    
    df_scada = st.session_state.df_scada
    
    # Exibir os dados carregados
    st.subheader("Dados Carregados")
    st.dataframe(df_scada)

    # Calcular os indicadores
    df_indicadores = calcular_indicadores(df_scada)

    # Exibir Evolução
    st.subheader("Evolução Mensal")
    lista_se = sorted(df_indicadores['SE'].unique())
    se_selecionada = st.selectbox("Selecione a Subestação (SE) para visualização", options=lista_se)
    
    if se_selecionada:
        exibir_grafico_teleasst(df_indicadores, se_selecionada)

    # Exibir os indicadores em tabela
    st.subheader("Indicadores TELEASST e FPTELEASST (Base Completa)")
    st.dataframe(df_indicadores)

    # Opção para baixar os resultados
    def convert_df_to_excel(df):
        """Converte o DataFrame para um arquivo Excel em memória."""
        from io import BytesIO
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Indicadores')
        output.seek(0)  # garante que a leitura começará do início
        return output.getvalue()

    excel_data = convert_df_to_excel(df_indicadores)
    st.download_button(
        label="Baixar Indicadores como Excel",
        data=excel_data,
        file_name='indicadores_sgteleasst.xlsx',
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
   
    
else:
    st.info("Por favor, faça o upload do arquivo solicitado na barra lateral para iniciar.")

    



