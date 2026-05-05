import streamlit as st
import pandas as pd
import numpy as np
import zipfile
import io
import openpyxl
from openpyxl.styles import PatternFill, Font
import os
from streamlit_echarts import st_echarts, JsCode
from theme import COLORS, apply_custom_styles

# Configuração da Página
st.set_page_config(page_title="Rotina - SAGER v.02", page_icon="📊", layout="wide")

# ==============================================================================
# FUNÇÕES DE CARREGAMENTO E PROCESSAMENTO (Lógica do Notebook V2)
# ==============================================================================

def mapeamento_parques(sigla):
    if sigla == "CONJUNTO EOLICO AGUA DOCE":
        parques = [("CBO", "Campo Belo", "CAMPO BELO"), ("CAS", "Cascata", "CASCATA"), ("CRA", "Cruz Alta", "E. CRUZ ALTA"),
                    ("AMP", "Amparo", "EOL AMPARO"), ("AQB", "Aquibata", "EOL AQUIBATA"), ("SAL", "Salto", "EOL SALTO")]
        
    elif sigla == "CONJUNTO EOLICO BOM JARDIM DA SERRA":
        parques = [("RDO", "Rio do Ouro", "EOL RIO DOURO"), ("BJS", "Bom Jardim", "EOL B. JARDIM"), ("PUL", "Pulpito", "EOL PULPITO"),
                    ("STO", "Santo Antonio", "EOL S.ANTONIO")]
        
    elif sigla == "CONJUNTO EOLICO PAPAGAIOS":
        parques = [("CAJ", "Cajucoco", "PPG_CAJUCOCO"), ("BUR", "Buriti", "PPG_BURITI"), ("COQ", "Coqueiros", "PPG_COQUEIROS")]
        
    return parques

def carregar_base_scada(uploaded_file):
    """Função para carregar a base de dados do Scada"""
    try:
        df_scada = pd.read_csv(uploaded_file, sep=';')
        
        # Converter a coluna 'Data Hora' para datetime
        df_scada['Data Hora'] = pd.to_datetime(df_scada['Data Hora'], format="%d/%m/%Y %H:%M")

        # Ajusta as colunas com ponto flutuante
        for coluna in df_scada.columns:
            if coluna != 'Data Hora':
                df_scada[coluna] = df_scada[coluna].astype(str).str.replace(',', '.')
                df_scada[coluna] = pd.to_numeric(df_scada[coluna], errors='coerce')

        df_scada.rename(columns={'Data Hora': 'Data_Hora'}, inplace=True)

        # Ajustando Velocidade do Vento - Mapeamento
        complexos = ['CONJUNTO EOLICO AGUA DOCE', 'CONJUNTO EOLICO BOM JARDIM DA SERRA', 'CONJUNTO EOLICO PAPAGAIOS']

        for complexo in complexos:
            parques = mapeamento_parques(complexo)
            if complexo == "CONJUNTO EOLICO AGUA DOCE":
                for parque in parques:
                    if f"{parque[2]}_Depois" not in df_scada.columns: # Previne erro se rodar 2x
                        df_scada[f"{parque[2]}_Depois"] = df_scada["AQB_EstacaoMeteorologica_Measurements_VentoVel"]
            elif complexo == "CONJUNTO EOLICO BOM JARDIM DA SERRA":
                for parque in parques:
                     if f"{parque[2]}_Depois" not in df_scada.columns:
                        df_scada[f"{parque[2]}_Depois"] = df_scada["RDO_EstacaoMeteorologica_Measurements_VentoVel"]
            elif complexo == "CONJUNTO EOLICO PAPAGAIOS":
                for parque in parques:
                    if parque[0] == "CAJ":
                        df_scada[f"{parque[2]}_Depois"] = df_scada["CAJ_EstacaoMeteorologica_Measurements_VentoVel"]
                    if parque[0] == "BUR":
                        df_scada[f"{parque[2]}_Depois"] = df_scada["BUR_EstacaoMeteorologica_Measurements_VentoVel"]
                    if parque[0] == "COQ":
                        df_scada[f"{parque[2]}_Depois"] = df_scada["COQ_EstacaoMeteorologica_Measurements_VentoVel"]

        # Ajustando Geração (Soma por complexo)
        # Verifica se as colunas existem antes de somar para evitar erros
        def sum_cols(df, cols):
            valid_cols = [c for c in cols if c in df.columns]
            return df[valid_cols].sum(axis=1) if valid_cols else 0

        df_scada["AGD_Measurements_PotAt"] = sum_cols(df_scada, ["AMP_Measurements_PotAt", "AQB_Measurements_PotAt", "CAS_Measurements_PotAt", "CBO_Measurements_PotAt", "CRA_Measurements_PotAt", "SAL_Measurements_PotAt"])
        df_scada["BJS_Measurements_PotAt"] = sum_cols(df_scada, ["BJS_Measurements_PotAt", "PUL_Measurements_PotAt", "RDO_Measurements_PotAt", "STO_Measurements_PotAt"])
        df_scada["PPG_Measurements_PotAt"] = sum_cols(df_scada, ["CAJ_Measurements_PotAt", "BUR_Measurements_PotAt", "COQ_Measurements_PotAt"])

        return df_scada
    except Exception as e:
        st.error(f"Erro ao processar SCADA: {e}")
        return None

def carregar_base_way2(uploaded_file):
    """Função para carregar a base de dados do Way2"""
    try:
        df_way2 = pd.read_csv(uploaded_file)
        df_way2['Data'] = pd.to_datetime(df_way2['Data'], format="%d/%m/%Y %H:%M")

        for col in df_way2.columns:
            if "Demanda Ativa" in col:
                df_way2[col] = np.where(df_way2[col] < 0, 0, df_way2[col])

        return df_way2
    except Exception as e:
        st.error(f"Erro ao processar Way2: {e}")
        return None

def carregar_base_ons(uploaded_file):
    """Função para carregar a base de dados do ONS (Geral/Patamares)"""
    try:
        with zipfile.ZipFile(uploaded_file, "r") as zip_ref:
            file_names = zip_ref.namelist()
            xlsx_files = [f for f in file_names if f.endswith(".xlsx")]
            dataframes = {}

            if xlsx_files:
                for arquivo in xlsx_files:
                    with zip_ref.open(arquivo) as f:
                        ws = openpyxl.load_workbook(f)
                        # Tenta pegar a usina da célula C6, se falhar, usa nome do arquivo
                        try:
                            usina_raw = ws['Patamares']['C6'].value
                            usina = str(usina_raw).split(': ')[1] if usina_raw and ':' in str(usina_raw) else "DESCONHECIDO"
                        except:
                            usina = "DESCONHECIDO"

                        # Reabre o arquivo para o pandas (ponteiro foi movido pelo openpyxl)
                        f.seek(0)
                        df_temp = pd.read_excel(f, sheet_name="Patamares", skiprows=9)
                        
                        df_temp["Arquivo"] = arquivo
                        df_temp["Usina"] = usina
                        # Tratamento de data/hora
                        df_temp['Data_Hora'] = df_temp['Data'] + " " + df_temp['Patamar'].str.split('- ').str[1]
                        df_temp['Data_Hora'] = pd.to_datetime(df_temp['Data_Hora'], format="%d/%m/%Y %H:%M")
                        df_temp['Data_Hora'] = df_temp['Data_Hora'] + pd.Timedelta(minutes=1)
                        dataframes[usina] = df_temp
                return dataframes
            else:
                st.warning("Nenhum arquivo .xlsx encontrado no ZIP do ONS Geral.")
                return None
    except Exception as e:
        st.error(f"Erro ao processar ONS Geral: {e}")
        return None

def carregar_base_ons_referencia(uploaded_file):
    """Função para carregar a base de dados do ONS (Referência)"""
    try:
        with zipfile.ZipFile(uploaded_file, "r") as zip_ref:
            file_names = zip_ref.namelist()
            xlsx_files = [f for f in file_names if f.endswith(".xlsx")]
            dataframes = {}

            if xlsx_files:
                for arquivo in xlsx_files:
                    with zip_ref.open(arquivo) as f:
                        ws = openpyxl.load_workbook(f)
                        try:
                            usina = str(ws['Geração Referência']['C8'].value)
                        except:
                            usina = "DESCONHECIDO"
                        
                        f.seek(0)
                        df_temp = pd.read_excel(f, skiprows=8)
                        df_temp["Arquivo"] = arquivo
                        df_temp["Usina"] = usina
                        
                        df_temp['Data'] = pd.to_datetime(df_temp['Data'], format="%d/%m/%Y", errors='coerce')
                        df_temp['Hora_auxiliar'] = df_temp['Patamar'].str.split('- ').str[1]
                        
                        # Função auxiliar para converter hora
                        def convert_time(x):
                            try:
                                t = pd.to_datetime(x, format="%H:%M").time()
                                return f"{t.hour:02d}:{t.minute:02d}:00"
                            except:
                                return "00:00:00"

                        df_temp['Data_Hora'] = df_temp['Data'] + pd.to_timedelta(df_temp['Hora_auxiliar'].apply(convert_time))
                        df_temp['Data_Hora'] = pd.to_datetime(df_temp['Data_Hora'], format="%d/%m/%Y %H:%M", errors='coerce')
                        df_temp['Data_Hora'] = df_temp['Data_Hora'] + pd.Timedelta(minutes=1)
                        dataframes[usina] = df_temp
                return dataframes
            else:
                st.warning("Nenhum arquivo .xlsx encontrado no ZIP do ONS Referência.")
                return None
    except Exception as e:
        st.error(f"Erro ao processar ONS Referência: {e}")
        return None

def contestar_sager(df_ons, df_way2):
    """Faz a contestação entre dados ONS e Way2"""
    
    # Merge inicial
    df_ons_merged = pd.merge(df_ons, df_way2, left_on=['Data_Hora'], right_on=['Data'], how='inner')

    # Identificar colunas dinamicamente
    col_disp = None
    col_demanda = None
    cols_vento_depois = []
    cols_qualidade = []

    for col in df_ons_merged.columns:
        if "Disponibilidade" in col and "MW" in str(col) and "ONS" not in col and "Antes" not in col:
             # Tenta pegar a coluna de disponibilidade que veio do Way2/Scada (geralmente tem nome específico)
             # No notebook original a lógica era pelo nome exato, aqui generalizamos um pouco
             col_disp = col 
        if "Disponibilidade" in col and col in df_way2.columns: # Prioridade: coluna que veio do DF Way2
             col_disp = col
        if "Demanda Ativa" in col:
            col_demanda = col
        if "Depois" in col:
            cols_vento_depois.append(col)
        if "Qualidade" in col:
            cols_qualidade.append(col)

    # Função auxiliar interna
    def _series_from_cols(df, cols):
        if cols is None:
            return pd.Series(np.nan, index=df.index)
        if isinstance(cols, list):
            if len(cols) == 0: return pd.Series(np.nan, index=df.index)
            if len(cols) == 1: return df[cols[0]] if cols[0] in df.columns else pd.Series(np.nan, index=df.index)
            return df[cols].sum(axis=1)
        return df[cols] if cols in df.columns else pd.Series(np.nan, index=df.index)

    # CÁLCULOS "ANTES" (ONS)
    df_ons_merged['Geracao_Ver_Antes'] = df_ons_merged['Geração Verificada (MWh/h)']
    df_ons_merged['Disponibilidade_Antes'] = df_ons_merged['Disponibilidade\n(MWh/h)']
    
    # Prevenção contra divisão por zero e nulos
    gl = df_ons_merged['Geração Limitada (MWh/h)'].replace(0, np.nan)
    df_ons_merged['Desvio_Limit_5MW_Antes'] = df_ons_merged['Geração Verificada (MWh/h)'] - df_ons_merged['Geração Limitada (MWh/h)']
    df_ons_merged['Desvio_Limit_5%_Antes'] = ((df_ons_merged['Geração Verificada (MWh/h)'] - df_ons_merged['Geração Limitada (MWh/h)']) / gl) * 100
    
    df_ons_merged['Ger_Ref_Disp_Antes'] = np.where(
        df_ons_merged['Geração de Referência  (MWh/h)'] > df_ons_merged['Disponibilidade_Antes'],
        df_ons_merged['Disponibilidade_Antes'],
        df_ons_merged['Geração de Referência  (MWh/h)']
    )

    df_ons_merged['CriterioTolerancia_Antes'] = np.where(
        (np.abs(df_ons_merged['Desvio_Limit_5MW_Antes']) > 5) & (np.abs(df_ons_merged['Desvio_Limit_5%_Antes']) > 5),
        'Não Atende', 'Atende'
    )
    
    # Lógica complexa de ref final antes
    diff_limit_ver = df_ons_merged['Geração Limitada (MWh/h)'] - df_ons_merged['Geracao_Ver_Antes']
    df_ons_merged['Ger_Ref_Final_Antes'] = np.where(
        (df_ons_merged['CriterioTolerancia_Antes'] == 'Atende') & (df_ons_merged['Geração Limitada (MWh/h)'] >= 0),
        df_ons_merged['Ger_Ref_Disp_Antes'],
        np.where(
            df_ons_merged['Ger_Ref_Disp_Antes'] - np.abs(diff_limit_ver) < 0,
            0,
            df_ons_merged['Ger_Ref_Disp_Antes'] - np.abs(diff_limit_ver)
        )
    )

    # CÁLCULOS "DEPOIS" (Way2/SCADA)
    df_ons_merged['Geracao_Ver_Depois'] = _series_from_cols(df_ons_merged, col_demanda)
    df_ons_merged['Desvio_Geracao'] = df_ons_merged['Geracao_Ver_Antes'] - df_ons_merged['Geracao_Ver_Depois']
    df_ons_merged['Desvio_Geracao%'] = (df_ons_merged['Desvio_Geracao'] / df_ons_merged['Geracao_Ver_Depois'].replace(0, np.nan)) * 100

    df_ons_merged['Disponibilidade_Depois'] = _series_from_cols(df_ons_merged, col_disp)
    df_ons_merged['Desvio_Disponibilidade'] = df_ons_merged['Disponibilidade_Antes'] - df_ons_merged['Disponibilidade_Depois']
    df_ons_merged['Desvio_Disponibilidade%'] = (df_ons_merged['Desvio_Disponibilidade'] / df_ons_merged['Disponibilidade_Depois'].replace(0, np.nan)) * 100

    cols_vento_antes = []
    for col in cols_vento_depois:
        # Tenta inferir o nome da coluna ONS baseado no nome da coluna Way2/Scada
        nome_base = str(col)
        if "BURITI" in nome_base or "CAJUCOCO" in nome_base or "COQUEIROS" in nome_base:
             partes = nome_base.split('_')
             col_antes_completo = partes[0] + '_' + partes[1] # Ex: PPG_BURITI
        else:
             col_antes_completo = nome_base.split('_')[0] # Ex: CAMPO BELO
        
        # Pega a série ONS se existir
        antes_series = df_ons_merged[col_antes_completo] if col_antes_completo in df_ons_merged.columns else pd.Series(np.nan, index=df_ons_merged.index)
        
        df_ons_merged[f'DesvioVelVento_{col_antes_completo}'] = antes_series - df_ons_merged[col]
        df_ons_merged[f'Desvio%VelVento_{col_antes_completo}'] = (df_ons_merged[f'DesvioVelVento_{col_antes_completo}'] / df_ons_merged[col].replace(0, np.nan)) * 100
        
        # Renomeia coluna original do ONS para _Antes
        if col_antes_completo in df_ons_merged.columns:
            df_ons_merged.rename(columns={col_antes_completo: col_antes_completo + "_Antes"}, inplace=True)
            cols_vento_antes.append(col_antes_completo + "_Antes")

    df_ons_merged['Desvio_Limit_5MW_Depois'] = df_ons_merged['Geracao_Ver_Depois'] - df_ons_merged['Geração Limitada (MWh/h)']
    df_ons_merged['Desvio_Limit_5%_Depois'] = ((df_ons_merged['Geracao_Ver_Depois'] - df_ons_merged['Geração Limitada (MWh/h)']) / gl) * 100
    
    df_ons_merged['Ger_Ref_Disp_Depois'] = np.where(
        df_ons_merged['Geração de Referência  (MWh/h)'] > df_ons_merged['Disponibilidade_Depois'],
        df_ons_merged['Disponibilidade_Depois'],
        df_ons_merged['Geração de Referência  (MWh/h)']
    )
    
    df_ons_merged['CriterioTolerancia_Depois'] = np.where(
        (np.abs(df_ons_merged['Desvio_Limit_5MW_Depois']) > 5) & (np.abs(df_ons_merged['Desvio_Limit_5%_Depois']) > 5),
        'Não Atende', 'Atende'
    )
    
    diff_limit_ver_depois = df_ons_merged['Geração Limitada (MWh/h)'] - df_ons_merged['Geracao_Ver_Depois']
    df_ons_merged['Ger_Ref_Final_Depois'] = np.where(
        (df_ons_merged['CriterioTolerancia_Depois'] == 'Atende') & (df_ons_merged['Geração Limitada (MWh/h)'] >= 0),
        df_ons_merged['Ger_Ref_Disp_Depois'],
        np.where(
            df_ons_merged['Ger_Ref_Disp_Depois'] - np.abs(diff_limit_ver_depois) < 0,
            0,
            df_ons_merged['Ger_Ref_Disp_Depois'] - np.abs(diff_limit_ver_depois)
        )
    )

    cols_desv_vento = [c for c in df_ons_merged.columns if "DesvioVelVento" in c or "Desvio%VelVento" in c]
    
    # =========================
    # AJUSTE NOMES COLUNAS VENTO
    # =========================

    rename_dict = {}

    # cols_geração e disponibilidade
    rename_dict['Geracao_Ver_Depois'] = 'Geração Verificada Alterada (MWh/h)'
    rename_dict['Disponibilidade_Antes'] = 'Disponibilidade (MWh/h)'
    rename_dict['Disponibilidade_Depois'] = 'Disponibilidade Alterada (MWh/h)'

    # cols_vento_antes → remover "_Antes"
    cols_vento_antes_ajustadas = []
    for col in cols_vento_antes:
        novo_nome = col.replace("_Antes", "")
        rename_dict[col] = novo_nome
        cols_vento_antes_ajustadas.append(novo_nome)

    # cols_vento_depois → substituir "_Depois" por " Alterada"
    cols_vento_depois_ajustadas = []
    for col in cols_vento_depois:
        novo_nome = col.replace("_Depois", " Alterada")
        rename_dict[col] = novo_nome
        cols_vento_depois_ajustadas.append(novo_nome)

    # cols_ger_ref → substituir "Ger_Ref_Final_Depois" por "Geração de Referência Final Depois (MWh/h)"
    rename_dict['Ger_Ref_Final_Depois'] = 'Geração de Referência Final Depois (MWh/h)'
        
    df_ons_merged.rename(columns=rename_dict, inplace=True)

    # Atualizar listas após rename
    #cols_vento_antes = [c.replace("_Antes", "") for c in cols_vento_antes]
    #cols_vento_depois = [c.replace("_Depois", " Alterada") for c in cols_vento_depois]
        
    # =========================
    # ORDENAR COLUNAS
    # =========================

    ordem_base = [
        'Data_Hora',
        'Geração Verificada (MWh/h)',
        'Geração Verificada Alterada (MWh/h)',
        'Geração Limitada (MWh/h)',
        'Disponibilidade (MWh/h)',
        'Disponibilidade Alterada (MWh/h)',
        'Geração de Referência  (MWh/h)',
        'Geração de Referência Final (MWh/h)',
        'Razão Restrição',
        'Origem Restrição'
    ]

    # Desvios principais
    cols_desv_principais = [
        'Desvio_Geracao',
        'Desvio_Geracao%',
        'Desvio_Disponibilidade',
        'Desvio_Disponibilidade%'
    ]

    # Separar DesvioVelVento MW e %
    cols_desv_vel_mw = [c for c in cols_desv_vento if "DesvioVelVento_" in c and "%" not in c]
    cols_desv_vel_pct = [c for c in cols_desv_vento if "%" in c]
    cols_final = ["Geração de Referência Final Depois (MWh/h)", "CriterioTolerancia_Antes", "CriterioTolerancia_Depois"]

    ordem_final = (
        [c for c in ordem_base if c in df_ons_merged.columns] +
        cols_vento_antes_ajustadas +
        cols_vento_depois_ajustadas +
        cols_qualidade +
        [c for c in cols_desv_principais if c in df_ons_merged.columns] +
        cols_desv_vel_mw +
        cols_desv_vel_pct +
        cols_final
    )    
        
    # Filtra apenas colunas que realmente existem no DF final para evitar KeyErrors
    colunas_validas = [c for c in ordem_final if c in df_ons_merged.columns]

    return df_ons, df_way2, df_ons_merged[colunas_validas]

def processar_tudo(df_scada, df_way2, dataframes_ons_geral, dataframes_ons_ref):
    """Orquestra o cruzamento de todos os dados"""
    
    # 1. Preparar Scada + Way2 Merge para ventos
    cols_scada_disp = [c for c in df_scada.columns if "Disponibilidade" in c]
    df_scada_cols = df_scada[['Data_Hora'] + cols_scada_disp]
    
    # Merge Way2 com Scada (colunas de vento e disp)
    df_way2_merged = pd.merge(df_way2, df_scada_cols, left_on='Data', right_on='Data_Hora', how='inner')
    
    # 2. Ajuste Vel Vento no Way2 Merged
    complexos = ['CONJUNTO EOLICO AGUA DOCE', 'CONJUNTO EOLICO BOM JARDIM DA SERRA', 'CONJUNTO EOLICO PAPAGAIOS']
    
    # Lógica de mapeamento de colunas de vento do notebook V2
    for col in df_way2_merged.columns:
        if "Velocidade do Vento" in col:
            if "Água Doce" in col:
                for parque in mapeamento_parques(complexos[0]):
                     df_way2_merged[parque[2] + "_Depois"] = df_way2_merged[col]
            if "Bom Jardim" in col:
                for parque in mapeamento_parques(complexos[1]):
                     df_way2_merged[parque[2] + "_Depois"] = df_way2_merged[col]
            if "Buriti" in col:
                df_way2_merged[mapeamento_parques(complexos[2])[1][2] + "_Depois"] = df_way2_merged[col]
            if "Cajucoco" in col:
                df_way2_merged[mapeamento_parques(complexos[2])[0][2] + "_Depois"] = df_way2_merged[col]
            if "Coqueiros" in col:
                df_way2_merged[mapeamento_parques(complexos[2])[2][2] + "_Depois"] = df_way2_merged[col]

    resultados = {}

    for usina, df_ons in dataframes_ons_geral.items():
        if "CONJUNTO EOLICO PAPAGAIOS" in usina and usina in dataframes_ons_ref:
            # Tratamento colunas Qualidade (Referência)
            ref_df = dataframes_ons_ref[usina].copy()
            ref_df.rename(columns={'Qualidade.1': 'Qualidade_Buriti', 'Qualidade.2': 'Qualidade_Cajucoco', 'Qualidade.3': 'Qualidade_Coqueiros'}, inplace=True)
            df_ons = pd.merge(df_ons, ref_df[['Data_Hora', 'Qualidade_Buriti', 'Qualidade_Cajucoco', 'Qualidade_Coqueiros']], on='Data_Hora', how='left')
            
            cols_way2_sel = ['Data', "Líquida Papagaios - Demanda Ativa - MW", 'PPG_BURITI_Depois', 'PPG_CAJUCOCO_Depois', 'PPG_COQUEIROS_Depois', 'PPG_Disponibilidade']
            # Filtra apenas colunas que existem
            cols_way2_sel = [c for c in cols_way2_sel if c in df_way2_merged.columns]
            
            _, _, df_final = contestar_sager(df_ons, df_way2_merged[cols_way2_sel])
            
            # Para colunas numericas arrendondar para 3 casas decimais
            for col in df_final.columns:
                if df_final[col].dtype in [np.float64, np.float32]:
                    df_final[col] = df_final[col].round(3)
            
            resultados['Papagaios'] = df_final

        elif "CONJUNTO EOLICO AGUA DOCE" in usina and usina in dataframes_ons_ref:
            ref_df = dataframes_ons_ref[usina].copy()
            mapeamento_qualidade = {'Qualidade.1': 'Qualidade_Campo Belo', 'Qualidade.2': 'Qualidade_Cascata', 'Qualidade.3': 'Qualidade_CruzAlta',
                                    'Qualidade.4': 'Qualidade_Amparo', 'Qualidade.5': 'Qualidade_Aquibata', 'Qualidade.6': 'Qualidade_Salto'}
            ref_df.rename(columns=mapeamento_qualidade, inplace=True)
            cols_q = ['Data_Hora'] + list(mapeamento_qualidade.values())
            # Garante que só seleciona o que existe no ref_df
            cols_q = [c for c in cols_q if c in ref_df.columns]
            
            df_ons = pd.merge(df_ons, ref_df[cols_q], on='Data_Hora', how='left')
            
            cols_way2_sel = ['Data', "SE Aquibata (PROINFA) - Demanda Ativa - MW", 'CAMPO BELO_Depois', 'CASCATA_Depois', 'E CRUZ ALTA_Depois',
                             'EOL AMPARO_Depois', 'EOL AQUIBATA_Depois', 'EOL SALTO_Depois', 'AQB_Disponibilidade']
            cols_way2_sel = [c for c in cols_way2_sel if c in df_way2_merged.columns]
            
            _, _, df_final = contestar_sager(df_ons, df_way2_merged[cols_way2_sel])
            
            # Para colunas numericas arrendondar para 3 casas decimais
            for col in df_final.columns:
                if df_final[col].dtype in [np.float64, np.float32]:
                    df_final[col] = df_final[col].round(3)
            
            resultados['Água Doce'] = df_final

        elif "CONJUNTO EOLICO BOM JARDIM DA SERRA" in usina and usina in dataframes_ons_ref:
            ref_df = dataframes_ons_ref[usina].copy()
            mapeamento_qualidade = {'Qualidade.1': 'Qualidade_Bom Jardim', 'Qualidade.2': 'Qualidade_Pulpito', 'Qualidade.3': 'Qualidade_Rio do Ouro', 'Qualidade.4': 'Qualidade_Santo Antonio'}
            ref_df.rename(columns=mapeamento_qualidade, inplace=True)
            cols_q = ['Data_Hora'] + list(mapeamento_qualidade.values())
            cols_q = [c for c in cols_q if c in ref_df.columns]

            df_ons = pd.merge(df_ons, ref_df[cols_q], on='Data_Hora', how='left')
            
            cols_way2_sel = ['Data', 'SE Bom Jardim - Demanda Ativa - MW', 'EOL RIO DOURO_Depois', 'EOL B. JARDIM_Depois', 'EOL PULPITO_Depois', 'EOL S.ANTONIO_Depois', 'RDO_Disponibilidade']
            cols_way2_sel = [c for c in cols_way2_sel if c in df_way2_merged.columns]
            
            _, _, df_final = contestar_sager(df_ons, df_way2_merged[cols_way2_sel])
            
            # Para colunas numericas arrendondar para 3 casas decimais
            for col in df_final.columns:
                if df_final[col].dtype in [np.float64, np.float32]:
                    df_final[col] = df_final[col].round(3)
            
            resultados['Bom Jardim'] = df_final
            
    return resultados


# ==============================================================================
# ESTILOS E INTERFACE
# ==============================================================================

apply_custom_styles()

st.sidebar.title("Upload de Arquivos")
uploaded_file_ons_geral = st.sidebar.file_uploader("1. ONS Geral (.zip)", type=["zip"])
uploaded_file_ons_ref = st.sidebar.file_uploader("2. ONS Referência (.zip)", type=["zip"])
uploaded_file_scada = st.sidebar.file_uploader("3. SCADA (.csv)", type=["csv"])
uploaded_file_way2 = st.sidebar.file_uploader("4. Way2 (.csv)", type=["csv"])

st.sidebar.markdown("---")
st.sidebar.markdown("## Sobre") 
st.sidebar.markdown("Esta aplicação permite apoiar a conferência dos dados de geração, velocidade do vento e disponibilidade advindos do **SAGER (Sistema de Apuração da Geração)**.")

st.title("Rotina - SAGER")

# Lógica principal de execução
if uploaded_file_ons_geral and uploaded_file_ons_ref and uploaded_file_scada and uploaded_file_way2:
    
    # Verifica se precisa reprocessar
    if 'resultados_sager' not in st.session_state:
        with st.spinner("Processando e cruzando bases de dados..."):
            # 1. Carregar Bases
            df_scada = carregar_base_scada(uploaded_file_scada)
            df_way2 = carregar_base_way2(uploaded_file_way2)
            df_ons_geral = carregar_base_ons(uploaded_file_ons_geral)
            df_ons_ref = carregar_base_ons_referencia(uploaded_file_ons_ref)

            if df_scada is not None and df_way2 is not None and df_ons_geral is not None and df_ons_ref is not None:
                # 2. Processar
                resultados = processar_tudo(df_scada, df_way2, df_ons_geral, df_ons_ref)
                
                if resultados:
                    st.session_state.resultados_sager = resultados
                    
                    # 3. Gerar Excel
                    output = io.BytesIO()
                    laranja_claro = PatternFill(start_color="FFD8B2", end_color="FFD8B2", fill_type="solid")
                    vermelho_claro = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
                    fonte_vermelha = Font(color="FF0000")

                    with pd.ExcelWriter(output, engine='openpyxl') as writer:
                        for sheet, df in st.session_state.resultados_sager.items():
                            df.to_excel(writer, sheet_name=sheet, index=False)
                            ws = writer.sheets[sheet]

                            # Identificar colunas Alteradas
                            colunas_laranja = []
                            for idx, col in enumerate(df.columns, start=1):
                                if "Alterada" in col:
                                    colunas_laranja.append(idx)

                            # Pintar colunas Alteradas
                            for col_idx in colunas_laranja:
                                for row in range(2, ws.max_row + 1):
                                    ws.cell(row=row, column=col_idx).fill = laranja_claro

                            # Destacar linhas com problema de Qualidade
                            colunas_qualidade_excel = [i+1 for i, c in enumerate(df.columns) if "Qualidade" in c]

                            for row in range(2, ws.max_row + 1):
                                flag_erro = False
                                for col_idx in colunas_qualidade_excel:
                                    valor = ws.cell(row=row, column=col_idx).value
                                    if valor is not None and str(valor).upper() == "INSATISFATÓRIA":
                                        flag_erro = True
                                        break

                                if flag_erro:
                                    for col in range(1, ws.max_column + 1):
                                        ws.cell(row=row, column=col).fill = vermelho_claro
                                        ws.cell(row=row, column=col).font = fonte_vermelha
                    output.seek(0)
                    st.session_state.excel_data = output.getvalue()
                    st.success("Dados processados com sucesso!")
                else:
                    st.error("Não foi possível correlacionar as usinas. Verifique os nomes nos arquivos.")

# Exibição dos resultados (Dashboard)
if 'resultados_sager' in st.session_state:
    
    complexos_disponiveis = list(st.session_state.resultados_sager.keys())
    
    complexo_selecionado = st.selectbox("Selecione o Complexo para Análise", options=complexos_disponiveis)
    
    if complexo_selecionado == "Água Doce":
        complexo_completo = "CONJUNTO EOLICO AGUA DOCE"
    elif complexo_selecionado == "Bom Jardim":
        complexo_completo = "CONJUNTO EOLICO BOM JARDIM DA SERRA"
    elif complexo_selecionado == "Papagaios":
        complexo_completo = "CONJUNTO EOLICO PAPAGAIOS"
    else:
        pass
    
    
    if complexo_selecionado:
            df_completo = st.session_state.resultados_sager[complexo_selecionado].copy()
            
            # Garante que Data_Hora é datetime e cria coluna de Dia para agrupamentos
            df_completo['Data_Hora'] = pd.to_datetime(df_completo['Data_Hora'])
            df_completo['Dia'] = df_completo['Data_Hora'].dt.date
            df_completo = df_completo.sort_values('Data_Hora')
            
            #st.markdown(f"## Análise: {complexo_selecionado}")

            # ==============================================================================
            # 1) GRÁFICO DE GERAÇÃO (Linhas: Antes vs Depois)
            # ==============================================================================
            st.markdown("### 1. Comparativo de Geração")
            
            if 'Geração Verificada (MWh/h)' in df_completo.columns and 'Geração Verificada Alterada (MWh/h)' in df_completo.columns:
                df_ger_chart = df_completo[['Data_Hora', 'Geração Verificada (MWh/h)', 'Geração Verificada Alterada (MWh/h)', 'Geração Limitada (MWh/h)']].dropna(subset=['Geração Verificada (MWh/h)', 'Geração Verificada Alterada (MWh/h)'])
                datas_str = df_ger_chart['Data_Hora'].dt.strftime('%d/%m/%Y %H:%M').tolist()
                ger_antes = df_ger_chart['Geração Verificada (MWh/h)'].tolist()
                ger_depois = df_ger_chart['Geração Verificada Alterada (MWh/h)'].tolist()
                
                options_ger = {
                    "color": COLORS,
                    "title": {"text": f"Geração Verificada (MW): ONS vs SCADA/Way2 - {complexo_selecionado}", "left": "center", "textStyle": {"fontSize": 14}},
                    "tooltip": {"trigger": "axis"},
                    "legend": {"data": ["Geração ONS (Antes)", "Geração SCADA/Way2 (Depois)"], "bottom": "10%"},
                    "grid": {"bottom": "25%"},
                    "dataZoom": [{"type": "slider", "bottom": 0}, {"type": "inside"}],
                    "xAxis": {"type": "category", "data": datas_str},
                    "yAxis": {"type": "value", "name": "Geração (MW)"},
                    "series": [
                        {"name": "Geração ONS (Antes)", "type": "line", "smooth": True, "data": ger_antes},
                        {"name": "Geração SCADA/Way2 (Depois)", "type": "line", "smooth": True, "data": ger_depois}
                    ]
                }
                st_echarts(options=options_ger, height="500px")
                
                st.markdown("### 1.1 Impacto de Limitação na Geração")
                if 'Geração Limitada (MWh/h)' in df_completo.columns:
                    mark_areas = []
                    in_area = False
                    start_time = None
                    for i, row in df_ger_chart.iterrows():
                        val = row['Geração Limitada (MWh/h)']
                        is_limited = 1 if pd.notna(val) and str(val).strip() != '' else 0
                        if is_limited == 1 and not in_area:
                            start_time = row['Data_Hora'].strftime('%d/%m/%Y %H:%M')
                            in_area = True
                        elif is_limited == 0 and in_area:
                            end_time = row['Data_Hora'].strftime('%d/%m/%Y %H:%M')
                            mark_areas.append([{"xAxis": start_time}, {"xAxis": end_time}])
                            in_area = False
                    if in_area:
                        end_time = df_ger_chart.iloc[-1]['Data_Hora'].strftime('%d/%m/%Y %H:%M')
                        mark_areas.append([{"xAxis": start_time}, {"xAxis": end_time}])

                    options_ger_lim = {
                        "color": COLORS,
                        "title": {"text": f"Geração com Identificação de Limitação - {complexo_selecionado}", "left": "center", "textStyle": {"fontSize": 14}},
                        "tooltip": {"trigger": "axis"},
                        "legend": {"data": ["Geração ONS (Antes)", "Geração SCADA/Way2 (Depois)"], "bottom": "10%"},
                        "grid": {"bottom": "25%"},
                        "dataZoom": [{"type": "slider", "bottom": 0}, {"type": "inside"}],
                        "xAxis": {"type": "category", "data": datas_str},
                        "yAxis": {"type": "value", "name": "Geração (MW)"},
                        "series": [
                            {
                                "name": "Geração ONS (Antes)", 
                                "type": "line", 
                                "smooth": True, 
                                "data": ger_antes, 
                                "markArea": {
                                    "itemStyle": {"color": "rgba(255, 173, 177, 0.4)"}, 
                                    "data": mark_areas
                                }
                            },
                            {"name": "Geração SCADA/Way2 (Depois)", "type": "line", "smooth": True, "data": ger_depois}
                        ]
                    }
                    st_echarts(options=options_ger_lim, height="500px")
                else:
                    st.info("Não há coluna de Geração Limitada para este complexo.")

            else:
                st.warning("Colunas de Geração não encontradas para este complexo.")

            st.markdown("---")

            # ==============================================================================
            # 2) GRÁFICO DE DISPONIBILIDADE (Linhas: Antes vs Depois)
            # ==============================================================================
            st.markdown("### 2. Comparativo de Disponibilidade")

            if 'Disponibilidade (MWh/h)' in df_completo.columns and 'Disponibilidade Alterada (MWh/h)' in df_completo.columns:
                df_disp_chart = df_completo[['Data_Hora', 'Disponibilidade (MWh/h)', 'Disponibilidade Alterada (MWh/h)']].dropna(subset=['Disponibilidade (MWh/h)', 'Disponibilidade Alterada (MWh/h)'])
                datas_str_disp = df_disp_chart['Data_Hora'].dt.strftime('%d/%m/%Y %H:%M').tolist()
                disp_antes = df_disp_chart['Disponibilidade (MWh/h)'].tolist()
                disp_depois = df_disp_chart['Disponibilidade Alterada (MWh/h)'].tolist()
                
                options_disp = {
                    "color": COLORS,
                    "title": {"text": f"Disponibilidade (MW): ONS vs SAGER - {complexo_selecionado}", "left": "center", "textStyle": {"fontSize": 14}},
                    "tooltip": {"trigger": "axis"},
                    "legend": {"data": ["Disp. ONS (Antes)", "Disp. SAGER (Depois)"], "bottom": "10%"},
                    "grid": {"bottom": "25%"},
                    "dataZoom": [{"type": "slider", "bottom": 0}, {"type": "inside"}],
                    "xAxis": {"type": "category", "data": datas_str_disp},
                    "yAxis": {"type": "value", "name": "Disponibilidade (MW)"},
                    "series": [
                        {"name": "Disp. ONS (Antes)", "type": "line", "smooth": True, "data": disp_antes},
                        {"name": "Disp. SAGER (Depois)", "type": "line", "smooth": True, "data": disp_depois}
                    ]
                }
                st_echarts(options=options_disp, height="500px")
            else:
                st.warning("Colunas de Disponibilidade não encontradas para este complexo.")

            st.markdown("---")

            # ==============================================================================
            # 3) GRÁFICO DE QUALIDADE (Barras Empilhadas por Parque)
            # ==============================================================================
            st.markdown("### 3. Análise de Qualidade dos Dados")

            # Identificar dinamicamente as colunas de qualidade
            colunas_qualidade = [c for c in df_completo.columns if "Qualidade" in c]

            if colunas_qualidade:
                # Extrair nome do parque (ex: "Qualidade_Buriti" -> "Buriti")
                opcoes_parques = {col.replace("Qualidade_", ""): col for col in colunas_qualidade}
                
                parque_selecionado = st.selectbox("Selecione o Parque para verificar a Qualidade:", list(opcoes_parques.keys()))
                
                col_sel1, col_sel2 = st.columns(2)
                with col_sel1:
                
                    coluna_alvo_qualidade = opcoes_parques[parque_selecionado]
                    
                    # Preparar dados: Agrupar por Dia e pelo valor da flag de Qualidade
                    # Contamos quantas horas (registros) cada flag apareceu por dia
                    
                    df_qualidade_agg = df_completo.groupby(['Dia', coluna_alvo_qualidade]).size().reset_index(name='Horas')
                    df_qualidade_agg['Dia_str'] = pd.to_datetime(df_qualidade_agg['Dia']).dt.strftime('%d/%m/%Y')
                    
                    dias_q = df_qualidade_agg['Dia_str'].drop_duplicates().tolist()
                    qualidades_unicas = df_qualidade_agg[coluna_alvo_qualidade].unique().tolist()
                    
                    series_q = []
                    for q in qualidades_unicas:
                        data_q = []
                        for d in dias_q:
                            v = df_qualidade_agg[(df_qualidade_agg['Dia_str'] == d) & (df_qualidade_agg[coluna_alvo_qualidade] == q)]['Horas'].values
                            data_q.append(int(v[0]) if len(v) > 0 else 0)
                        series_q.append({
                            "name": str(q),
                            "type": "bar",
                            "stack": "total",
                            "data": data_q
                        })

                    options_qual = {
                        "color": COLORS,
                        "title": {"text": f"Verificação de Qualidade - {parque_selecionado}", "left": "center", "textStyle": {"fontSize": 12}},
                        "tooltip": {"trigger": "axis", "axisPointer": {"type": "shadow"}},
                        "legend": {"data": [str(q) for q in qualidades_unicas], "bottom": "10%"},
                        "grid": {"bottom": "25%"},
                        "dataZoom": [{"type": "slider", "bottom": 0}, {"type": "inside"}],
                        "xAxis": {"type": "category", "data": dias_q},
                        "yAxis": {"type": "value", "name": "Qtd. Amostras"},
                        "series": series_q
                    }
                    st_echarts(options=options_qual, height="450px")

                with col_sel2:
                    parques = mapeamento_parques(complexo_completo)
                    
                    for parque in parques:
                        if parque[1] == parque_selecionado:
                            parque_ons = parque[2]
                            parque_desc = parque[1]
                    
                    if f"{parque_ons}" in df_completo.columns and f"{parque_ons} Alterada" in df_completo.columns:
                        df_vento = df_completo[['Data_Hora', f"{parque_ons}", f"{parque_ons} Alterada"]].dropna()
                        datas_v = df_vento['Data_Hora'].dt.strftime('%d/%m/%Y %H:%M').tolist()
                        v_antes = df_vento[f"{parque_ons}"].tolist()
                        v_depois = df_vento[f"{parque_ons} Alterada"].tolist()

                        options_vento = {
                            "color": COLORS,
                            "title": {"text": f"Velocidade do Vento (mps): ONS vs SCADA - {parque_selecionado}", "left": "center", "textStyle": {"fontSize": 12}},
                            "tooltip": {"trigger": "axis"},
                            "legend": {"data": ["Vel. Vento ONS (Antes)", "Vel. Vento SCADA/Way2 (Depois)"], "bottom": "10%"},
                            "grid": {"bottom": "25%"},
                            "dataZoom": [{"type": "slider", "bottom": 0}, {"type": "inside"}],
                            "xAxis": {"type": "category", "data": datas_v},
                            "yAxis": {"type": "value", "name": "Velocidade (mps)"},
                            "series": [
                                {"name": "Vel. Vento ONS (Antes)", "type": "line", "smooth": True, "data": v_antes},
                                {"name": "Vel. Vento SCADA/Way2 (Depois)", "type": "line", "smooth": True, "data": v_depois}
                            ]
                        }
                        st_echarts(options=options_vento, height="450px")
                    else:
                        st.warning("Colunas de Vento não encontradas para este parque.")

            else:
                st.info("Não foram encontradas colunas de Qualidade ('Qualidade_...') neste arquivo.")

            # ==============================================================================
            # DOWNLOAD
            # ==============================================================================
            
            data_inicio_apuracao = df_completo['Data_Hora'].min()
            data_fim_apuracao = df_completo['Data_Hora'].max()
            
            data_inicio_str = data_inicio_apuracao.strftime("%Y-%m-%d") if pd.notna(data_inicio_apuracao) else "sem_data"
            data_fim_str = data_fim_apuracao.strftime("%Y-%m-%d") if pd.notna(data_fim_apuracao) else "sem_data"
            
            st.markdown("---")
            st.download_button(
                label="📥 Baixar Planilha de Contestação Completa",
                data=st.session_state.excel_data,
                file_name=f"Analise_SAGER_{data_inicio_str}_{data_fim_str}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

else:
    st.info("Por favor, faça o upload dos 4 arquivos solicitados na barra lateral para iniciar.")