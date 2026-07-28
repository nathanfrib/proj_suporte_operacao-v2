import streamlit as st
import pandas as pd
import numpy as np
import zipfile
import io
import re
import openpyxl
from openpyxl.styles import PatternFill, Font
import os
import pyodbc
from dotenv import load_dotenv
from streamlit_echarts import st_echarts, JsCode
from theme import COLORS, apply_custom_styles

# Carregar variáveis de ambiente do .env
load_dotenv()

# Configuração da Página
st.set_page_config(page_title="Rotina - SAGER v.04", page_icon="📊", layout="wide")

# ==============================================================================
# CONSTANTES E NORMALIZAÇÃO DE COLUNAS ONS (novo layout Patamares / Referência)
# ==============================================================================

COLUNAS_PARQUE_ONS = frozenset({
    'EOL B. JARDIM', 'EOL PULPITO', 'EOL RIO DOURO', 'EOL S.ANTONIO',
    'CAMPO BELO', 'CASCATA', 'E CRUZ ALTA', 'EOL AMPARO', 'EOL AQUIBATA', 'EOL SALTO',
    'PPG_BURITI', 'PPG_CAJUCOCO', 'PPG_COQUEIROS',
})

_RE_COL_GERAL_VV = re.compile(r'^(.+?)[\n\r].*_D_EOLICOS_VV\.V\s*$', re.DOTALL)
_RE_COL_GERAL_MWH = re.compile(r'^(.+?)_x000d_[\n\r]?\(MWh/h\)\s*$')
_RE_COL_REF = re.compile(r'^(.+?)\s*\([^)]+_D_EOLICOS_VV\.V\)\s*$')

MAPEAMENTO_USINA_ARQUIVO = {
    '_20_': 'CONJUNTO EOLICO PAPAGAIOS',
    '_42_': 'CONJUNTO EOLICO AGUA DOCE',
    '_43_': 'CONJUNTO EOLICO BOM JARDIM DA SERRA',
}


def _canonizar_nome_parque(nome):
    nome = str(nome).strip()
    if nome in ('E. CRUZ ALTA', 'E CRUZ ALTA'):
        return 'E CRUZ ALTA'
    return nome


def _usina_do_arquivo(arquivo):
    arq_upper = str(arquivo).upper()
    for token, usina in MAPEAMENTO_USINA_ARQUIVO.items():
        if token in arq_upper:
            return usina
    return None


def normalizar_colunas_patamares(df):
    """Renomeia colunas de vento do RelatorioGeral (aba Patamares) para nomes canônicos."""
    rename = {}
    drop_cols = []

    for col in df.columns:
        col_str = str(col)

        match_vv = _RE_COL_GERAL_VV.match(col_str)
        if match_vv:
            rename[col] = _canonizar_nome_parque(match_vv.group(1))
            continue

        match_mwh = _RE_COL_GERAL_MWH.match(col_str)
        if match_mwh:
            canon = _canonizar_nome_parque(match_mwh.group(1))
            if canon in COLUNAS_PARQUE_ONS:
                drop_cols.append(col)
            continue

        if '\n' in col_str:
            base = _canonizar_nome_parque(col_str.split('\n')[0])
            if base in COLUNAS_PARQUE_ONS:
                rename[col] = base

    if drop_cols:
        df = df.drop(columns=drop_cols, errors='ignore')
    if rename:
        df = df.rename(columns=rename)

    if df.columns.duplicated().any():
        df = df.loc[:, ~df.columns.duplicated(keep='last')]

    return df


def normalizar_colunas_referencia(df):
    """Renomeia colunas do RelatorioGeracaoReferencia quando trazem código SCU/SCE/CEU."""
    rename = {}
    for col in df.columns:
        col_str = str(col)
        match_ref = _RE_COL_REF.match(col_str)
        if match_ref:
            rename[col] = _canonizar_nome_parque(match_ref.group(1))
            continue
        if '\n' in col_str:
            base = _canonizar_nome_parque(col_str.split('\n')[0])
            if base in COLUNAS_PARQUE_ONS:
                rename[col] = base

    if rename:
        df = df.rename(columns=rename)
        if df.columns.duplicated().any():
            df = df.loc[:, ~df.columns.duplicated(keep='last')]

    return df


def _ler_usina_celula(workbook_bytes, sheet_name, cell_ref, fallback="DESCONHECIDO"):
    try:
        buffer = io.BytesIO(workbook_bytes)
        ws = openpyxl.load_workbook(buffer, read_only=True, data_only=True)
        valor = ws[sheet_name][cell_ref].value
        ws.close()
        if valor and ':' in str(valor):
            return str(valor).split(': ', 1)[1].strip()
        return str(valor).strip() if valor else fallback
    except Exception:
        return fallback


def _arredondar_dataframe(df, casas=3):
    numeric_cols = df.select_dtypes(include=[np.float64, np.float32]).columns
    mask_cols = [c for c in df.columns if c.startswith('_Contestar_Mask_')]
    cols_round = [c for c in numeric_cols if c not in mask_cols]
    if len(cols_round) > 0:
        df[cols_round] = df[cols_round].round(casas)
    return df


def _upload_key(*files):
    return tuple((f.name, getattr(f, 'size', None)) if f is not None else None for f in files)


# ==============================================================================
# FUNÇÕES DE CARREGAMENTO E PROCESSAMENTO
# ==============================================================================
def mapeamento_parques(sigla):
    if sigla == "CONJUNTO EOLICO AGUA DOCE":
        parques = [("CBO", "Campo Belo", "CAMPO BELO"), ("CAS", "Cascata", "CASCATA"), ("CRA", "Cruz Alta", "E CRUZ ALTA"),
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
            xlsx_files = [f for f in zip_ref.namelist() if f.endswith(".xlsx")]
            if not xlsx_files:
                st.warning("Nenhum arquivo .xlsx encontrado no ZIP do ONS Geral.")
                return None

            dataframes = {}
            for arquivo in xlsx_files:
                content = zip_ref.read(arquivo)
                usina = _usina_do_arquivo(arquivo) or _ler_usina_celula(content, 'Patamares', 'C6')

                df_temp = pd.read_excel(io.BytesIO(content), sheet_name="Patamares", skiprows=9)
                df_temp = normalizar_colunas_patamares(df_temp)

                df_temp["Arquivo"] = arquivo
                df_temp["Usina"] = usina
                df_temp['Data_Hora'] = (
                    pd.to_datetime(
                        df_temp['Data'].astype(str) + " " + df_temp['Patamar'].str.split('- ').str[1],
                        format="%d/%m/%Y %H:%M",
                        errors='coerce'
                    ) + pd.Timedelta(minutes=1)
                )
                dataframes[usina] = df_temp

            return dataframes
    except Exception as e:
        st.error(f"Erro ao processar ONS Geral: {e}")
        return None


def carregar_base_ons_referencia(uploaded_file):
    """Função para carregar a base de dados do ONS (Referência)"""
    try:
        with zipfile.ZipFile(uploaded_file, "r") as zip_ref:
            xlsx_files = [f for f in zip_ref.namelist() if f.endswith(".xlsx")]
            if not xlsx_files:
                st.warning("Nenhum arquivo .xlsx encontrado no ZIP do ONS Referência.")
                return None

            dataframes = {}
            for arquivo in xlsx_files:
                content = zip_ref.read(arquivo)
                usina = _usina_do_arquivo(arquivo)
                if not usina:
                    usina = _ler_usina_celula(content, 'Geração Referência', 'C8')

                df_temp = pd.read_excel(io.BytesIO(content), skiprows=8)
                df_temp = normalizar_colunas_referencia(df_temp)
                df_temp["Arquivo"] = arquivo
                df_temp["Usina"] = usina

                df_temp['Data'] = pd.to_datetime(df_temp['Data'], format="%d/%m/%Y", errors='coerce')
                hora_fim = pd.to_datetime(
                    df_temp['Patamar'].str.split('- ').str[1],
                    format="%H:%M",
                    errors='coerce'
                )
                df_temp['Data_Hora'] = (
                    df_temp['Data']
                    + pd.to_timedelta(hora_fim.dt.hour, unit='h')
                    + pd.to_timedelta(hora_fim.dt.minute, unit='m')
                    + pd.Timedelta(minutes=1)
                )
                dataframes[usina] = df_temp

            return dataframes
    except Exception as e:
        st.error(f"Erro ao processar ONS Referência: {e}")
        return None


def carregar_limitacoes_eqm():
    """Busca dados de limitação de geração no banco EqM usando as credenciais do .env"""
    try:
        host = os.environ.get('DB_HOST', '10.51.1.150')
        port = os.environ.get('DB_PORT', '5432')
        dbname = os.environ.get('DB_NAME', 'DB_EQM_BI_ENERGIMP')
        user = os.environ.get('DB_USER', 'bi_energimp')
        password = os.environ.get('DB_PASSWORD', 'C53BVUYFHCXJD8LUXE5UJYJ8')
        driver = os.environ.get('DB_DRIVER')
        
        if not driver:
            try:
                drivers = [d for d in pyodbc.drivers() if 'PostgreSQL' in d]
                if drivers:
                    driver = drivers[0]
                else:
                    driver = '{PostgreSQL Unicode}'
            except:
                driver = '{PostgreSQL Unicode}'
                
        conn_str = (
            f"DRIVER={driver};"
            f"SERVER={host};"
            f"PORT={port};"
            f"DATABASE={dbname};"
            f"UID={user};"
            f"PWD={password}"
        )
        
        conn = pyodbc.connect(conn_str)
        query = """
        SELECT 
            e.cod_evento,
            e.desc_num_evento,
            e.cod_instalacao,
            e.desc_localizacao,
            TO_TIMESTAMP(r.data_registro || ' ' || r.hora_registro, 'YYYY-MM-DD HH24:MI:SS') AS data_hora,
            r.desc_registro,
            r.desc_fato,
            c.resposta AS Motivo
        FROM "EQM_BI_ENERGIMP".bi_evento e
        INNER JOIN "EQM_BI_ENERGIMP".bi_evento_registro r 
            ON e.cod_evento = r.cod_evento
        LEFT JOIN "EQM_BI_ENERGIMP".bi_evento_carac c
            ON e.cod_evento = c.cod_evento 
            AND c.cod_carac = 'CP_MOT'
        WHERE e.text_evento_tipo = 'GERAÇÃO > CONTROLE DE POTÊNCIA ATIVA' 
          AND e.desc_causa = 'Solicitação ONS'
          AND e.principal = 'Sim'
          AND e.desc_evento_estado = 'Disponível'
        ORDER BY data_hora ASC;
        """
        df_limitacoes = pd.read_sql(query, conn)
        conn.close()
        return df_limitacoes
    except Exception as e:
        st.error(f"Erro ao conectar ou buscar dados no banco EqM: {e}")
        return None

def carregar_restricoes_ons(uploaded_file):
    """Função para carregar a aba de Restrições do ZIP do ONS Geral"""
    try:
        with zipfile.ZipFile(uploaded_file, "r") as zip_ref:
            xlsx_files = [f for f in zip_ref.namelist() if f.endswith(".xlsx")]
            dataframes = []

            for arquivo in xlsx_files:
                content = zip_ref.read(arquivo)
                buffer = io.BytesIO(content)
                wb = openpyxl.load_workbook(buffer, read_only=True)
                sheet_names = wb.sheetnames
                wb.close()

                target_sheet = next(
                    (s for s in ["Restrições", "Restricoes", "Restrição", "Restricao"] if s in sheet_names),
                    None
                )
                if not target_sheet:
                    continue

                df_temp = pd.read_excel(io.BytesIO(content), sheet_name=target_sheet, skiprows=8)
                df_temp.columns = df_temp.columns.astype(str).str.replace('\n', ' ').str.strip()

                usina = _usina_do_arquivo(arquivo)
                if not usina:
                    usina = _ler_usina_celula(content, target_sheet, 'C7')
                    if usina == "DESCONHECIDO":
                        usina = _ler_usina_celula(content, 'Patamares', 'C6')

                df_temp["Arquivo"] = arquivo
                df_temp["Usina"] = usina
                dataframes.append(df_temp)

            return pd.concat(dataframes, ignore_index=True) if dataframes else None
    except Exception as e:
        st.error(f"Erro ao carregar restrições do ONS Geral: {e}")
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

    # Mapeamento de coluna de qualidade por parque
    def obter_coluna_qualidade_parque(col_nome):
        mapping = {
            'CAMPO BELO': 'Qualidade_Campo Belo',
            'CASCATA': 'Qualidade_Cascata',
            'E. CRUZ ALTA': 'Qualidade_CruzAlta',
            'E CRUZ ALTA': 'Qualidade_CruzAlta',
            'EOL AMPARO': 'Qualidade_Amparo',
            'EOL AQUIBATA': 'Qualidade_Aquibata',
            'EOL SALTO': 'Qualidade_Salto',
            'EOL RIO DOURO': 'Qualidade_Rio do Ouro',
            'EOL B. JARDIM': 'Qualidade_Bom Jardim',
            'EOL PULPITO': 'Qualidade_Pulpito',
            'EOL S.ANTONIO': 'Qualidade_Santo Antonio',
            'PPG_BURITI': 'Qualidade_Buriti',
            'PPG_CAJUCOCO': 'Qualidade_Cajucoco',
            'PPG_COQUEIROS': 'Qualidade_Coqueiros'
        }
        return mapping.get(col_nome, None)

    # Identificar coluna de razão de restrição
    col_razao = None
    for c in ['cod_razaorestricao', 'Razão Restrição', 'Razao_Restricao', 'Razao Restricao']:
        if c in df_ons_merged.columns:
            col_razao = c
            break

    cond_razao_preenchido = pd.Series(False, index=df_ons_merged.index)
    if col_razao is not None:
        cond_razao_preenchido = df_ons_merged[col_razao].notna() & (df_ons_merged[col_razao].astype(str).str.strip() != "")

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
    df_ons_merged['Disponibilidade_Depois'] = _series_from_cols(df_ons_merged, col_disp)

    # --- REGRAS DE CONTESTAÇÃO / MÁSCARAS ---
    
    # 1. Geração Verificada (Máscara de Contestação)
    diff_ger = np.abs(df_ons_merged['Geracao_Ver_Antes'] - df_ons_merged['Geracao_Ver_Depois'])
    pct_ger = (diff_ger / df_ons_merged['Geracao_Ver_Depois'].replace(0, np.nan)) * 100
    cond_ger_diff = diff_ger >= np.maximum(5.0, 0.05 * df_ons_merged['Geracao_Ver_Depois'])
    
    ger_antes_round = df_ons_merged['Geracao_Ver_Antes'].round(3)
    cond_ger_dup = (ger_antes_round == ger_antes_round.shift(1)) | (ger_antes_round == ger_antes_round.shift(-1))
    
    cond_ger_contestar = cond_ger_diff | cond_ger_dup
    df_ons_merged['_Contestar_Mask_Geração Verificada Alterada (MWh/h)'] = cond_ger_contestar

    # 2. Disponibilidade (Máscara de Contestação)
    diff_disp = np.abs(df_ons_merged['Disponibilidade_Antes'] - df_ons_merged['Disponibilidade_Depois'])
    cond_disp_contestar = diff_disp >= 1.0
    df_ons_merged['_Contestar_Mask_Disponibilidade Alterada (MWh/h)'] = cond_disp_contestar

    df_ons_merged['Desvio_Geracao'] = df_ons_merged['Geracao_Ver_Antes'] - df_ons_merged['Geracao_Ver_Depois']
    df_ons_merged['Desvio_Geracao%'] = (df_ons_merged['Desvio_Geracao'] / df_ons_merged['Geracao_Ver_Depois'].replace(0, np.nan)) * 100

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
        
        # --- REGRAS DE CONTESTAÇÃO / MÁSCARA DO VENTO ---
        # A. Diferença onde SCADA > ONS (comparação arredondada para 3 decimais)
        ons_vento_round = antes_series.round(3)
        scada_vento_round = df_ons_merged[col].round(3)
        cond_vento_diff_scada_greater = scada_vento_round > ons_vento_round
        
        # B. Dados repetidos consecutivos por 2 ou mais patamares (arredondado a 3 casas decimais)
        cond_vento_dup = (ons_vento_round == ons_vento_round.shift(1)) | (ons_vento_round == ons_vento_round.shift(-1))
        
        # C. Qualidade do parque correspondente é "INSATISFATÓRIA"
        col_qualidade = obter_coluna_qualidade_parque(col_antes_completo)
        cond_qualidade_parque = pd.Series(False, index=df_ons_merged.index)
        if col_qualidade is not None and col_qualidade in df_ons_merged.columns:
            cond_qualidade_parque = df_ons_merged[col_qualidade].astype(str).str.upper() == "INSATISFATÓRIA"
            
        # D. Critério de restrição: Vento ONS < Vento SCADA/Energimp E existe razão de restrição preenchida
        cond_vento_restricao = (scada_vento_round > ons_vento_round) & cond_razao_preenchido
        
        cond_vento_contestar = cond_vento_dup | cond_qualidade_parque | cond_vento_diff_scada_greater | cond_vento_restricao
        
        novo_nome_vento = col.replace("_Depois", " Alterada")
        df_ons_merged[f'_Contestar_Mask_{novo_nome_vento}'] = cond_vento_contestar
        
        # Preenchimento em caso de contestação será o maior valor entre Energimp e ONS
        df_ons_merged[col] = np.maximum(antes_series, df_ons_merged[col])
        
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

    rename_dict['Geracao_Ver_Depois'] = 'Geração Verificada Alterada (MWh/h)'
    rename_dict['Disponibilidade_Antes'] = 'Disponibilidade (MWh/h)'
    rename_dict['Disponibilidade_Depois'] = 'Disponibilidade Alterada (MWh/h)'

    cols_vento_antes_ajustadas = []
    for col in cols_vento_antes:
        novo_nome = col.replace("_Antes", "")
        rename_dict[col] = novo_nome
        cols_vento_antes_ajustadas.append(novo_nome)

    cols_vento_depois_ajustadas = []
    for col in cols_vento_depois:
        novo_nome = col.replace("_Depois", " Alterada")
        rename_dict[col] = novo_nome
        cols_vento_depois_ajustadas.append(novo_nome)

    rename_dict['Ger_Ref_Final_Depois'] = 'Geração de Referência Final Depois (MWh/h)'
        
    df_ons_merged.rename(columns=rename_dict, inplace=True)
        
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

    cols_desv_principais = [
        'Desvio_Geracao',
        'Desvio_Geracao%',
        'Desvio_Disponibilidade',
        'Desvio_Disponibilidade%'
    ]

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
        
    # Filtra apenas colunas que realmente existem no DF final
    colunas_validas = [c for c in ordem_final if c in df_ons_merged.columns]
    
    # Adicionar as colunas de máscara para uso na geração do Excel
    mask_cols = [c for c in df_ons_merged.columns if c.startswith('_Contestar_Mask_')]
    colunas_validas = colunas_validas + mask_cols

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
            ref_df = dataframes_ons_ref[usina].copy()
            ref_df.rename(columns={'Qualidade.1': 'Qualidade_Buriti', 'Qualidade.2': 'Qualidade_Cajucoco', 'Qualidade.3': 'Qualidade_Coqueiros'}, inplace=True)
            df_ons = pd.merge(df_ons, ref_df[['Data_Hora', 'Qualidade_Buriti', 'Qualidade_Cajucoco', 'Qualidade_Coqueiros']], on='Data_Hora', how='left')
            
            cols_way2_sel = ['Data', "Líquida Papagaios - Demanda Ativa - MW", 'PPG_BURITI_Depois', 'PPG_CAJUCOCO_Depois', 'PPG_COQUEIROS_Depois', 'PPG_Disponibilidade']
            cols_way2_sel = [c for c in cols_way2_sel if c in df_way2_merged.columns]
            
            _, _, df_final = contestar_sager(df_ons, df_way2_merged[cols_way2_sel])
            resultados['Papagaios'] = _arredondar_dataframe(df_final)

        elif "CONJUNTO EOLICO AGUA DOCE" in usina and usina in dataframes_ons_ref:
            ref_df = dataframes_ons_ref[usina].copy()
            mapeamento_qualidade = {'Qualidade.1': 'Qualidade_Campo Belo', 'Qualidade.2': 'Qualidade_Cascata', 'Qualidade.3': 'Qualidade_CruzAlta',
                                    'Qualidade.4': 'Qualidade_Amparo', 'Qualidade.5': 'Qualidade_Aquibata', 'Qualidade.6': 'Qualidade_Salto'}
            ref_df.rename(columns=mapeamento_qualidade, inplace=True)
            cols_q = ['Data_Hora'] + list(mapeamento_qualidade.values())
            cols_q = [c for c in cols_q if c in ref_df.columns]
            
            df_ons = pd.merge(df_ons, ref_df[cols_q], on='Data_Hora', how='left')
            
            cols_way2_sel = ['Data', "SE Aquibata (PROINFA) - Demanda Ativa - MW", 'CAMPO BELO_Depois', 'CASCATA_Depois', 'E CRUZ ALTA_Depois',
                             'EOL AMPARO_Depois', 'EOL AQUIBATA_Depois', 'EOL SALTO_Depois', 'AQB_Disponibilidade']
            cols_way2_sel = [c for c in cols_way2_sel if c in df_way2_merged.columns]
            
            _, _, df_final = contestar_sager(df_ons, df_way2_merged[cols_way2_sel])
            resultados['Água Doce'] = _arredondar_dataframe(df_final)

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
            resultados['Bom Jardim'] = _arredondar_dataframe(df_final)
            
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
    
    upload_key = _upload_key(uploaded_file_ons_geral, uploaded_file_ons_ref, uploaded_file_scada, uploaded_file_way2)
    precisa_reprocessar = st.session_state.get('sager_upload_key') != upload_key

    if precisa_reprocessar:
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
                    st.session_state.sager_upload_key = upload_key
                    
                    # Carregar restrições do ONS
                    df_ons_restricoes = carregar_restricoes_ons(uploaded_file_ons_geral)
                    if df_ons_restricoes is not None:
                        st.session_state.ons_restricoes = df_ons_restricoes
                        
                    # Buscar limitações do EqM
                    df_eqm_limitacoes = carregar_limitacoes_eqm()
                    if df_eqm_limitacoes is not None:
                        st.session_state.eqm_limitacoes = df_eqm_limitacoes
                    
                    # 3. Gerar Excel
                    output = io.BytesIO()
                    
                    # Estilos
                    verde_claro = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid") # soft light green
                    fonte_verde_escura = Font(color="155724", bold=True) # dark green font
                    vermelho_claro = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid") # light red for quality error
                    fonte_vermelha = Font(color="FF0000")

                    with pd.ExcelWriter(output, engine='openpyxl') as writer:
                        for sheet, df in st.session_state.resultados_sager.items():
                            # Criar cópia para exportação para o Excel
                            df_excel = df.copy()
                            
                            # Obter colunas Alteradas
                            colunas_alteradas = [c for c in df_excel.columns if "Alterada" in c]
                            
                            # Limpar células não contestadas com base nas máscaras
                            for col in colunas_alteradas:
                                mask_col = f'_Contestar_Mask_{col}'
                                if mask_col in df_excel.columns:
                                    df_excel[col] = np.where(df_excel[mask_col], df_excel[col], np.nan)
                                    
                            # Remover colunas temporárias de máscara antes de salvar no Excel
                            mask_cols_to_drop = [c for c in df_excel.columns if c.startswith('_Contestar_Mask_')]
                            df_excel.drop(columns=mask_cols_to_drop, inplace=True, errors='ignore')
                            
                            df_excel.to_excel(writer, sheet_name=sheet, index=False)
                            ws = writer.sheets[sheet]

                            # Índices das colunas de Qualidade no Excel (1-based)
                            colunas_qualidade_excel = [i+1 for i, c in enumerate(df_excel.columns) if "Qualidade" in c]
                            
                            # Índices das colunas Alteradas no Excel (1-based)
                            colunas_alteradas_excel = [i+1 for i, c in enumerate(df_excel.columns) if "Alterada" in c]

                            # Aplicar preenchimentos e fontes nas linhas (vermelho apenas se houver dado contestado)
                            for row in range(2, ws.max_row + 1):
                                has_altered_data = False
                                for col_idx in colunas_alteradas_excel:
                                    valor = ws.cell(row=row, column=col_idx).value
                                    if valor is not None and not pd.isna(valor) and str(valor).strip() != "":
                                        has_altered_data = True
                                        break

                                if has_altered_data:
                                    # Linha inteira pintada de vermelho claro se houver contestação
                                    for col in range(1, ws.max_column + 1):
                                        ws.cell(row=row, column=col).fill = vermelho_claro
                                        ws.cell(row=row, column=col).font = fonte_vermelha

                            # Formatar cabeçalhos das colunas "Alterada" em verde claro com fonte verde escura
                            for col_idx in colunas_alteradas_excel:
                                ws.cell(row=1, column=col_idx).fill = verde_claro
                                ws.cell(row=1, column=col_idx).font = fonte_verde_escura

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

            colunas_qualidade = [c for c in df_completo.columns if "Qualidade" in c]

            if colunas_qualidade:
                opcoes_parques = {col.replace("Qualidade_", ""): col for col in colunas_qualidade}
                
                parque_selecionado = st.selectbox("Selecione o Parque para verificar a Qualidade:", list(opcoes_parques.keys()))
                
                col_sel1, col_sel2 = st.columns(2)
                with col_sel1:
                
                    coluna_alvo_qualidade = opcoes_parques[parque_selecionado]
                    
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

            st.markdown("---")
            # ==============================================================================
            # 4) COMPARATIVO DE LIMITAÇÕES DE GERAÇÃO (RESTRIÇÕES)
            # ==============================================================================
            st.markdown("### 4. Comparativo de Limitações de Geração (Restrições)")
            
            # Obter a data padrão (última data ONS ou hoje)
            default_date = pd.Timestamp.now().date()
            if 'ons_restricoes' in st.session_state and st.session_state.ons_restricoes is not None:
                df_temp_date = st.session_state.ons_restricoes.copy()
                df_temp_date.columns = df_temp_date.columns.astype(str).str.replace('\n', ' ').str.strip()
                if 'Data' in df_temp_date.columns:
                    df_temp_date['Data_dt'] = pd.to_datetime(df_temp_date['Data'], format="%d/%m/%Y", errors='coerce')
                    if df_temp_date['Data_dt'].isna().all() and not df_temp_date['Data'].isna().all():
                        df_temp_date['Data_dt'] = pd.to_datetime(df_temp_date['Data'], errors='coerce')
                    last_date_ons = df_temp_date['Data_dt'].max()
                    if pd.notna(last_date_ons):
                        default_date = last_date_ons.date()
            
            # Filtro de data que age sobre ambas as tabelas
            filtro_data = st.date_input("Filtro de Data (Compartilhado)", value=default_date, format="DD/MM/YYYY")
            
            col_tab1, col_tab2 = st.columns(2)
            
            with col_tab1:
                st.markdown("##### Energimp (Banco EqM)")
                if 'eqm_limitacoes' in st.session_state and st.session_state.eqm_limitacoes is not None:
                    df_eqm = st.session_state.eqm_limitacoes.copy()
                    df_eqm.columns = df_eqm.columns.str.lower()
                    
                    # Classificação por Código de Instalação
                    def classificar_instalacao(cod):
                        cod_str = str(cod).upper()
                        if "PPG" in cod_str:
                            return "Papagaios"
                        elif "MOR" in cod_str:
                            return "Morgado"
                        elif "BJS" in cod_str:
                            return "Bom Jardim"
                        elif "AGD" in cod_str:
                            return "Água Doce"
                        else:
                            return "Outros"
                    
                    df_eqm['complexo_filtro'] = df_eqm['cod_instalacao'].apply(classificar_instalacao)
                    
                    # Filtro na parte superior
                    complexos_eqm = ["Todos", "Papagaios", "Morgado", "Bom Jardim", "Água Doce", "Outros"]
                    complexo_eqm_sel = st.selectbox("Complexo (EqM)", options=complexos_eqm)
                    
                    # Filtrar pelo Complexo
                    if complexo_eqm_sel != "Todos":
                        df_eqm_filtrado = df_eqm[df_eqm['complexo_filtro'] == complexo_eqm_sel]
                    else:
                        df_eqm_filtrado = df_eqm
                    
                    # Filtrar pela Data
                    if 'data_hora' in df_eqm_filtrado.columns:
                        df_eqm_filtrado['data_hora'] = pd.to_datetime(df_eqm_filtrado['data_hora'])
                        df_eqm_filtrado = df_eqm_filtrado[df_eqm_filtrado['data_hora'].dt.date == filtro_data]
                    
                    # Exibir tabela detalhada com colunas customizadas
                    cols_display_eqm = {
                        'cod_evento': 'Cód. Evento',
                        'desc_num_evento': 'Núm. Evento',
                        'data_hora': 'Data/Hora',
                        'desc_registro': 'Descrição Registro'
                    }
                    cols_to_use = [c for c in cols_display_eqm.keys() if c in df_eqm_filtrado.columns]
                    df_eqm_display = df_eqm_filtrado[cols_to_use].rename(columns=cols_display_eqm)
                    
                    if 'Data/Hora' in df_eqm_display.columns:
                        df_eqm_display['Data/Hora'] = df_eqm_display['Data/Hora'].dt.strftime('%d/%m/%Y %H:%M:%S')
                        
                    st.dataframe(df_eqm_display.fillna(''), use_container_width=True, hide_index=True)
                    
                    # Tabela de Agregação abaixo da original
                    st.markdown("##### Resumo de Eventos Agrupados (EqM)")
                    if not df_eqm_filtrado.empty:
                        agg_dict = {
                            'desc_num_evento': 'first',
                            'complexo_filtro': 'first',
                            'data_hora': ['min', 'max']
                        }
                        if 'motivo' in df_eqm_filtrado.columns:
                            agg_dict['motivo'] = 'first'
                            
                        df_eqm_agg = df_eqm_filtrado.groupby('cod_evento').agg(agg_dict).reset_index()
                        
                        df_eqm_agg.columns = [
                            'cod_evento', 
                            'desc_num_evento', 
                            'complexo_filtro',
                            'data_hora_restricao', 
                            'data_hora_liberacao'
                        ] + (['motivo'] if 'motivo' in df_eqm_filtrado.columns else [])
                        
                        df_eqm_agg['data_hora_restricao'] = pd.to_datetime(df_eqm_agg['data_hora_restricao']).dt.strftime('%d/%m/%Y %H:%M:%S')
                        df_eqm_agg['data_hora_liberacao'] = pd.to_datetime(df_eqm_agg['data_hora_liberacao']).dt.strftime('%d/%m/%Y %H:%M:%S')
                        
                        cols_display_agg = {
                            'cod_evento': 'Cód. Evento',
                            'desc_num_evento': 'Núm. Evento',
                            'complexo_filtro': 'Complexo',
                            'data_hora_restricao': 'Data/Hora Restrição',
                            'data_hora_liberacao': 'Data/Hora Liberação',
                            'motivo': 'Motivo'
                        }
                        cols_agg_to_use = [c for c in cols_display_agg.keys() if c in df_eqm_agg.columns]
                        df_eqm_agg_display = df_eqm_agg[cols_agg_to_use].rename(columns=cols_display_agg)
                        
                        st.dataframe(df_eqm_agg_display.fillna(''), use_container_width=True, hide_index=True)
                    else:
                        st.info("Nenhum evento agrupado para os filtros selecionados.")
                else:
                    st.info("Nenhum dado do banco EqM disponível ou falha na conexão.")
                    if st.button("🔄 Carregar dados do Banco EqM"):
                        with st.spinner("Conectando ao banco EqM..."):
                            df_eqm = carregar_limitacoes_eqm()
                            if df_eqm is not None:
                                st.session_state.eqm_limitacoes = df_eqm
                                st.rerun()
                                
            with col_tab2:
                st.markdown("##### ONS (Aba de Restrições)")
                if 'ons_restricoes' in st.session_state and st.session_state.ons_restricoes is not None:
                    df_ons_rest = st.session_state.ons_restricoes.copy()
                    df_ons_rest.columns = df_ons_rest.columns.astype(str).str.replace('\n', ' ').str.strip()
                    
                    # Classificação de Complexos ONS
                    def mapear_usina_ons(row):
                        arq = str(row.get('Arquivo', '')).upper()
                        usina_name = str(row.get('Usina', '')).upper()
                        if "_20_" in arq or "PAPAGAIOS" in usina_name:
                            return "Papagaios"
                        elif "_42_" in arq or "AGUA DOCE" in usina_name or "ÁGUA DOCE" in usina_name:
                            return "Água Doce"
                        elif "_43_" in arq or "BOM JARDIM" in usina_name:
                            return "Bom Jardim"
                        else:
                            return "Outros"
                    
                    df_ons_rest['complexo_filtro'] = df_ons_rest.apply(mapear_usina_ons, axis=1)
                    
                    # Filtro na parte superior
                    complexos_ons_opts = ["Todos"] + sorted(df_ons_rest['complexo_filtro'].dropna().unique().tolist())
                    complexo_ons_sel = st.selectbox("Complexo (ONS)", options=complexos_ons_opts)
                    
                    # Filtrar pelo Complexo
                    if complexo_ons_sel != "Todos":
                        df_ons_filtrado = df_ons_rest[df_ons_rest['complexo_filtro'] == complexo_ons_sel]
                    else:
                        df_ons_filtrado = df_ons_rest
                    
                    # Filtrar pela Data
                    if 'Data' in df_ons_filtrado.columns:
                        df_ons_filtrado['Data_dt'] = pd.to_datetime(df_ons_filtrado['Data'], format="%d/%m/%Y", errors='coerce')
                        if df_ons_filtrado['Data_dt'].isna().all() and not df_ons_filtrado['Data'].isna().all():
                            df_ons_filtrado['Data_dt'] = pd.to_datetime(df_ons_filtrado['Data'], errors='coerce')
                        
                        df_ons_filtrado = df_ons_filtrado[df_ons_filtrado['Data_dt'].dt.date == filtro_data]
                    
                    # Exibir tabela detalhada com colunas customizadas
                    cols_display_ons = {
                        'Data': 'Data',
                        'Hora Inicial': 'Hora Inicial',
                        'Hora Final': 'Hora Final',
                        'Razão': 'Razão',
                        'Origem': 'Origem',
                        'Valor da Limitação (MW)': 'Valor da Limitação (MW)',
                        'Descrição': 'Descrição'
                    }
                    cols_ons_to_use = [c for c in cols_display_ons.keys() if c in df_ons_filtrado.columns]
                    df_ons_display = df_ons_filtrado[cols_ons_to_use].rename(columns=cols_display_ons)
                    
                    if 'Data' in df_ons_display.columns and 'Data_dt' in df_ons_filtrado.columns:
                        if pd.api.types.is_datetime64_any_dtype(df_ons_filtrado['Data']):
                            df_ons_display['Data'] = df_ons_filtrado['Data'].dt.strftime('%d/%m/%Y')
                            
                    st.dataframe(df_ons_display.fillna(''), use_container_width=True, hide_index=True)
                else:
                    st.info("Nenhum dado de restrições do ONS disponível. Certifique-se de carregar o ZIP do ONS Geral contendo a aba de Restrições.")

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
