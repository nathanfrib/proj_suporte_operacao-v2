"""
TRANSFORM — Baseado fielmente no código fornecido pelo usuário.
Apenas adaptado para remover dependência do Streamlit.
"""

import os
import pandas as pd
import numpy as np
import pyodbc
import warnings
from dotenv import load_dotenv

warnings.filterwarnings('ignore', category=UserWarning, module='pandas')

load_dotenv()

TIPOS_EXCLUIDOS_KPI = [
    'ANÁLISE > INTERVENÇÃO',
    'ANÁLISE > OCORRÊNCIA',
    'COG > DEFEITOS (INFRA COG-PERIFÉRICOS)',
    'COG > INFORMAÇÕES RELEVANTES',
]

COMPLEXO_MAP = {
    'QXB':      'Quixaba',
    'MOR':      'Morgado',
    'PPG':      'Papagaios',
    'AGD':      'Água Doce',
    'BJS':      'Bom Jardim',
    'ENERGIMP': 'ENERGIMP',
}


# ── Conexão ────────────────────────────────────────────────────────────────────

def _connect():
    conn_str = (
        f"DRIVER={os.environ['DB_DRIVER']};"
        f"SERVER={os.environ['DB_HOST']};"
        f"PORT={os.environ['DB_PORT']};"
        f"DATABASE={os.environ['DB_NAME']};"
        f"UID={os.environ['DB_USER']};"
        f"PWD={os.environ['DB_PASSWORD']}"
    )
    return pyodbc.connect(conn_str)


# ── Extração ───────────────────────────────────────────────────────────────────

def get_data():
    conn = _connect()

    df_evt = pd.read_sql('''
        SELECT * FROM "EQM_BI_ENERGIMP".bi_evento
        WHERE desc_evento_estado = 'Disponível'
          AND text_evento_tipo NOT LIKE '%PASSAGEM DE TURNO%'
    ''', conn)

    df_carac = pd.read_sql(
        'SELECT cod_evento, cod_carac, resposta FROM "EQM_BI_ENERGIMP".bi_evento_carac',
        conn
    )

    df_ativo = pd.read_sql(
        'SELECT cod_ativo, desc_familia, cod_area FROM "EQM_BI_ENERGIMP".bi_ativo',
        conn
    )

    df_hist = pd.read_sql('''
        WITH criador AS (
            SELECT DISTINCT ON (cod_evento)
                cod_evento,
                dthr_historico,
                cod_funcionario AS resp_criador,
                cod_equipe      AS equipe_resp_criador
            FROM "EQM_BI_ENERGIMP".bi_evento_hist
            WHERE desc_acao ILIKE '%COG CRIOU%'
            ORDER BY cod_evento, dthr_historico ASC
        ),

        ultima_disp AS (
            SELECT DISTINCT ON (cod_evento)
                cod_evento,
                dthr_historico,
                cod_funcionario AS resp_ultima_alteracao,
                cod_equipe      AS equipe_resp_ultima_alteracao
            FROM "EQM_BI_ENERGIMP".bi_evento_hist
            WHERE desc_acao ILIKE '%COG ALTEROU%'
            ORDER BY cod_evento, dthr_historico DESC
        )

        SELECT
            e.cod_evento,

            c.dthr_historico AS dthr_criacao,
            -- TURNO CRIADOR
            CASE
                WHEN EXTRACT(HOUR FROM c.dthr_historico) >= 6  AND EXTRACT(HOUR FROM c.dthr_historico) < 14 THEN 'Turno A'
                WHEN EXTRACT(HOUR FROM c.dthr_historico) >= 14 AND EXTRACT(HOUR FROM c.dthr_historico) < 22 THEN 'Turno B'
                ELSE 'Turno C'
            END AS turno_criador,
            f1.nome_funcionario AS nome_criador,
            c.equipe_resp_criador,

            COALESCE(u.dthr_historico, c.dthr_historico) AS dthr_fechamento,
            -- TURNO FECHADOR
            CASE
                WHEN EXTRACT(HOUR FROM COALESCE(u.dthr_historico, c.dthr_historico)) >= 6  
                AND EXTRACT(HOUR FROM COALESCE(u.dthr_historico, c.dthr_historico)) < 14 THEN 'Turno A'

                WHEN EXTRACT(HOUR FROM COALESCE(u.dthr_historico, c.dthr_historico)) >= 14 
                AND EXTRACT(HOUR FROM COALESCE(u.dthr_historico, c.dthr_historico)) < 22 THEN 'Turno B'

                ELSE 'Turno C'
            END AS turno_fechador,
            COALESCE(f2.nome_funcionario, f1.nome_funcionario) AS nome_ultima_alteracao,
            u.equipe_resp_ultima_alteracao

        FROM (
            SELECT DISTINCT cod_evento 
            FROM "EQM_BI_ENERGIMP".bi_evento_hist
        ) e

        LEFT JOIN criador c 
            ON e.cod_evento = c.cod_evento

        LEFT JOIN ultima_disp u 
            ON e.cod_evento = u.cod_evento

        LEFT JOIN "EQM_BI_ENERGIMP".bi_funcionario f1 
            ON c.resp_criador = f1.cod_funcionario

        LEFT JOIN "EQM_BI_ENERGIMP".bi_funcionario f2 
            ON u.resp_ultima_alteracao = f2.cod_funcionario

        ORDER BY e.cod_evento;
    ''', conn)

    df_hist['cod_evento'] = df_hist['cod_evento'].astype('int64')
    conn.close()
    return df_evt, df_carac, df_ativo, df_hist


# ── Transformação (fiel ao código base) ───────────────────────────────────────

def process_data(df_evt, df_carac, df_ativo, df_hist):
    if df_evt.empty:
        return pd.DataFrame()

    df_carac_piv = df_carac.pivot_table(
        index='cod_evento', columns='cod_carac',
        values='resposta', aggfunc='first'
    ).reset_index()

    df = df_evt.merge(df_carac_piv, on='cod_evento', how='left')
    df = df.merge(df_ativo, on='cod_ativo', how='left')

    df['Complexo'] = df['cod_area'].map(COMPLEXO_MAP).fillna('Outros')

    df = df.merge(
        df_hist[['cod_evento', 'nome_criador', 'dthr_criacao', 'turno_criador', 'nome_ultima_alteracao', 'dthr_fechamento', 'turno_fechador']],
        on='cod_evento', how='left'
    )
    val_ops = [
        'Alexandre Lima', 'Fabio Souza', 'Marcus Sousa', 'Francisco Wendel',
        'Isaac Lopes', 'Flávio Bezerra', 'Leonardo Silva', 'Samuel Silva',
        'Valério Ferreira', 'Felipe Santos', 'Railson Moreira'
    ]
    
    def map_operator(full_name):
        if pd.isna(full_name) or str(full_name).strip() == '':
            return 'Outros'
        
        first = str(full_name).strip().split(' ')[0].upper()
        
        for op in val_ops:
            op_first = op.strip().split(' ')[0].upper()
            if first == op_first:
                return op
        return 'Outros'

    df['Criador']  = df['nome_criador'].apply(map_operator)
    df['Fechador'] = df['nome_ultima_alteracao'].apply(map_operator)
    
    df = df.drop(columns=['nome_criador', 'nome_ultima_alteracao'], errors='ignore')
    df.rename(columns={
        'dthr_criacao': 'Data Criação',
        'dthr_fechamento': 'Data Fechamento',
        'turno_criador': 'Turno Criação',
        'turno_fechador': 'Turno Fechamento',
    }, inplace=True)

    for col in ['INICATV', 'FIMATV', 'INICIPRE', 'FIMPRESE', 'NATURZFALT',
                'RAP_IN_ATV', 'RAP_FIM_AT', 'RAP_IN_INS', 'RAP_FIM_IN', 'RAP_NAT_FT']:
        if col not in df.columns:
            df[col] = np.nan

    df = df.rename(columns={
        'INICATV':    'WIND_INICATV',
        'FIMATV':     'WIND_FIMATV',
        'INICIPRE':   'WIND_INICIPRE',
        'FIMPRESE':   'WIND_FIMPRESE',
        'NATURZFALT': 'WIND_Natureza',
        'RAP_IN_ATV': 'BOP_IN_ATV',
        'RAP_FIM_AT': 'BOP_FIM_AT',
        'RAP_IN_INS': 'BOP_IN_INS',
        'RAP_FIM_IN': 'BOP_FIM_IN',
        'RAP_NAT_FT': 'BOP_Natureza',
    })

    for dt_col in ['WIND_INICATV', 'WIND_FIMATV', 'WIND_INICIPRE', 'WIND_FIMPRESE',
                   'BOP_IN_ATV', 'BOP_FIM_AT', 'BOP_IN_INS', 'BOP_FIM_IN']:
        df[dt_col] = pd.to_datetime(df[dt_col], errors='coerce', dayfirst=True)

    df['data_inicio'] = pd.to_datetime(
        df['data_inicio'].astype(str) + ' ' + df['hora_inicio'].astype(str), errors='coerce'
    )
    df['data_fim'] = pd.to_datetime(
        df['data_fim'].astype(str) + ' ' + df['hora_fim'].astype(str), errors='coerce'
    )
    df['is_open'] = df['data_fim'].isna()

    meses = {1:'jan', 2:'fev', 3:'mar', 4:'abr', 5:'mai', 6:'jun', 
             7:'jul', 8:'ago', 9:'set', 10:'out', 11:'nov', 12:'dez'}
    # Cria a coluna de Ano/Mês a partir da data de início
    df['Ano_Mes'] = df['data_inicio'].dt.month.map(meses).astype(str) + '/' + df['data_inicio'].dt.year.astype(str).str.replace('\.0', '', regex=True)
    # Criamos também o Sort_Date pra ordenar corretamente
    df['mes_str'] = df['data_inicio'].dt.strftime('%Y-%m')

    df['Duracao_horas'] = round((df['data_fim'] - df['data_inicio']).dt.total_seconds() / 3600.0, 2)

    evt_tipo = df['text_evento_tipo'].str.upper().fillna('')

    # Flag 1
    c1_wtg = df['desc_localizacao'].str.contains('WTG', case=False, na=False)
    c1_tipo_wtg = evt_tipo.isin([
        'GERAÇÃO > INTERVENÇÃO > SISTÊMICA (BOP) > SEM DESLIGAMENTO',
        'GERAÇÃO > INTERVENÇÃO > SISTÊMICA (BOP) > COM DESLIGAMENTO',
        'GERAÇÃO > OCORRÊNCIA > BOP > COM DESLIGAMENTO',
        'GERAÇÃO > OCORRÊNCIA > BOP > SEM DESLIGAMENTO',
    ])
    c1_tipo_bop = evt_tipo.isin([
        'GERAÇÃO > INTERVENÇÃO > WTG > COM DESLIGAMENTO',
        'GERAÇÃO > INTERVENÇÃO > WTG > SEM DESLIGAMENTO',
        'GERAÇÃO > OCORRÊNCIA > WTG > COM DESLIGAMENTO',
        'GERAÇÃO > OCORRÊNCIA > WTG > SEM DESLIGAMENTO',
        'GERAÇÃO > OCORRÊNCIA > LIMITAÇÃO DE POTÊNCIA WTG',
    ])
    df['EquipamentoDivergeTipoWTGBOP_1'] = np.where(
        (c1_wtg & c1_tipo_wtg) | (~c1_wtg & c1_tipo_bop), True, False
    )

    # Flag 2
    desc_resumo  = df['desc_resumo'].str.lower().fillna('')
    desc_familia = df['desc_familia'].str.upper().fillna('')
    valid_familias = [
        'DISJUNTOR', 'LINHA DE TRANSMISSÃO', 'LINHA DE TRANSMISSÃO 138KV',
        'LINHA DE TRANSMISSÃO 69KV', 'PARQUE EÓLICO', 'REDE MÉDIA TENSÃO',
        'SUBESTAÇÃO', 'TRANSFORMADOR', 'UNIDADE GERADORA', 'USINA',
    ]
    df['DesligamentoAutDivergeEquip_2'] = np.where(
        desc_resumo.str.contains('desligamento automático') & ~desc_familia.isin(valid_familias),
        True, False
    )

    # Flag 3
    df['Causa_Nao_Preenchida'] = df['desc_causa_pai'].isna() & df['desc_causa'].isna()

    # Flag 4a — Atenção
    atencao_a = (
        (evt_tipo == 'GERAÇÃO > OCORRÊNCIA > WTG > COM DESLIGAMENTO') &
        (df['WIND_Natureza'] == 'FUGITIVA') &
        (df['WIND_INICATV'].isna() | df['WIND_FIMATV'].isna())
    )
    atencao_b = (
        (evt_tipo == 'GERAÇÃO > OCORRÊNCIA > WTG > COM DESLIGAMENTO') &
        (df['WIND_Natureza'] == 'PERMANENTE') &
        (df['WIND_INICIPRE'].isna() | df['WIND_FIMPRESE'].isna())
    )
    atencao_c = (
        (evt_tipo == 'GERAÇÃO > OCORRÊNCIA > BOP > COM DESLIGAMENTO') &
        (df['BOP_Natureza'] == 'PERMANENTE') &
        (df['BOP_IN_ATV'].isna() | df['BOP_FIM_AT'].isna() |
         df['BOP_IN_INS'].isna() | df['BOP_FIM_IN'].isna())
    )
    df['Atendimento_Atencao'] = atencao_a | atencao_b | atencao_c

    # Flag 4b — Divergente
    cond_wind_fugitiva = (
        (evt_tipo == 'GERAÇÃO > OCORRÊNCIA > WTG > COM DESLIGAMENTO') &
        (df['WIND_Natureza'] == 'FUGITIVA') &
        (df['WIND_INICATV'].isna() | df['WIND_FIMATV'].isna())
    )
    
    cond_wind_permanente = (
        (evt_tipo == 'GERAÇÃO > OCORRÊNCIA > WTG > COM DESLIGAMENTO') &
        (df['WIND_Natureza'] == 'PERMANENTE') &
        (df['WIND_INICIPRE'].isna() | df['WIND_FIMPRESE'].isna())
    )
    
    cond_bop_permanente = (
        (evt_tipo == 'GERAÇÃO > OCORRÊNCIA > BOP > COM DESLIGAMENTO') &
        (df['BOP_Natureza'] == 'PERMANENTE') &
        (df['BOP_IN_ATV'].isna() | df['BOP_FIM_AT'].isna() |
         df['BOP_IN_INS'].isna() | df['BOP_FIM_IN'].isna())
    )
    
    df['Inspecao_Atendimento_nao_informado'] = cond_wind_fugitiva | cond_wind_permanente | cond_bop_permanente

    # Flag 5 - Duração negativa 
    d1 = (df['WIND_FIMPRESE'] - df['WIND_INICIPRE']).dt.total_seconds() < 0
    d2 = (df['WIND_FIMATV']   - df['WIND_INICATV']).dt.total_seconds()  < 0
    d3 = (df['BOP_FIM_IN']    - df['BOP_IN_INS']).dt.total_seconds()    < 0
    d4 = (df['BOP_FIM_AT']    - df['BOP_IN_ATV']).dt.total_seconds()    < 0
    df['Duracao_negativa_atendimento'] = d1 | d2 | d3 | d4

    # Flag 6 - Data subevento diverge
    if 'cod_evento_pai' in df.columns:
        cod_evento_pai_int = pd.to_numeric(df['cod_evento_pai'], errors='coerce').astype('Int64')
    else:
        cod_evento_pai_int = pd.Series([pd.NA]*len(df), dtype='Int64')
        
    cod_evento_int = pd.to_numeric(df['cod_evento'], errors='coerce').astype('Int64')
    
    pai_inicio_map = dict(zip(cod_evento_int, df['data_inicio']))
    pai_fim_map = dict(zip(cod_evento_int, df['data_fim']))
    
    df['Início Evento Principal'] = cod_evento_pai_int.map(pai_inicio_map)
    df['Fim Evento Principal'] = cod_evento_pai_int.map(pai_fim_map)

    eh_tipo_valido = (evt_tipo == 'GERAÇÃO > CONTROLE DE POTÊNCIA ATIVA') | (evt_tipo.str.contains('COM DESLIGAMENTO'))
    
    minutos_apos_fim_pai = (df['data_inicio'] - df['Fim Evento Principal']).dt.total_seconds() / 60
    minutos_antes_inicio_pai = (df['Início Evento Principal'] - df['data_inicio']).dt.total_seconds() / 60

    is_blank_pai = cod_evento_pai_int.isna()
    is_blank_inicio = df['Início Evento Principal'].isna()
    is_blank_fim = df['Fim Evento Principal'].isna()

    exclusao = ~eh_tipo_valido | is_blank_pai | is_blank_inicio | is_blank_fim
    diverge = (minutos_apos_fim_pai > 60) | (minutos_antes_inicio_pai > 60)

    df['DivergeDataSubvento'] = np.where(exclusao, False, diverge)

    # Tipo_Erro (concatenação baseada no modelo DAX)
    _D2 = df['DesligamentoAutDivergeEquip_2']
    _W1 = df['EquipamentoDivergeTipoWTGBOP_1']
    _I  = df['Inspecao_Atendimento_nao_informado']
    _C  = df['Causa_Nao_Preenchida']
    _N  = df['Duracao_negativa_atendimento']
    _DS = df['DivergeDataSubvento']
    _A  = df['Atendimento_Atencao']
    
    _qualquer_div = _D2 | _W1 | _I | _C | _N | _DS

    s_ativo = np.where(_D2 | _W1, "Ativo/Tipo divergente, ", "")
    s_atend = np.where(_I, "Atendimento não informado, ", "")
    s_causa = np.where(_C, "Causa não preenchida, ", "")
    s_durac = np.where(_N, "Duração negativa, ", "")
    s_diver = np.where(_DS, "Data subevento diverge, ", "")
    
    concat_erros = pd.Series(s_ativo, index=df.index) + s_atend + s_causa + s_durac + s_diver
    concat_erros = concat_erros.str.rstrip(", ")

    df['Tipo_Erro'] = np.where(
        df['is_open'],
        "Evento p/ Atenção",
        np.where(
            concat_erros != "", 
            concat_erros, 
            np.where(_A & ~_qualquer_div, "Evento p/ Atenção", "Sem Erro")
        )
    )

    df['Tipo_Ocorr_Interv'] = np.where(
        df['text_evento_tipo'].str.contains('OCORRÊNCIA', na=False, case=False), 'Ocorrência',
        np.where(
            df['text_evento_tipo'].str.contains('INTERVENÇÃO', na=False, case=False), 'Intervenção',
            'Outros'
        )
    )

    df['subtipo'] = np.where(
        df['desc_localizacao'].str.contains('WTG', case=False, na=False), 'WTG', 'BOP'
    )

    # Exclua eventos divergentes onde complexo = "ENERGIMP"
    #divergentes_mask = ~df['Tipo_Erro'].isin(['Sem Erro', 'Evento p/ Atenção'])
    #df = df[~((df['Complexo'] == 'ENERGIMP') & divergentes_mask)]

    return df


# ── Helpers de negócio ─────────────────────────────────────────────────────────

def filter_for_kpi(df: pd.DataFrame) -> pd.DataFrame:
    return df[~df['text_evento_tipo'].isin(TIPOS_EXCLUIDOS_KPI)].copy()


def build_operator_table(df: pd.DataFrame) -> pd.DataFrame:
    df_div = filter_for_kpi(df)
    df_div['data_inicio'] = pd.to_datetime(df_div['data_inicio'], errors='coerce', format='%Y-%m-%d %H:%M')
    df_div['data_fim'] = pd.to_datetime(df_div['data_fim'], errors='coerce', format='%Y-%m-%d %H:%M')
    df_div = df_div[
        ~df_div['Tipo_Erro'].isin(['Sem Erro', 'Evento p/ Atenção'])
    ][['cod_evento', 'Criador', 'Fechador', 'data_inicio', 'data_fim']].copy()

    if df_div.empty:
        return pd.DataFrame(columns=['NomeOperador', 'Qtd_Eventos_Divergentes', 'data_inicio', 'data_fim'])

    linhas = []
    for _, row in df_div.iterrows():
        operadores = list({row['Criador'], row['Fechador']} - {'Desconhecido'})
        for op in operadores:
            linhas.append({
                'NomeOperador': op,
                'cod_evento':   row['cod_evento'],
                'data_inicio':  row['data_inicio'],
                'data_fim':     row['data_fim']
            })

    df_op = pd.DataFrame(linhas)
    return (
        df_op.groupby('NomeOperador')
        .agg(Qtd_Eventos_Divergentes=('cod_evento', 'nunique'),
             data_inicio=('data_inicio', 'min'),
             data_fim=('data_fim', 'max'))
        .reset_index()
        .sort_values('Qtd_Eventos_Divergentes', ascending=False)
    )
