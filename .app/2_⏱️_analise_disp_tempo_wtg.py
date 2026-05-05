import pandas as pd
import numpy as np
import os
import io
import pyodbc
import streamlit as st
import calendar
from dotenv import load_dotenv
import openpyxl

load_dotenv()

from streamlit_echarts import st_echarts, JsCode
from theme import COLORS, apply_custom_styles

def grafico_disponibilidade_echarts(df_viz):
    option = {
        "title": {"show": False},
        "tooltip": {"trigger": "axis"},
        "legend": {
            "data": ["Disponibilidade", "Disponibilidade Acumulada"],
            "bottom": 0
        },
        "xAxis": {
            "type": "category",
            "data": df_viz["Mês_Label"].tolist()
        },
        "yAxis": {
            "type": "value",
            "min": 80,
            "max": 105
        },
        "series": [
            {
                "name": "Disponibilidade",
                "type": "bar",
                "itemStyle": {"color": COLORS[2]},
                "label": {
                    "show": True,
                    "position": "top",
                    "formatter": JsCode(
                        """
                        function(params){
                            return params.value > 1 ? params.value + '%' : '';
                        }
                        """)
                },
                "data": df_viz["Disponibilidade"].round(2).tolist()
            },
            {
                "name": "Disponibilidade Acumulada",
                "type": "bar",
                "itemStyle": {"color": COLORS[0]},
                "label": {
                    "show": True,
                    "position": "top",
                    "formatter": JsCode(
                        """
                        function(params){
                            return params.value > 1 ? params.value + '%' : '';
                        }
                        """)
                },
                "data": df_viz["Disponibilidade Acumulada"].round(2).tolist()
            }
        ]
    }

    st_echarts(option, height="500px")
    
def grafico_composicao_echarts(df_calculo, sel_causas, sel_complexos, sel_parques):

    df = df_calculo.copy()

    if sel_complexos:
        df = df[df['Complexo'].isin(sel_complexos)]
    if sel_parques:
        df = df[df['Parque'].isin(sel_parques)]

    total_periodo = df.groupby('dt_mes')['Horas_Totais_Possiveis'].sum().reset_index()
    indisp = df.groupby(['dt_mes', 'Causa_nova_cor'])['HorasIndispConsideradas'].sum().reset_index()

    df_plot = indisp.merge(total_periodo, on='dt_mes')
    df_plot['%'] = (df_plot['HorasIndispConsideradas'] / df_plot['Horas_Totais_Possiveis']) * 100
    df_plot['Mês_Label'] = df_plot['dt_mes'].dt.strftime('%b/%y')

    df_plot = df_plot[df_plot['Causa_nova_cor'].isin(sel_causas)]

    meses = (
    df_plot[['dt_mes', 'Mês_Label']]
    .drop_duplicates()
    .sort_values('dt_mes')
    )

    meses_label = meses['Mês_Label'].tolist()

    # Criar séries empilhadas
    series = []
    causas = df_plot['Causa_nova_cor'].unique()

    for causa in causas:
        data = []
        for mes in meses_label:
            valor = df_plot[(df_plot['Mês_Label'] == mes) & (df_plot['Causa_nova_cor'] == causa)]['%']
            data.append(round(valor.values[0], 2) if len(valor) > 0 else 0)

        series.append({
            "name": causa,
            "type": "bar",
            "stack": "total",
            "label": {
                "show": True,
                "position": "inside",  # dentro da barra
                "formatter": JsCode(
                        """
                        function(params){
                            return params.value > 1 ? params.value + '%' : '';
                        }
                        """)
            },
            "data": data
        })
    option = {
        "color": COLORS,
        "title": {"show": False},
        "tooltip": {"trigger": "axis", "axisPointer": {"type": "shadow"}},
        "legend": {"bottom": 0},
        "xAxis": {
            "type": "value",
        },
        "yAxis": {
            "type": "category",
            "data": meses_label[::-1]
        },
        "series": series
    }

    st_echarts(option, height="500px")

def grafico_pie_indisponibilidade(df_base, sel_causas, sel_complexos, sel_parques):

    df = df_base.copy()

    # -------------------------
    # FILTROS
    # -------------------------
    if sel_complexos:
        df = df[df['Complexo'].isin(sel_complexos)]
    if sel_parques:
        df = df[df['Parque'].isin(sel_parques)]
    if sel_causas:
        df = df[df['Causa_nova_cor'].isin(sel_causas)]

    # -------------------------
    # AGRUPAMENTO (ACUMULADO)
    # -------------------------
    df_plot = (
        df.groupby('Causa_nova_cor')['HorasIndispConsideradas']
        .sum()
        .reset_index()
        .sort_values('HorasIndispConsideradas', ascending=False)
    )

    # Top N (evita poluição)
    top_n = 6
    df_top = df_plot.head(top_n)
    
    if len(df_plot) > top_n:
        outros = pd.DataFrame({
            'Causa_nova_cor': ['Outros'],
            'HorasIndispConsideradas': [df_plot.iloc[top_n:]['HorasIndispConsideradas'].sum()]
        })
        df_top = pd.concat([df_top, outros], ignore_index=True)

    # -------------------------
    # DADOS PARA O ECHARTS
    # -------------------------
    data = [
        {
            "value": round(row['HorasIndispConsideradas'], 2),
            "name": row['Causa_nova_cor']
        }
        for _, row in df_top.iterrows()
    ]

    total = df_top['HorasIndispConsideradas'].sum()

    # -------------------------
    # OPTION
    # -------------------------
    option = {
        "color": COLORS,
        "tooltip": {
            "trigger": "item",
            "formatter": JsCode("""
                function(params){
                    let perc = params.percent.toFixed(1);
                    let val = params.value.toFixed(1);
                    return params.name + '<br/>' + val + ' h (' + perc + '%)';
                }
            """)
        },
        "series": [
            {
                "name": "Indisponibilidade",
                "type": "pie",
                "radius": ["40%", "70%"],
                "center": ["50%", "65%"],
                "startAngle": 90,
                "label": {
                    "show": True,
                    "formatter": JsCode("""
                        function(params){
                            return params.name + '\\n' + params.percent.toFixed(1) + '%';
                        }
                    """)
                },
                "data": data
            }
        ],
        "graphic": [
            {
                "show": False,
                "type": "text",
                "left": "center",
                "top": "55%",
                "style": {
                    "text": f"{round(total,1)} h",
                    "textAlign": "center",
                    "fill": "#333",
                    "fontSize": 14
                }
            }
        ]
    }

    st_echarts(option, height="500px")

# INICIO DA APLICAÇÃO

def consultaEQM(Q1):
    """ Função para realizar consultas no banco de dados EQM BI Energimp."""
    
    DRIVER_NAME = '{PostgreSQL Unicode(x64)}' 
    SERVER_NAME = os.getenv('DB_HOST')
    DATABASE_NAME = os.getenv('DB_NAME')
    UID = os.getenv('DB_USER')
    PWD = os.getenv('DB_PASSWORD')

    # 3. Construção da string de conexão (connection string)
    connection_string = f'DRIVER={DRIVER_NAME};SERVER={SERVER_NAME};DATABASE={DATABASE_NAME};UID={UID};PWD={PWD}'

    conn = pyodbc.connect(connection_string)
    
    resultado = pd.read_sql(Q1, conn)
    
    df = pd.DataFrame(resultado)
    
    colunas = list(df.columns)
    
    if len(df) == 0:
        print('Consulta retornou sem resultados.')
    else:
        df.columns = colunas
        print('Consulta ok.')
    
    conn.close()
    return df

def consultaEventosWTGAbertos(tipo, ano, sub = False):
    t1 = f"'{ano}-01-01'"
        
    txt = """select\
      A.cod_evento\
    , A.desc_num_evento\
    , B.cod_instalacao\
    , B.desc_localizacao\
    , A.desc_evento\
    , A.desc_causa\
    , A.data_inicio\
    , A.hora_inicio\
    , A.data_fim\
    , A.hora_fim\
    from "EQM_BI_ENERGIMP".bi_evento A \
    left join "EQM_BI_ENERGIMP".bi_ativo B \
    on A.cod_ativo = B.cod_ativo """ \
    + f"""where A.text_evento_tipo = 'GERAÇÃO > {tipo} > WTG > COM DESLIGAMENTO' and desc_evento_estado = 'Disponível'""" \
    + f"""and (A.data_fim >= {t1} or A.data_fim is null) """

    # Pega apenas subeventos, se sub = True
    if sub:
        txt = txt + " and principal = 'Não' "
    
    txt = txt + """order by data_inicio asc"""

    df = consultaEQM(txt)
    
    return df.assign(tipo_evento=tipo)

def trataResEQM1(ResEQM, t_inicial = None, t_final = None):
    """ Função para tratar o DataFrame retornado pela consultaEQM e gerar o DataFrame no periodo de análise.
        Parâmetros:
            ResEQM: DataFrame retornado pela consultaEQM.
            t_inicial: Data de início da análise (formato datetime). Se None, usa a data mínima do DataFrame.
            t_final: Data de fim da análise (formato datetime). Se None, usa a data máxima do DataFrame.
        Retorna:
            DataFrame com a análise dos eventos no período especificado.
    """
    
    ResEQM['Parque'] = ResEQM['cod_instalacao'].str[-3:]
    ResEQM['Maq'] = ResEQM['cod_instalacao'].str[-3:] + '-' + ResEQM['desc_localizacao'].str[-2:]

    ResEQM = ResEQM.merge(Pq_Maq[['Parque', 'Complexo']], on = 'Parque', how = 'left', validate = 'm:1')

    ResEQM['ts_inicio'] = pd.to_datetime(ResEQM['data_inicio'].astype(str) + ' ' + ResEQM['hora_inicio'])

    ResEQM.loc[(ResEQM['data_fim'].isnull()) & (ResEQM['hora_fim'] == "00:00:00"), 'hora_fim'] = None
    
    ResEQM.loc[~(ResEQM['data_fim'].isnull()), 'ts_fim'] = pd.to_datetime(ResEQM['data_fim'].astype(str) + ' ' + ResEQM['hora_fim'])
    ResEQM.loc[(ResEQM['data_fim'].isnull()), 'ts_fim'] = None

    if t_inicial == None:
        t_inicial = ResEQM['ts_inicio'].min()

    if t_final == None:
        t_final = ResEQM['ts_fim'].max()

    print(f'Definido tempo de análise entre {t_inicial.date()} e {t_final.date()}')
    
    ResEQM.loc[(ResEQM['ts_inicio'] >= t_final) | (ResEQM['ts_fim'] <= t_inicial), 'Filtro1'] = 'ForaPeriodo'
    ResEQM.loc[~((ResEQM['ts_inicio'] >= t_final) | (ResEQM['ts_fim'] <= t_inicial)), 'Filtro1'] = 'DentroPeriodo'

    colunas = ['desc_num_evento', 'Maq', 'Parque', 'Complexo', 'desc_evento', 'desc_causa', 'ts_inicio', 'ts_fim', 'tipo_evento']
    
    An1 = ResEQM[ResEQM['Filtro1'] == "DentroPeriodo"][colunas].copy()
    
    An1['ts_inicio_analise'] = t_inicial
    An1['ts_fim_analise'] = t_final
    
    cond1 = An1['ts_inicio'] > An1['ts_inicio_analise']
    cond2 = An1['ts_fim'] > An1['ts_fim_analise']
    
    An1.loc[cond1 & cond2, 'DuracaoEvento'] = An1['ts_fim_analise'] - An1['ts_inicio']
    An1.loc[cond1 & ~cond2, 'DuracaoEvento'] = An1['ts_fim'] - An1['ts_inicio']
    An1.loc[~cond1 & cond2, 'DuracaoEvento'] = An1['ts_fim_analise'] - An1['ts_inicio_analise']
    An1.loc[~cond1 & ~cond2, 'DuracaoEvento'] = An1['ts_fim'] - An1['ts_inicio_analise']
    
    An1.loc[((An1['ts_fim'].isna()) & cond1), 'DuracaoEvento'] = An1['ts_fim_analise'] - An1['ts_inicio']
    An1.loc[((An1['ts_fim'].isna()) & ~cond1), 'DuracaoEvento'] = An1['ts_fim_analise'] - An1['ts_inicio_analise']

    An1['Horas'] = An1['DuracaoEvento']/pd.Timedelta(hours = 1)

    cond3= An1['ts_fim'].isna()
    cond4= An1['ts_fim'] > An1['ts_fim_analise']

    An1.loc[(cond3 | cond4), 'StatusOcorrPeriodo'] = 'Aberta'
    An1.loc[~(cond3 | cond4), 'StatusOcorrPeriodo'] = 'Fechada'

    An1.loc[cond3, 'StatusOcorr'] = 'Aberta'
    An1.loc[~cond3, 'StatusOcorr'] = 'Fechada'

    return An1

def construir_base_parques():
    Parques = ['AMP', 'AQB', 'BJS', 'BUR', 'CAJ', 'CAS', 'CBO', 'COQ', 'CRA', 'MOR', 'PUL', 'QXB', 'RDO', 'SAL', 'STO']
    Qtd_Maqs = ['15', '20', '20', '20', '20', '4', '7', '18', '20', '19', '20', '17', '20', '20', '2']
    Complexo = ['AGD', 'AGD', 'BJS', 'PPG', 'PPG', 'AGD', 'AGD', 'PPG', 'AGD', 'MOR', 'BJS', 'QXB', 'BJS', 'AGD', 'BJS']
    Regional = ['Água Doce', 'Água Doce', 'Bom Jardim', 'Ceará', 'Ceará', 'Água Doce', 'Água Doce',
                'Ceará','Água Doce', 'Ceará', 'Bom Jardim', 'Ceará', 'Bom Jardim', 'Água Doce', 'Bom Jardim']

    Pq_Maq = pd.DataFrame({
        'Parque': Parques,
        'Qtd_Maq': Qtd_Maqs,
        'Complexo': Complexo,
        'Regional': Regional
    })

    Pq_Maq['Qtd_Maq'] = Pq_Maq['Qtd_Maq'].astype(int)
    Pq_Maq['Portifolio'] = 'Energimp'

    return Pq_Maq

def eventos_atencao(df):
    ativo_errado = ~df['desc_localizacao'].str.contains('WTG')
    abertos = df['data_fim'].isnull()
    return df.loc[ativo_errado], df.loc[abertos]

def carregar_eventos(ano_referencia):
    ConsEQM_o = consultaEventosWTGAbertos('OCORRÊNCIA', ano=ano_referencia)
    ConsEQM_o_ativoerrado, ConsEQM_o_abertos = eventos_atencao(ConsEQM_o)

    ConsEQM_i = consultaEventosWTGAbertos('INTERVENÇÃO', ano=ano_referencia)
    ConsEQM_i_ativoerrado, ConsEQM_i_abertos = eventos_atencao(ConsEQM_i)

    print(f"{len(ConsEQM_o_ativoerrado)} eventos de Ocorrência com Ativo Incorreto:")
    print(f"{len(ConsEQM_o_abertos)} eventos de Ocorrência Abertos:")
    print(f"{len(ConsEQM_i_ativoerrado)} eventos de Intervenção com Ativo Incorreto:")
    print(f"{len(ConsEQM_i_abertos)} eventos de Intervenção Abertos:")

    return ConsEQM_o, ConsEQM_i

def processar_loop_mensal(ConsEQM_o, ConsEQM_i, ano_referencia, mes_referencia):

    INI = pd.Timestamp(f'{ano_referencia}-01-01')

    nova_base = pd.DataFrame()
    base_calculo = pd.DataFrame()

    for i in range(1, mes_referencia):

        t_inicial = INI.replace(month=i)

        if i == 12:
            t_final = pd.Timestamp(f'{ano_referencia+1}-01-01')
        else:
            t_final = INI.replace(month=i+1)

        eventos_wtg = pd.concat([
            trataResEQM1(ConsEQM_o, t_inicial, t_final),
            trataResEQM1(ConsEQM_i, t_inicial, t_final)
        ], ignore_index=True)

        eventos_wtg['start'] = eventos_wtg['ts_inicio_analise']
        eventos_wtg.loc[eventos_wtg['ts_inicio'] > eventos_wtg['ts_inicio_analise'], 'start'] = eventos_wtg.loc[eventos_wtg['ts_inicio'] > eventos_wtg['ts_inicio_analise'], 'ts_inicio']
        
        eventos_wtg['end'] = eventos_wtg['ts_fim_analise']
        eventos_wtg.loc[eventos_wtg['ts_fim'] < eventos_wtg['ts_fim_analise'], 'end'] = eventos_wtg.loc[eventos_wtg['ts_fim'] < eventos_wtg['ts_fim_analise'], 'ts_fim']

        eventos_wtg['flag_parada_nt'] = False
        eventos_wtg.loc[(eventos_wtg['desc_evento'].str.contains('Parada Aeroger', na=False) | eventos_wtg['desc_evento'].str.contains('Realizar o retorno', na=False) | eventos_wtg['desc_evento'].str.contains('Realizar retorno', na=False)), 'flag_parada_nt'] = True

        eventos_wtg['adjusted_start'] = eventos_wtg['start']
        eventos_wtg['adjusted_end'] = eventos_wtg['end']
        eventos_wtg['adjusted_start_2'] = eventos_wtg['start']
        eventos_wtg['adjusted_end_2'] = eventos_wtg['end']

        eventos_wtg['adj_flag'] = False
        eventos_wtg['adj_flag_2'] = False

        eventos_wtg['intersects_nt'] = False
        eventos_wtg['intersects_nt_post_adj'] = False

        eventos_wtg['evento_nt'] = None

        COLS = eventos_wtg.columns.to_list()

        start_col = COLS.index('start')
        end_col = COLS.index('end')
        adj_start_col = COLS.index('adjusted_start')
        adj_end_col = COLS.index('adjusted_end')
        adj_flag_col = COLS.index('adj_flag')
        evento_nt_col = COLS.index('evento_nt')
        cod_evento_col = COLS.index('desc_num_evento')
        adj_start_col2 = COLS.index('adjusted_start_2')
        adj_end_col2 = COLS.index('adjusted_end_2')
        adj_flag_col2 = COLS.index('adj_flag_2')

        for wtg in eventos_wtg['Maq'].drop_duplicates():
            df_wtg_ref = eventos_wtg[eventos_wtg['Maq'] == wtg].sort_values(['start', 'end']).copy()

            df_nt = df_wtg_ref[df_wtg_ref['flag_parada_nt']]

            if not df_nt.empty:
                df_concat = pd.DataFrame()

                for k in range(len(df_nt)):
                    START_NT_REF = df_nt.iloc[k,start_col]
                    END_NT_REF = df_nt.iloc[k,end_col]

                    EVENT = df_nt.iloc[k,cod_evento_col]

                    df_wtg_ref.loc[(df_wtg_ref['end'] >= START_NT_REF) & (df_wtg_ref['start'] <= END_NT_REF), 'intersects_nt'] = True
                    df_wtg_ref.loc[(df_wtg_ref['end'] >= START_NT_REF) & (df_wtg_ref['start'] <= END_NT_REF), 'intersects_nt_post_adj'] = True
                    df_wtg_ref.loc[(df_wtg_ref['end'] >= START_NT_REF) & (df_wtg_ref['start'] <= END_NT_REF), 'evento_nt'] = EVENT

                    #df1 = df_wtg_ref.loc[(df_wtg_ref['intersects_nt']) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] < START_NT_REF) & (df_wtg_ref['end'] < END_NT_REF)]
                    #df1['adjusted_end'] = df1['adjusted_end'].clip(upper=START_NT_REF)

                    #df_wtg_ref.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] < START_NT_REF) & (df_wtg_ref['end'] < END_NT_REF), 'adjusted_end'].clip(upper=START_NT_REF, inplace=True)
                    df_wtg_ref.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] < START_NT_REF) & (df_wtg_ref['end'] < END_NT_REF), 'adjusted_end'] = df_wtg_ref.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] < START_NT_REF) & (df_wtg_ref['end'] < END_NT_REF), 'adjusted_end'].clip(upper=START_NT_REF)
                    df_wtg_ref.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] < START_NT_REF) & (df_wtg_ref['end'] < END_NT_REF), 'adj_flag'] = True
                    #df_wtg_ref.loc[(df_wtg_ref['intersects_nt']) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] < START_NT_REF) & (df_wtg_ref['end'] < END_NT_REF), 'evento_nt'] = EVENT
                    df_wtg_ref.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] < START_NT_REF) & (df_wtg_ref['end'] < END_NT_REF), 'intersects_nt_post_adj'] = False
                    
                    #df1 = df_wtg_ref.loc[(df_wtg_ref['intersects_nt']) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] > START_NT_REF) & (df_wtg_ref['end'] > END_NT_REF)]
                    #df1['adjusted_start'] = df1['adjusted_end'].clip(lower=END_NT_REF)
                    #df_wtg_ref.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] > START_NT_REF) & (df_wtg_ref['end'] > END_NT_REF), 'adjusted_start'].clip(lower=END_NT_REF, inplace=True)
                    df_wtg_ref.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] > START_NT_REF) & (df_wtg_ref['end'] > END_NT_REF), 'adjusted_start'] = df_wtg_ref.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] > START_NT_REF) & (df_wtg_ref['end'] > END_NT_REF), 'adjusted_start'].clip(lower=END_NT_REF)
                    df_wtg_ref.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] > START_NT_REF) & (df_wtg_ref['end'] > END_NT_REF), 'adj_flag'] = True
                    #df_wtg_ref.loc[(df_wtg_ref['intersects_nt']) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] > START_NT_REF) & (df_wtg_ref['end'] > END_NT_REF), 'evento_nt'] = EVENT
                    df_wtg_ref.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] > START_NT_REF) & (df_wtg_ref['end'] > END_NT_REF), 'intersects_nt_post_adj'] = False

                    df_temp = df_wtg_ref.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_wtg_ref['start'] < START_NT_REF) & (df_wtg_ref['end'] > END_NT_REF)]

                    if not df_temp.empty:
                        print(wtg, t_inicial)

                        df_temp_before = df_temp.copy()
                        df_temp_after = df_temp.copy()

                        df_temp_before.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_temp_before['start'] < START_NT_REF) & (df_temp_before['end'] > END_NT_REF), 'adjusted_end'] = START_NT_REF
                        df_temp_before.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_temp_before['start'] < START_NT_REF) & (df_temp_before['end'] > END_NT_REF), 'adj_flag'] = True
                        #df_temp_before.loc[(df_temp_before['intersects_nt']) & ~(df_wtg_ref['flag_parada_nt']) & (df_temp_before['start'] < START_NT_REF) & (df_temp_before['end'] > END_NT_REF), 'evento_nt'] = EVENT
                        df_temp_before.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_temp_before['start'] < START_NT_REF) & (df_temp_before['end'] > END_NT_REF), 'intersects_nt_post_adj'] = False
                        #display(df_temp_before)

                        df_temp_after.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_temp_after['start'] < START_NT_REF) & (df_temp_after['end'] > END_NT_REF), 'adjusted_start'] = END_NT_REF
                        df_temp_after.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_temp_after['start'] < START_NT_REF) & (df_temp_after['end'] > END_NT_REF), 'adj_flag'] = True
                        #df_temp_after.loc[(df_temp_after['intersects_nt']) & ~(df_wtg_ref['flag_parada_nt']) & (df_temp_after['start'] < START_NT_REF) & (df_temp_after['end'] > END_NT_REF), 'evento_nt'] = EVENT
                        df_temp_after.loc[(df_wtg_ref['evento_nt'] == EVENT) & ~(df_wtg_ref['flag_parada_nt']) & (df_temp_after['start'] < START_NT_REF) & (df_temp_after['end'] > END_NT_REF), 'intersects_nt_post_adj'] = False
                        #display(df_temp_after)

                        df_concat = pd.concat([df_concat, df_temp_before, df_temp_after], ignore_index=True)

                df_wtg = pd.concat([df_wtg_ref[~df_wtg_ref['intersects_nt_post_adj']], df_concat], ignore_index=True)
                #display(df_wtg_ref)
                #display(df_wtg)
            else:
                df_wtg = df_wtg_ref[~df_wtg_ref['intersects_nt_post_adj']].copy()

            df_wtg['adjusted_start_2'] = df_wtg['adjusted_start']
            df_wtg['adjusted_end_2'] = df_wtg['adjusted_end']
            df_wtg['adj_flag_2'] = df_wtg['adj_flag']
            df_wtg.sort_values(['adjusted_start_2', 'adjusted_end_2'], inplace=True)
            
            for j in range(len(df_wtg)-1):
                if df_wtg.iloc[j,adj_end_col2] > df_wtg.iloc[j+1,adj_start_col2]:
                    df_wtg.iloc[j+1,adj_flag_col2] = True
                    if df_wtg.iloc[j,adj_end_col2] <= df_wtg.iloc[j+1,adj_end_col2]:
                        df_wtg.iloc[j+1,adj_start_col2] = df_wtg.iloc[j,adj_end_col2]
                    else:
                        df_wtg.iloc[j+1,adj_end_col2] = df_wtg.iloc[j,adj_end_col2]
                        df_wtg.iloc[j+1,adj_start_col2] = df_wtg.iloc[j,adj_end_col2]
            
            nova_base = pd.concat([nova_base, df_wtg_ref], ignore_index=True)
            base_calculo = pd.concat([base_calculo, df_wtg], ignore_index=True)

    base_calculo['TempoIndispConsiderado'] = base_calculo['adjusted_end_2'] - base_calculo['adjusted_start_2']
    base_calculo['HorasIndispConsideradas'] = base_calculo['TempoIndispConsiderado']/pd.Timedelta(hours=1)

    return base_calculo, nova_base

def aplicar_tratamento_final(base_calculo, nova_base, ano_referencia):

    nova_base_parada = nova_base.loc[(nova_base['desc_evento'].str.contains('Parada Aeroger', na=False)) | (nova_base['desc_evento'].str.contains('Realizar o retorno', na=False))].copy()
    base_calculo_selecionada = base_calculo.loc[:, base_calculo.columns.difference(['TempoIndispConsiderado', 'HorasIndispConsideradas'])]

    base_calculo_final = pd.concat([base_calculo_selecionada, nova_base_parada], ignore_index=True)

    base_calculo_final = base_calculo_final.loc[
        ~(base_calculo_final['Maq'].str.contains('OL') |
          base_calculo_final['Maq'].str.contains('MOR-G'))
    ]

    # Colunas adicionais
    base_calculo_final['DiasIndispConsideradas'] = base_calculo_final['adjusted_end_2'] - base_calculo_final['adjusted_start_2']
    base_calculo_final['HorasIndispConsideradas'] = base_calculo_final['DiasIndispConsideradas']/pd.Timedelta(hours=1)

    base_calculo_final = base_calculo_final[['desc_num_evento', 'Maq', 'Parque', 'Complexo', 'desc_evento', 'desc_causa', 'ts_inicio', 'ts_fim', 'tipo_evento', 'ts_inicio_analise', 'ts_fim_analise', \
                        'DuracaoEvento', 'Horas', 'StatusOcorrPeriodo', 'StatusOcorr', 'start', 'end', 'flag_parada_nt', 'adjusted_start', 'adjusted_end', 'adjusted_start_2', \
                        'adjusted_end_2', 'adj_flag', 'adj_flag_2', 'intersects_nt', 'intersects_nt_post_adj', 'evento_nt',  'DiasIndispConsideradas', 'HorasIndispConsideradas']]

    base_calculo_final['C/S_parada'] = np.where(
        (base_calculo_final['desc_evento'].str.contains('Parada Aeroger', case=False, na=False)) | (base_calculo_final['desc_evento'].str.contains('Realizar o retorno', case=False, na=False)),
        'Com Parada NT',
        'Sem Parada NT'
    )

    base_calculo_final['Mês'] = base_calculo_final['ts_inicio_analise'].dt.strftime('%m/%Y')

    # -------------------------
    # CONDIÇÕES
    # -------------------------

    cond_nt = (
        (base_calculo_final['desc_evento'].str.contains('Parada Aeroger', case=False, na=False)) | (base_calculo_final['desc_evento'].str.contains('Realizar o retorno', case=False, na=False))
    )

    cond_blade = (
        base_calculo_final['desc_evento'].str.contains('Reparo de Blade', case=False, na=False) |
        base_calculo_final['desc_evento'].str.contains('Reparo de Pá', case=False, na=False) |
        base_calculo_final['desc_causa'].str.contains('Blade', case=False, na=False)
    )

    cond_outros = (
        ((base_calculo_final['Maq'] == 'QXB-07') &
         (base_calculo_final['Mês'].isin(['05/2025','06/2025','07/2025']))) |

        ((base_calculo_final['Maq'] == 'BUR-08') &
         (base_calculo_final['desc_causa'] == 'Ocorrência Yaw'))
    )

    cond_lim_tecnicas = (
        (
            (base_calculo_final['desc_causa'].isin(['Ocorrência Conversor', 'Ocorrência Gerador'])) &
            (base_calculo_final['Mês'].isin(['01/2025', '02/2025'])) &
            (base_calculo_final['Complexo'].isin(['PPG', 'MOR']))
        )
        |
        (
            base_calculo_final['desc_evento'].str.contains(
                'FALHA NO GERADOR|FALHA DE GERADOR',
                case=False,
                na=False
            )
        )
    )   

    cond_corretiva = (
        (base_calculo_final['tipo_evento'] == 'OCORRÊNCIA') |
        (base_calculo_final['desc_causa'].str.contains('Ocorrência', case=False, na=False)) |
        (base_calculo_final['desc_causa'] == 'Corretiva Programada')
    )

    cond_parada_tecnica = (
        (base_calculo_final['desc_evento'].str.contains('Parada Aeroger', case=False, na=False)) | (base_calculo_final['desc_evento'].str.contains('Realizar o retorno', case=False, na=False))
    )

    cond_outros_causa = base_calculo_final['desc_causa'] == 'Outros'

    # -------------------------
    # CLASSIFICAÇÃO FINAL
    # -------------------------

    base_calculo_final['Causa_nova_cor'] = np.select(
        [
            cond_nt,
            cond_blade,
            cond_outros,
            cond_lim_tecnicas,
            cond_corretiva,
            cond_parada_tecnica,
            cond_outros_causa
        ],
        [
            'Limitações e consequências técnicas',
            'Blade',
            'Outros',
            'Limitações e consequências técnicas',
            'Corretivas (ocorrências + corretivas programadas)',
            'Limitações e consequências técnicas',
            'Outros'
        ],
        default='Preventiva'
    )

    return base_calculo_final


def calcular_indicadores_disponibilidade(df_eventos, df_parques):
    """
    Calcula a disponibilidade mensal e acumulada baseada nas horas de indisponibilidade.
    """
    # 1. Preparação da base de tempo
    df = df_eventos.copy()
    df['dt_mes'] = pd.to_datetime(df['Mês'], format='%m/%Y')
    
    # 2. Agrupamento das horas de indisponibilidade por Mês, Complexo e Parque
    # Incluímos Causa_nova_cor para permitir o filtro dinâmico depois
    colunas_agrupamento = ['dt_mes', 'Complexo', 'Parque', 'Causa_nova_cor']
    print(df['HorasIndispConsideradas'])
    
    df_indisp = df.groupby(colunas_agrupamento)['HorasIndispConsideradas'].sum().reset_index()

    # 3. Cálculo das Horas Totais do Período (Calendário)
    # Precisamos saber quantas horas o parque "deveria" ter operado
    def get_horas_mes(data):
        dias_no_mes = calendar.monthrange(data.year, data.month)[1]
        return dias_no_mes * 24

    df_indisp['Horas_Calendario_Mes'] = df_indisp['dt_mes'].apply(get_horas_mes)
    
    # Cruzamos com a base de parques para pegar a Qtd_Maq
    df_indisp = df_indisp.merge(df_parques[['Parque', 'Qtd_Maq']], on='Parque', how='left')
    
    # Horas Totais Possíveis = Horas do Mês * Quantidade de Máquinas
    df_indisp['Horas_Totais_Possiveis'] = df_indisp['Horas_Calendario_Mes'] * df_indisp['Qtd_Maq']

    return df_indisp

def gerar_df_visualizacao(df_calculo, filtros_causa, filtros_complexo, filtros_parque):
    """
    Filtra os dados e calcula os % de disponibilidade final.
    """
    df = df_calculo.copy()
    
    # Aplicação dos filtros selecionados no Streamlit
    if filtros_causa:
        df = df[df['Causa_nova_cor'].isin(filtros_causa)]
    if filtros_complexo:
        df = df[df['Complexo'].isin(filtros_complexo)]
    if filtros_parque:
        df = df[df['Parque'].isin(filtros_parque)]

    # Agrupamento Mensal Final
    mensal = df.groupby('dt_mes').agg({
        'HorasIndispConsideradas': 'sum',
        'Horas_Totais_Possiveis': 'sum'
    }).reset_index().sort_values('dt_mes')

    # Cálculo da Disponibilidade Mensal
    mensal['Disponibilidade'] = (1 - (mensal['HorasIndispConsideradas'] / mensal['Horas_Totais_Possiveis'])) * 100

    # Cálculo Acumulado
    mensal['Indisp_Acum'] = mensal['HorasIndispConsideradas'].cumsum()
    mensal['Horas_Totais_Acum'] = mensal['Horas_Totais_Possiveis'].cumsum()
    mensal['Disponibilidade Acumulada'] = (1 - (mensal['Indisp_Acum'] / mensal['Horas_Totais_Acum'])) * 100
    
    # Formatação para o gráfico
    mensal['Mês_Label'] = mensal['dt_mes'].dt.strftime('%b/%y')
    
    return mensal

if __name__ == "__main__":
    st.set_page_config(page_title="Rotina - Disponibilidade no Tempo (WTG)", page_icon="⏱️", layout="wide")
    apply_custom_styles()
    st.title("Rotina - Disponibilidade no Tempo (WTG)")

    # --- SIDEBAR ---
    ano_ref = st.sidebar.selectbox("Ano de Referência", options=[2024, 2025, 2026], index=2)
    mes_ref = st.sidebar.selectbox("Mês de Referência", options=list(range(1,13)), index=2)
    geracao_relatorio = st.sidebar.button("🚀 Gerar/Atualizar Base de Dados")

    # --- LÓGICA DE CARREGAMENTO ÚNICO ---
    if geracao_relatorio:
        Pq_Maq = construir_base_parques()
        with st.spinner("Consultando banco de dados..."):
            # Carrega tudo sem filtros de causa ainda
            ConsEQM_o, ConsEQM_i = carregar_eventos(ano_referencia=ano_ref)
            base_calculo, _ = processar_loop_mensal(ConsEQM_o, ConsEQM_i, ano_ref, mes_ref + 1)
            base_calculo_final = aplicar_tratamento_final(base_calculo, _, ano_ref)
            
            # Salva no session_state
            st.session_state.df_base_kpi = calcular_indicadores_disponibilidade(base_calculo_final, Pq_Maq)
            st.session_state.base_bruta = base_calculo_final
            st.success("Dados carregados com sucesso!")

    # --- INTERFACE DE FILTROS (Só aparece se houver dados) ---
    if 'df_base_kpi' in st.session_state:
        df_base = st.session_state.df_base_kpi

        st.sidebar.markdown("---")
        st.sidebar.header("Filtros Dinâmicos")
        
        lista_causas = sorted(df_base['Causa_nova_cor'].unique())
        sel_causas = st.sidebar.multiselect("Causas de Indisponibilidade", options=lista_causas, default=lista_causas)
        
        lista_complexos = sorted(df_base['Complexo'].unique())
        sel_complexos = st.sidebar.multiselect("Complexos", options=lista_complexos, default=lista_complexos)
        
        lista_parques = sorted(df_base[df_base['Complexo'].isin(sel_complexos)]['Parque'].unique()) if sel_complexos else sorted(df_base['Parque'].unique())
        sel_parques = st.sidebar.multiselect("Parques", options=lista_parques, default=lista_parques)

        # --- PROCESSAMENTO FILTRADO ---
        df_viz = gerar_df_visualizacao(df_base, sel_causas, sel_complexos, sel_parques)

        st.subheader("Mensal vs Acumulado")        
        grafico_disponibilidade_echarts(df_viz)
        
        st.subheader("Indisponibilidade acumulada por Causa e Mês")
        grafico_composicao_echarts(df_base, sel_causas, sel_complexos, sel_parques)
        
        st.subheader("Indisponibilidade acumulada por Causa")
        grafico_pie_indisponibilidade(
            st.session_state.base_bruta,
            sel_causas,
            sel_complexos,
            sel_parques
        )
                    
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df_viz.to_excel(writer, index=False, sheet_name='Disponibilidade')
            st.session_state.base_bruta.to_excel(writer, index=False, sheet_name='Base_Calculo')
            
        output.seek(0)
        st.session_state.excel_data = output.getvalue()
        
        st.download_button(
            label="📥 Baixar Disponibilidade Consolidada",
            data=st.session_state.excel_data,
            file_name=f'Disp_Consolidada_Tempo_{(mes_ref-1):02}_{ano_ref:02}.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    else:
        st.info("Clique em 'Gerar Relatório' para carregar os dados do banco.")
