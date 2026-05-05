# ⚡ Aplicação de Suporte à Operação

Aplicação web desenvolvida em **Python + Streamlit** para **automação das rotinas de Pós-Operação de usinas eólicas**, com foco em **conformidade regulatória, confiabilidade dos dados e eficiência operacional**.

O projeto centraliza análises críticas exigidas por **ONS, CCEE e SGTELEASST**, eliminando processos manuais e reduzindo riscos operacionais.

---

## 🎯 Objetivo do Projeto

- Automatizar análises operacionais recorrentes  
- Garantir **consistência entre dados SCADA e ONS**  
- Padronizar cálculos regulatórios  
- Aumentar produtividade e rastreabilidade  

---

## 📊 Funcionalidades Principais

A aplicação é composta por **quatro páginas independentes**, acessadas por menu lateral.

---

## 1️⃣ Análise SAGER 

**Descrição**
- Comparação automática de **Geração**, **Disponibilidade** e **Velocidade do Vento**
- Regra de consistência: **desvio ≤ 10%**
- Identificação de registros inconsistentes
- Exportação de resultados em Excel (3 abas)

### 🔁 Fluxo de Dados

```mermaid
flowchart TD
    A[Upload ZIP ONS] --> B[Leitura XLSX - Patamares]
    C[Upload CSV SCADA] --> D[Normalização e Agregação]
    B --> E[Base ONS]
    D --> F[Base SCADA]
    E --> G[Merge SCADA x ONS]
    F --> G
    G --> H[Cálculo de Desvios]
    H --> I[Classificação de Consistência]
    I --> J[Gráficos + Exportação Excel]
```

## 2️⃣ Disponibilidade Baseada em Energia

**Descrição**
- Cálculo de Disponibilidade Bruta e Disponibilidade Gerenciável

- Tratamento de perdas por Curtailment (PPC)

- Visões hierárquicas:

    - Portfólio

    - Regional

    - Complexo

    - Parque

- Períodos de análise:

    - Mensal

    - Trimestral

    - Acumulado (janela móvel de 13 meses)


### 🔁 Fluxo de Dados

```mermaid
flowchart TD
    A[Upload ZIP lost_power] --> B[Leitura CSV]
    B --> C[Limpeza e Normalização]
    C --> D[Agregação Inicial]
    D --> E[Cálculo de KPIs]
    E --> F[Disponibilidade Bruta]
    E --> G[Disponibilidade Gerenciável]
    F --> H[Visualizações]
    G --> H
    H --> I[Exportação Excel]
```

## 3️⃣ Análise SGTELEASST

**Descrição**

- Cálculo automático de:

    - TELEASST

    - FPTELEASST

- Janela móvel de 13 meses

- Geração de série temporal contínua (sem lacunas)

- Exportação em Excel para reporte regulatório

### 🔁 Fluxo de Dados

```mermaid
flowchart TD
    A[Upload XLSX Falhas] --> B[Leitura e Filtro]
    B --> C[Criação Série Mensal Completa]
    C --> D[Cálculo Janela Móvel 13 Meses]
    D --> E[Cálculo TELEASST]
    D --> F[Cálculo FPTELEASST]
    E --> G[Tabela de Indicadores]
    F --> G
    G --> H[Exportação Excel]
```

## 4️⃣ Análise SAGER V2

**Descrição**

- Versão aprimorada da análise SAGER com melhorias na:

    - Representação visual dos dados

    - Tratamento de casos extremos

    - Performance de processamento

    - Validação e confiabilidade dos cálculos

- Comparação automática de **Geração**, **Disponibilidade** e **Velocidade do Vento**

- Regra de consistência: **desvio ≤ 10%**

- Identificação de registros inconsistentes

- Exportação de resultados em Excel

## 🏗️ Arquitetura e Tecnologias

- Frontend: Streamlit

- Processamento: Pandas, NumPy

- Visualização: Plotly

- Entrada de Dados: ZIP, CSV, XLSX

- Execução: Local (sem dependência de APIs externas)

Arquitetura **modular**, orientada a **performance** e **manutenibilidade**.

## 📂 Estrutura do Projeto

```text
proj_suporte_operacao/
├── appweb.py                         # Ponto de entrada e navegação da aplicação
├── requirements.txt                  # Dependências do projeto
├── README.md                         # Documentação oficial
├── tests/                            # Dados de teste e análises
│   ├── preco_horario.csv
│   ├── CurvadePot/                   # Análises de Curva de Potência
│   │   └── curvadepotencia_ons.ipynb
│   ├── DispEnergia/                  # Análises de Disponibilidade
│   │   ├── analise_dispenergia-v1.ipynb
│   │   └── analise_dispenergia-v2.ipynb
│   ├── SAGER/                        # Análises SAGER
│   │   ├── analise_sager_v1.ipynb
│   │   └── analise_sager_v2.ipynb
│   └── SGTELEASST/                   # Análises SGTELEASST
│       └── analise_sgteleasst.ipynb
└── .app/
    ├── 1_📊_analise_sager.py
    ├── 2_⚡_analise_disp_energia.py
    ├── 3_🖥️_analise_sgteleasst.py
    └── 4_📊_analise_sager_v2.py
```

## ⚙️ Regras de Negócio (Resumo)

| Processo        | Regra          | Finalidade               |
| --------------- | -------------- | ------------------------ |
| SAGER           | \|Desvio\| ≤ 10% | Validação SCADA x ONS    |
| Disponibilidade | Meta ≥ 95%     | Gestão operacional       |
| SGTELEASST      | TELEASST ≥ 95% | Conformidade regulatória |



## 🚀 Instalação e Execução
**Pré-requisitos**

- Python 3.8+

- pip

**Instalação**

```bash
pip install -r requirements.txt
```

**Execução**

```bash
streamlit run appweb.py
```

Acesse no navegador:
👉 http://localhost:8501

## 📈 Benefícios

- ✅  Redução de erros manuais

- ⚡ Processamento rápido de grandes volumes de dados

- 📊 Indicadores claros e auditáveis

- 📄 Exportação padronizada para Excel

- 🔍 Rastreabilidade e confiabilidade


## 👤 Público-Alvo

- Analistas de Pós-Operação

- Coordenadores de Operação

- Gestores de Ativos Eólicos


## 🛠️ Evoluções Futuras

- Integração direta com API ONS

- Persistência em banco de dados corporativo

- Execuções automáticas (Power Automate / agendadores)

- Controle de acesso por perfil