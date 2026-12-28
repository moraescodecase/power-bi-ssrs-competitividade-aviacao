# Inteligência Competitiva no Setor Aéreo Brasileiro (Dados Públicos ANAC): Data Mart SQL Server, Relatório Paginado SSRS e Dashboard + Storytelling no Power BI

![Power BI](https://img.shields.io/badge/Microsoft_Power_BI-Star_Schema_%26_DAX-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)
![SSRS](https://img.shields.io/badge/SSRS-Relat%C3%B3rio_Paginado_(.rdl)-0078D4?style=for-the-badge&logo=microsoft&logoColor=white)
![SQL Server](https://img.shields.io/badge/SQL_Server-Data_Mart_Avia%C3%A7%C3%A3o-CC2927?style=for-the-badge&logo=microsoftsqlserver&logoColor=white)
![ANAC](https://img.shields.io/badge/Dados_P%C3%BAblicos-ANAC_(Jan--Mai_2024)-16A34A?style=for-the-badge)

> Plataforma ponta a ponta de **Business Intelligence e Inteligência Competitiva para Aviação Comercial** construída sobre **mais de 83 MB de microdados reais de tarifas aéreas domésticas, assentos comercializados e aeródromos públicos da ANAC (Jan–Mai/2024)**, integrando **SQL Server (`DW_XPTO_Aviacao`)**, **SSRS (`.rdl`)** para exportação operacional granular de rotas e **Power BI (`.pbix`/`.pbit`)** com modelagem Estrela, medidas **DAX** e **Data Storytelling estratégico**.

---

## Arquivos Essenciais do Projeto

Os arquivos de código-fonte do projeto estão nas pastas `powerbi/`, `ssrs/`, `sql/`, `scripts/` e `tests/`; os arquivos `.html` em `src/` são apenas a fonte da documentação em PDF. Os scripts de `scripts/` e `tests/` foram escritos para a estrutura de pastas original e devem ser executados a partir da raiz do repositório, ajustando os caminhos se necessário.

| Arquivo | O que é |
| :--- | :--- |
| [`powerbi/Relatorio_Competitividade_Aviacao.pbix`](powerbi/Relatorio_Competitividade_Aviacao.pbix) | Dashboard Power BI completo, com os dados carregados (abas Panorama e Storytelling). |
| [`powerbi/Template_Competitividade_Aviacao.pbit`](powerbi/Template_Competitividade_Aviacao.pbit) | Template do mesmo relatório, sem dados, para recarregar a partir das suas pastas. |
| [`ssrs/Relatorio_Competitividade_Rotas.rdl`](ssrs/Relatorio_Competitividade_Rotas.rdl) | Relatório paginado SSRS por empresa, aeroporto de origem e de destino. |
| [`sql/01_setup_dw_aviacao.sql`](sql/01_setup_dw_aviacao.sql) | Criação do banco `DW_XPTO_Aviacao` e das tabelas dimensão e fato. |
| [`sql/02_consultas_datasets_ssrs.sql`](sql/02_consultas_datasets_ssrs.sql) | Consultas T-SQL dos datasets do relatório SSRS, prontas para testar no SSMS. |
| [`scripts/01_extrair_e_carregar_sql.ps1`](scripts/01_extrair_e_carregar_sql.ps1) | Carga em lote dos CSVs da ANAC no SQL Server (`SqlBulkCopy`). |
| [`scripts/02_gerar_visuais_conceituais.ps1 … 05_gerar_evidencias_sql_e_metricas.ps1`](scripts/02_gerar_visuais_conceituais.ps1) | Scripts que geram os visuais conceituais, o `.rdl`, o template `.pbit` e as evidências. |
| [`tests/`](tests/) | Testes de cada etapa (carga SQL, visuais, SSRS, medidas DAX e arquivo `.pbix`). |
| [`dados/`](dados/) | Microdados públicos da ANAC (jan–mai/2024), cadastro de aeródromos e de empresas aéreas. |

---

## Sumário

1. [Cenário de Negócio e Arquitetura Bimodal de BI](#1-cenário-de-negócio-e-arquitetura-bimodal-de-bi)
2. [Pipeline de Dados, Modelo Estrela e Engenharia DAX (Didático)](#2-pipeline-de-dados-modelo-estrela-e-engenharia-dax-didático)
3. [Design Orientado a Personas (CEO, Diretor Comercial e Operação)](#3-design-orientado-a-personas-ceo-diretor-comercial-e-operação)
4. [Benchmarking Estratégico com Storytelling (Caso Azul Linhas Aéreas)](#4-benchmarking-estratégico-com-storytelling-caso-azul-linhas-aéreas)
5. [Galeria Visual da Solução (SSRS + Power BI)](#5-galeria-visual-da-solução-ssrs--power-bi)
6. [Estrutura do Repositório](#6-estrutura-do-repositório)
7. [Como Executar e Reproduzir o Ambiente Completo](#7-como-executar-e-reproduzir-o-ambiente-completo)
8. [Documentação Técnica Completa em PDF](#8-documentação-técnica-completa-em-pdf)
9. [Competências Demonstradas](#9-competências-demonstradas)

---

## 1. Cenário de Negócio e Arquitetura Bimodal de BI

Uma companhia aérea entrante (*XPTO Aviação Ltda.*) precisa mapear a dinâmica competitiva do mercado doméstico brasileiro nos cinco primeiros meses de 2024 antes de definir sua malha e política tarifária. As necessidades analíticas da empresa dividem-se em **dois modos complementares de consumo**:

1. **Consumo Operacional e Exportação Granular (Equipe Comercial → SSRS Paginado)**:
   - Listagem exata rota a rota (*Companhia × Aeroporto de Origem × Aeroporto de Destino*) com filtros multivalorados e exportação paginada limpa para planilhas de precificação (*Revenue Management*).
2. **Consumo Executivo e Descoberta Estratégica (CEO & Diretoria → Power BI In-Memory)**:
   - Consolidação dos 5 meses históricos (`202401.CSV` a `202405.CSV`), visão instantânea de *Market Share*, evolução mensal de faturamento/clientes, tarifa média ponderada e análise de posicionamento competitivo.

```mermaid
flowchart LR
    subgraph Dados["Microdados Públicos ANAC (~84 MB)"]
        CSV["Tarifas Domésticas<br/>202401.CSV .. 202405.CSV"]
        AERO["AerodromosPublicos.csv<br/>(Códigos OACI, Município, UF, Lat/Long)"]
        EMP["Empesas Aéreas.xlsx<br/>(Sigla ICAO → Razão Social)"]
    end

    subgraph CamadaSQL["Trilha Operacional (SQL Server + SSRS)"]
        ETL_PS["01_extrair_e_carregar_sql.ps1<br/>+ 01_setup_dw_aviacao.sql"]
        SQLDW[("DW_XPTO_Aviacao<br/>Fato_Tarifas_202405<br/>Dim_Aerodromos | Dim_Empresas")]
        SSRS["Relatorio_Competitividade_Rotas.rdl<br/>Filtros OACI + Portal SSRS"]
        ETL_PS --> SQLDW --> SSRS
    end

    subgraph CamadaPBI["Trilha Executiva (Power Query + Power BI)"]
        PQ["Power Query (M)<br/>Unificação Fato_ (Jan–Mai)<br/>e Padronização Dimensao_"]
        STAR[("Modelo Estrela VertiPaq<br/>+ Dimensao_Calendario (DAX)")]
        DASH["Relatorio_Competitividade_Aviacao.pbix<br/>Página 1: Panorama Competitivo<br/>Página 2: Storytelling Estratégico"]
        PQ --> STAR --> DASH
    end

    CSV & AERO & EMP --> ETL_PS
    CSV & AERO & EMP --> PQ
```

---

## 2. Pipeline de Dados, Modelo Estrela e Engenharia DAX (Didático)

### 2.1. Modelagem Estrela no Power BI com Relacionamentos Ativos e Inativos (*Role-Playing Aeródromos*)
Cada registro tarifário da ANAC possui **dois códigos OACI de aeródromo** (`ORIGEM` e `DESTINO`), além da sigla da companhia (`EMPRESA`) e do período (`ANO`, `MES`):
- As tabelas são organizadas com prefixos semânticos claros (`Fato_Tarifas` e `Dimensao_Empresas`, `Dimensao_Aerodromos`, `Dimensao_Calendario` gerada em DAX).
- Como o motor tabular VertiPaq permite apenas **um relacionamento ativo** entre duas tabelas físicas (evitando ambiguidade de propagação de filtro), a modelagem conecta `Dimensao_Aerodromos` de forma estruturada (ou desdobra origem/destino) garantindo filtragem exata de UF e nome de aeroporto sem perda de registros (tratamento defensivo com `COALESCE` para códigos OACI regionais).

### 2.2. Cálculo Correto de Receita e Tarifa Média Ponderada (Evitando Média de Médias)
Nos microdados da ANAC, cada linha informa uma `TARIFA` praticada e a quantidade de `ASSENTOS` comercializados naquele patamar tarifário:
- **Valor Faturado da Linha**: $\text{Faturamento} = \sum (\text{TARIFA} \times \text{ASSENTOS})$ via `SUMX`, nunca multiplicando soma de tarifas por soma de assentos!
- **Quantidade de Clientes**: $\sum \text{ASSENTOS}$.
- **Tarifa Média Ponderada (*Yield por Assento*)**: `DIVIDE([Valor Faturado], [Quantidade de Clientes], 0)`. Uma média aritmética simples `AVERAGE(TARIFA)` daria o mesmo peso a uma tarifa promocional com 200 assentos vendidos e a uma tarifa cheia de última hora com 1 único assento vendido — distorcendo completamente a análise competitiva.

---

## 3. Design Orientado a Personas (CEO, Diretor Comercial e Operação)

| Persona | Pergunta Decisória | Visual Projetado e Justificativa Técnica |
| :--- | :--- | :--- |
| **CEO** | *"Qual o tamanho total do mercado e quem domina o faturamento?"* | **Big Numbers (Cards KPI)** com variação mensal + **Gráfico de Barras / Participação de Market Share** por companhia aérea para leitura executiva em menos de 5 segundos. |
| **Diretor Comercial** | *"O faturamento está acompanhando o crescimento de passageiros ao longo dos meses?"* | **Gráfico de Linhas / Combinação Temporal (Jan–Mai/2024)** revelando o descolamento entre volume de assentos e receita quando ocorrem guerras tarifárias. |
| **Equipe Comercial** | *"Quais rotas específicas (UF/Aeroporto Origem → Destino) geram maior receita por empresa?"* | **Matriz Detalhada no Power BI** com formatação condicional + **Relatório Paginado SSRS (`Relatorio_Competitividade_Rotas.rdl`)** publicado para filtragem e exportação integral. |

---

## 4. Benchmarking Estratégico com Storytelling (Caso Azul Linhas Aéreas)

A segunda página do relatório Power BI aplica o framework de **Data Storytelling (*Abertura → Desafio → Análise → Resolução*)** analisando a persona competitiva da **AZUL (`AZU`)**:
1. **Abertura**: entre janeiro e maio de 2024, o mercado doméstico movimenta dezenas de milhões de passageiros concentrados entre três grandes *players* (LATAM, GOL e AZUL).
2. **Desafio (O Paradoxo de Maio/2024)**: em maio, cortes agressivos de tarifa nos troncos saturados (como a ponte aérea e capitais principais) comprimem a receita média do setor mesmo com disputa intensa por ocupação.
3. **Análise**: o benchmarking da **AZUL** comprova que a sustentação de *yield* (tarifa média superior à média das rivais diretas) vem da **capilaridade regional e baixa sobreposição direta em rotas secundárias**, protegendo margens contra guerras de preço predatórias.
4. **Resolução Recomendada para a XPTO**: evitar entrada frontal por guerra de preços em troncos saturados; priorizar **rotas regionais subatendidas e conexões *hub-and-spoke* de alta rentabilidade unitária**.

---

## 5. Galeria Visual da Solução (SSRS + Power BI)

| Dashboard Executivo Power BI — Panorama do Setor | Modelo Estrela no Power BI Desktop |
| :---: | :---: |
| ![Panorama Power BI](prints/p4_01_pbi_panorama.jpg) | ![Modelo Estrela](prints/p4_02_pbi_modelo_estrela.png) |

| Storytelling Estratégico — Benchmarking Competitivo | Relatório Paginado SSRS — Visão Granular por Rota |
| :---: | :---: |
| ![Storytelling Azul](prints/p5_01_pbi_storytelling_azul.jpg) | ![SSRS Renderizado](prints/p3_02_ssrs_render_pagina1.png) |

---

## 6. Estrutura do Repositório

```text
power-bi-ssrs-competitividade-aviacao/
├── README.md                                                     # Documentação completa da arquitetura BI, DAX e Storytelling
├── assets/                                                       # Logotipos e ativos visuais utilizados nos relatórios
├── dados/
│   ├── 202401.CSV .. 202405.CSV                                  # Microdados públicos mensais de tarifas e assentos da ANAC
│   ├── AerodromosPublicos.csv                                    # Cadastro oficial ANAC de aeródromos públicos (OACI, UF, coordenadas)
│   └── Empesas Aéreas.xlsx                                       # Tabela dimensão de companhias aéreas
├── docs/
│   └── Estudo_Competitividade_Setor_Aereo_PowerBI_SSRS.pdf       # Documento técnico completo (EDA, personas, SQL, SSRS, Power BI e Storytelling)
├── powerbi/
│   ├── Relatorio_Competitividade_Aviacao.pbix                    # Dashboard completo com dados carregados (Panorama + Storytelling)
│   └── Template_Competitividade_Aviacao.pbit                     # Template parametrizado Power BI
├── prints/                                                       # Gráficos conceituais de EDA e capturas reais do SQL, SSRS e Power BI
├── scripts/
│   ├── 01_extrair_e_carregar_sql.ps1                             # Pipeline PowerShell de carga em lote (SqlBulkCopy) para o SQL Server
│   ├── 02_gerar_visuais_conceituais.ps1                          # Gera os gráficos conceituais de EDA (histograma, Pareto, dispersão)
│   ├── 03_gerar_e_publicar_ssrs.ps1                              # Gera o relatório .rdl e o publica no servidor SSRS
│   ├── 04_construir_template_pbit.ps1                            # Constrói o template Power BI (.pbit) com as duas páginas
│   ├── 04b_ajustes_finais_pbix.ps1                               # Ajustes finos de layout e filtros no .pbix
│   └── 05_gerar_evidencias_sql_e_metricas.ps1                    # Gera as evidências de importação SQL e as métricas
├── sql/
│   ├── 01_setup_dw_aviacao.sql                                   # DDL de criação do Data Mart DW_XPTO_Aviacao
│   └── 02_consultas_datasets_ssrs.sql                            # Consultas T-SQL dos datasets do relatório SSRS
├── src/
│   └── relatorio_competitividade_aviacao.html                    # Código-fonte HTML da documentação técnica
├── ssrs/
│   └── Relatorio_Competitividade_Rotas.rdl                       # Relatório paginado SSRS parametrizado por Empresa e Aeroportos OACI
└── tests/
    ├── test_01_carga_sql.ps1                                     # Valida a carga das tabelas no SQL Server
    ├── test_02_visuais_conceituais.ps1                           # Valida os gráficos conceituais gerados
    ├── test_03_ssrs.ps1                                          # Valida o relatório publicado no SSRS
    ├── test_04_medidas_dax.ps1                                   # Valida as medidas DAX do modelo
    └── test_04_pbix.ps1                                          # Valida a estrutura do arquivo .pbix
```

---

## 7. Como Executar e Reproduzir o Ambiente Completo

### Opção A — Explorar Diretamente no Power BI Desktop (Imediato)
1. Abra [`powerbi/Relatorio_Competitividade_Aviacao.pbix`](powerbi/Relatorio_Competitividade_Aviacao.pbix) no **Power BI Desktop** — o modelo VertiPaq já contém os dados comprimidos em memória prontos para navegação interativa nas abas **Panorama Competitivo** e **Storytelling Estratégico**.
2. Caso atualize as fontes no Power Query, aponte a pasta base para o diretório local [`dados/`](dados/).

### Opção B — Provisionar o Data Mart SQL Server e o Relatório SSRS
1. Execute [`sql/01_setup_dw_aviacao.sql`](sql/01_setup_dw_aviacao.sql) em sua instância **SQL Server 2019+** (garantindo que o diretório de dados `C:\MSSQL_Data` exista).
2. Execute [`scripts/01_extrair_e_carregar_sql.ps1`](scripts/01_extrair_e_carregar_sql.ps1) em PowerShell para popular `Dim_Empresas_Aereas`, `Dim_Aerodromos_Publicos` e `Fato_Tarifas_202405` via `SqlBulkCopy`.
3. Publique [`ssrs/Relatorio_Competitividade_Rotas.rdl`](ssrs/Relatorio_Competitividade_Rotas.rdl) no **Portal Web do SSRS** conectado ao banco `DW_XPTO_Aviacao`.

---

## 8. Documentação Técnica Completa em PDF

- 📄 [**Estudo_Competitividade_Setor_Aereo_PowerBI_SSRS.pdf**](docs/Estudo_Competitividade_Setor_Aereo_PowerBI_SSRS.pdf) — Estudo completo abordando fundamentos de EDA (Histograma, Pareto, Dispersão), matriz de visualizações por persona executiva, engenharia SQL/SSRS, modelagem estrela/DAX no Power BI e narrativa estratégica de mercado.

---

## 9. Competências Demonstradas

- Arquitetura integrada de BI combinando **SQL Server**, **SSRS Paginado** e **Power BI**.
- Processamento e modelagem dimensional de **grandes volumes de Dados Abertos reais (ANAC, +83 MB)** via Power Query, T-SQL e `SqlBulkCopy`.
- Engenharia de métricas **DAX** ponderadas (`SUMX`, `DIVIDE`, inteligência temporal) e design guiado por personas executivas.
- **Data Storytelling estratégico** aplicado a análise de *Market Share*, *Pricing/Yield* e posicionamento competitivo.

---

### Contexto Acadêmico e Autoria

Projeto desenvolvido na graduação em **Engenharia de Dados — Instituto Infnet** (Assessment da disciplina de *Visualização de Dados e Dashboards com Power BI*).

- **Autor:** [@moraescodecase](https://github.com/moraescodecase)
