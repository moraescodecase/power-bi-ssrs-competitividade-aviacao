# Competitividade no setor aéreo brasileiro (ANAC, 2024)

![Power BI](https://img.shields.io/badge/Power%20BI-DAX-F2C811?logo=powerbi&logoColor=black)
![SSRS](https://img.shields.io/badge/Relat%C3%B3rio-SSRS-0078D4)
![SQL Server](https://img.shields.io/badge/SQL%20Server-2019%2B-CC2927?logo=microsoftsqlserver&logoColor=white)
![Dados](https://img.shields.io/badge/Dados%20p%C3%BAblicos-ANAC-16A34A)

Análise do mercado doméstico de aviação com microdados públicos da ANAC, de janeiro a maio de 2024. O projeto entrega um painel no **Power BI** para a diretoria e um relatório paginado no **SSRS** para a equipe comercial.

Desenvolvido na graduação em Engenharia de Dados da faculdade **Infnet**.

![Painel do Power BI com o panorama do mercado](docs/painel_panorama.png)

| 2.779.662 | 12,4 milhões | R$ 7,2 bilhões | R$ 579,70 |
|:---:|:---:|:---:|:---:|
| registros de tarifas | assentos comercializados | receita estimada | tarifa média |

## Problema de negócio

A XPTO Aviação, empresa fictícia, quer entrar no mercado doméstico. Antes de escolher rotas e preços, precisa responder:

- Qual é o tamanho do mercado e quem concentra a receita?
- O preço está subindo ou caindo?
- Onde há pouca concorrência, e quanto volume existe ali?
- A Azul cobra mais caro mesmo quando disputa a mesma rota?

## Principais resultados

### O preço caiu mais do que o volume cresceu

Maio teve o maior número de assentos do período (+2,6% sobre abril), mas a tarifa média caiu para R$ 534 e a receita recuou 1,0%.

![Assentos, receita e tarifa média por mês](docs/mercado_mensal.png)

### Três empresas concentram 99,7% da receita

A Azul tem 33,5% dos assentos e 35,6% da receita. A GOL está na situação oposta: 26,0% dos assentos e 23,8% da receita.

![Participação na receita e nos assentos](docs/participacao_empresas.png)

### Rota sem concorrente não significa mercado grande

Mais da metade dos pares de origem e destino (57,5%) é vendida por uma só empresa, mas eles somam só 3,9% dos assentos.

![Pares de rotas e assentos por número de empresas](docs/concorrencia_rotas.png)

### A tarifa mais alta da Azul vem mais das rotas do que do preço

Na média geral, a Azul cobra 6,0% a mais que a LATAM e 16,2% a mais que a GOL. Comparando só as rotas em comum, com o mesmo peso para as duas empresas, a diferença cai para 3,6% e 0,6%.

![Diferença de tarifa da Azul no geral e nas mesmas rotas](docs/azul_mesmas_rotas.png)

**O que isso sugere para a XPTO:** as rotas pouco disputadas têm tarifa média maior (R$ 651, contra R$ 574 nas rotas com três empresas), mas volume pequeno. Elas servem para entrar no mercado com menos disputa de preço, não para ganhar escala.

## Arquitetura

```mermaid
flowchart LR
    A[Microdados da ANAC<br/>5 arquivos CSV] --> C[Power Query]
    B[Cadastros de aeródromos<br/>e empresas] --> C
    C --> D[Modelo estrela<br/>Power BI]
    D --> E[Painel da diretoria]
    A -->|maio/2024| F[(SQL Server<br/>DW_XPTO_Aviacao)]
    B --> F
    F --> G[Relatório por rota<br/>SSRS]
```

São dois produtos porque são dois usos: a diretoria precisa de uma visão rápida e interativa; a equipe comercial precisa da lista completa de rotas, com filtros e exportação.

## Modelo de dados

Uma tabela fato de tarifas e quatro dimensões: data, empresa, aeródromo de origem e aeródromo de destino.

![Modelo estrela no Power BI](docs/modelo_estrela.png)

Decisões que mudam o resultado:

- **Tarifa média ponderada.** Cada linha traz uma tarifa e a quantidade de assentos vendidos por ela. A média simples daria o mesmo peso a uma tarifa com 1 assento e a outra com 200. Por isso o cálculo é receita total dividida por assentos.
- **Aeródromo em duas dimensões.** Cada voo tem origem e destino. Com uma dimensão para cada papel, os dois filtros funcionam ao mesmo tempo.

```dax
Valor Faturado = SUMX ( 'Fato_Tarifas', 'Fato_Tarifas'[TARIFA] * 'Fato_Tarifas'[ASSENTOS] )

Valor Médio da Tarifa = DIVIDE ( [Valor Faturado], [Quantidade de Clientes] )
```

## Entregas

**Relatório paginado no SSRS:** 12.196 combinações de empresa, origem e destino em maio de 2024, com filtros e pronto para exportar.

![Relatório paginado do SSRS](docs/relatorio_ssrs.png)

**Comparação entre empresas no Power BI:** destinos atendidos, tarifa média e evolução da Azul.

![Página do painel dedicada à Azul](docs/painel_azul.png)

## Limitações

- **Receita estimada:** é tarifa multiplicada por assentos comercializados. Não inclui bagagem nem outros serviços, e não é o faturamento contábil das empresas.
- **Rota** aqui é o par de origem e destino do bilhete, que pode incluir conexões.
- Os dados cobrem só cinco meses, o que não permite separar tendência de sazonalidade.
- O banco SQL Server e o relatório do SSRS usam apenas maio de 2024. O Power BI usa os cinco meses.

## Estrutura do repositório

| Pasta | Conteúdo |
|---|---|
| `powerbi/` | Painel com os dados carregados (`.pbix`) e modelo vazio (`.pbit`) |
| `ssrs/` | Relatório paginado (`.rdl`) |
| `sql/` | Criação do banco e consultas do relatório |
| `scripts/` | Carga no SQL Server e geração dos relatórios, em PowerShell |
| `tests/` | Verificações da carga, do relatório e das medidas DAX |
| `dados/` | Microdados da ANAC e cadastros |
| `prints/`, `assets/` | Capturas de tela de cada etapa e logotipos |
| `docs/` | Gráficos deste README e o script que os gera |

## Como executar

**Ver o painel:** abra `powerbi/Relatorio_Competitividade_Aviacao.pbix` no Power BI Desktop. Os dados já estão no arquivo.

**Montar o banco e o relatório** (SQL Server 2019+ e Reporting Services), na raiz do repositório:

1. Execute `sql/01_setup_dw_aviacao.sql`. A pasta `C:\MSSQL_Data` precisa existir.
2. Execute `scripts/01_extrair_e_carregar_sql.ps1` para carregar os dados.
3. Publique `ssrs/Relatorio_Competitividade_Rotas.rdl` no portal do Reporting Services.

**Refazer os gráficos:**

```bash
pip install -r docs/requirements.txt
python docs/gerar_graficos.py
```

## Outros projetos

- [Data Warehouse e BI de vendas de ponta a ponta (SSIS, SSAS e SSRS)](https://github.com/moraescodecase/ETL_AdventureWorks_DW)
- [Análise de tráfego nos pedágios federais com Python (ANTT, 2025)](https://github.com/moraescodecase/analise-trafego-pedagio-2025-ANTT)
- [Painel de vendas e margem no Power BI: antes e depois](https://github.com/moraescodecase/power-bi-analise-vendas)

## Autor

João Paulo Moraes, [@moraescodecase](https://github.com/moraescodecase)
