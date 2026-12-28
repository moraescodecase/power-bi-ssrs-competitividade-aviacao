$ErrorActionPreference = "Stop"

$root = "."
$srcDir = Join-Path $root "src"
$dadosDir = Join-Path $root "dados"
$pbitPath = Join-Path $srcDir "powerbi\Template_Competitividade_Aviacao.pbit"
$tp3Pbix  = "..\power-bi-analise-vendas\reports\Analise_de_Vendas.pbix"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -Path "C:\Program Files (x86)\Microsoft SQL Server Management Studio 18\Common7\IDE\Microsoft.AnalysisServices.Core.dll"
Add-Type -Path "C:\Program Files (x86)\Microsoft SQL Server Management Studio 18\Common7\IDE\Microsoft.AnalysisServices.Tabular.dll"

# ==============================================================================
# 1. CONSTRUIR DATA MODEL SCHEMA VIA TOM (7 ARQUIVOS M + DAX DATA + 5 MEDIDAS)
# ==============================================================================
$db = New-Object Microsoft.AnalysisServices.Tabular.Database("Relatorio_Competitividade_XPTO")
$db.CompatibilityLevel = 1550
$model = New-Object Microsoft.AnalysisServices.Tabular.Model
$model.Culture = "pt-BR"
$model.DefaultPowerBIDataSourceVersion = [Microsoft.AnalysisServices.Tabular.PowerBIDataSourceVersion]::PowerBI_V3
$db.Model = $model

function Add-NamedM($name, $expr) {
    $ne = New-Object Microsoft.AnalysisServices.Tabular.NamedExpression
    $ne.Name = $name
    $ne.Kind = [Microsoft.AnalysisServices.Tabular.ExpressionKind]::M
    $ne.Expression = $expr
    $model.Expressions.Add($ne)
}

# Named expressions para os 5 arquivos mensais (prefixo Fato_) e base de aerodromos (prefixo Dimensao_)
foreach ($m in @(1,2,3,4,5)) {
    $qName = "Fato_20240$m"
    $csvPath = ".\dados\20240$m.CSV"
    $mCode = @"
let
    Fonte = Csv.Document(File.Contents("$csvPath"), [Delimiter=";", Columns=7, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    Cabecalhos = Table.PromoteHeaders(Fonte, [PromoteAllScalars=true]),
    TiposPT = Table.TransformColumnTypes(Cabecalhos, {{"ANO", Int64.Type}, {"MES", Int64.Type}, {"EMPRESA", type text}, {"ORIGEM", type text}, {"DESTINO", type text}, {"TARIFA", type number}, {"ASSENTOS", Int64.Type}}, "pt-BR"),
    Limpeza = Table.TransformColumns(TiposPT, {{"EMPRESA", each Text.Upper(Text.Trim(_)), type text}, {"ORIGEM", each Text.Upper(Text.Trim(_)), type text}, {"DESTINO", each Text.Upper(Text.Trim(_)), type text}})
in
    Limpeza
"@
    Add-NamedM $qName $mCode
}

$mAerodromosBase = @"
let
    Fonte = Csv.Document(File.Contents(".\dados\AerodromosPublicos.csv"), [Delimiter=";", Columns=28, Encoding=1252, QuoteStyle=QuoteStyle.Csv]),
    PularMeta = Table.Skip(Fonte, 1),
    Cabecalho = Table.PromoteHeaders(PularMeta, [PromoteAllScalars=true]),
    Colunas = Table.SelectColumns(Cabecalho, {"Código OACI", "Nome", "Município", "UF"}),
    Limpeza = Table.TransformColumns(Colunas, {
        {"Código OACI", each Text.Upper(Text.Trim(_)), type text},
        {"Nome", each Text.Trim(_), type text},
        {"Município", each Text.Trim(_), type text},
        {"UF", each let u = Text.Trim(_) in if u = "" or u = null then "Não Informado" else u, type text}
    }),
    NaoPublicos = #table(
        type table [#"Código OACI"=text, Nome=text, #"Município"=text, UF=text],
        {
            {"SBCO", "Base Aérea de Canoas", "Canoas", "Rio Grande do Sul"},
            {"SBNT", "Augusto Severo", "Parnamirim", "Rio Grande do Norte"},
            {"SDLO", "Aeródromo Lorenzo (SDLO)", "Cairu", "Bahia"},
            {"SDOW", "Aeródromo SDOW", "Camaçari", "Bahia"},
            {"SIRI", "Barra Grande (SIRI)", "Maraú", "Bahia"},
            {"SNCL", "Lorenzo - Morro de São Paulo", "Cairu", "Bahia"},
            {"SNRJ", "Aeródromo SNRJ", "Mucugê", "Bahia"},
            {"SSOU", "Aeródromo SSOU", "Abaeté / Regional", "Bahia"}
        }
    ),
    Unificado = Table.Combine({Limpeza, NaoPublicos}),
    Unicos = Table.Distinct(Unificado, {"Código OACI"})
in
    Unicos
"@
Add-NamedM "Dimensao_Aerodromos_Publicos" $mAerodromosBase

# Helper para criar coluna de dados
function New-Col($name, $sourceCol, $dataType, $formatStr = $null) {
    $c = New-Object Microsoft.AnalysisServices.Tabular.DataColumn
    $c.Name = $name
    $c.SourceColumn = $sourceCol
    $c.DataType = $dataType
    if ($formatStr) { $c.FormatString = $formatStr }
    return $c
}

# Tabela 1: Fato_Tarifas
$tFato = New-Object Microsoft.AnalysisServices.Tabular.Table
$tFato.Name = "Fato_Tarifas"
$colAno  = New-Col "ANO"      "ANO"      ([Microsoft.AnalysisServices.Tabular.DataType]::Int64)    "0"
$colMes  = New-Col "MES"      "MES"      ([Microsoft.AnalysisServices.Tabular.DataType]::Int64)    "0"
$colEmp  = New-Col "EMPRESA"  "EMPRESA"  ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$colOrig = New-Col "ORIGEM"   "ORIGEM"   ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$colDest = New-Col "DESTINO"  "DESTINO"  ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$colTar  = New-Col "TARIFA"   "TARIFA"   ([Microsoft.AnalysisServices.Tabular.DataType]::Double)   '"R$" #,0.00'
$colAss  = New-Col "ASSENTOS" "ASSENTOS" ([Microsoft.AnalysisServices.Tabular.DataType]::Int64)    "#,0"
$colDt   = New-Col "Data"     "Data"     ([Microsoft.AnalysisServices.Tabular.DataType]::DateTime) "Short Date"
foreach ($c in @($colAno,$colMes,$colEmp,$colOrig,$colDest,$colTar,$colAss,$colDt)) { $tFato.Columns.Add($c) }

$pFato = New-Object Microsoft.AnalysisServices.Tabular.Partition
$pFato.Name = "Fato_Tarifas"
$pFato.Mode = [Microsoft.AnalysisServices.Tabular.ModeType]::Import
$mFatoSrc = New-Object Microsoft.AnalysisServices.Tabular.MPartitionSource
$mFatoSrc.Expression = @"
let
    Consolidado = Table.Combine({Fato_202401, Fato_202402, Fato_202403, Fato_202404, Fato_202405}),
    ComData = Table.AddColumn(Consolidado, "Data", each #date([ANO], [MES], 1), type date)
in
    ComData
"@
$pFato.Source = $mFatoSrc
$tFato.Partitions.Add($pFato)

# 5 Medidas DAX solicitadas + auxiliares para Bloco Mes Recente, Cores Condicionais e Storytelling
function Add-Measure($tbl, $name, $expr, $fmt = $null, $hidden = $false) {
    $ms = New-Object Microsoft.AnalysisServices.Tabular.Measure
    $ms.Name = $name
    $ms.Expression = $expr
    if ($fmt) { $ms.FormatString = $fmt }
    $ms.IsHidden = $hidden
    $tbl.Measures.Add($ms)
}

Add-Measure $tFato "Quantidade de Clientes" "SUM ( 'Fato_Tarifas'[ASSENTOS] )" "#,0"
Add-Measure $tFato "Valor Faturado" "SUMX ( 'Fato_Tarifas', 'Fato_Tarifas'[TARIFA] * 'Fato_Tarifas'[ASSENTOS] )" '"R$" #,0.00;-"R$" #,0.00;"R$" 0.00'
Add-Measure $tFato "Valor Médio da Tarifa" "DIVIDE ( [Valor Faturado], [Quantidade de Clientes] )" '"R$" #,0.00;-"R$" #,0.00;"R$" 0.00'

$daxCrescCli = @"
VAR MaxDataCtx = CALCULATE ( MAX ( 'Fato_Tarifas'[Data] ) )
VAR Atual =
    CALCULATE (
        [Quantidade de Clientes],
        YEAR ( 'Dimensao_Data'[Date] ) = YEAR ( MaxDataCtx )
            && MONTH ( 'Dimensao_Data'[Date] ) = MONTH ( MaxDataCtx )
    )
VAR Anterior =
    CALCULATE (
        [Quantidade de Clientes],
        DATEADD (
            FILTER (
                ALL ( 'Dimensao_Data'[Date] ),
                YEAR ( 'Dimensao_Data'[Date] ) = YEAR ( MaxDataCtx )
                    && MONTH ( 'Dimensao_Data'[Date] ) = MONTH ( MaxDataCtx )
            ),
            -1,
            MONTH
        )
    )
RETURN
    DIVIDE ( Atual - Anterior, Anterior )
"@
Add-Measure $tFato "Crescimento da Quantidade de Clientes em relação ao Mês Anterior" $daxCrescCli "+0.00%;-0.00%;0.00%"

$daxCrescFat = @"
VAR MaxDataCtx = CALCULATE ( MAX ( 'Fato_Tarifas'[Data] ) )
VAR Atual =
    CALCULATE (
        [Valor Faturado],
        YEAR ( 'Dimensao_Data'[Date] ) = YEAR ( MaxDataCtx )
            && MONTH ( 'Dimensao_Data'[Date] ) = MONTH ( MaxDataCtx )
    )
VAR Anterior =
    CALCULATE (
        [Valor Faturado],
        DATEADD (
            FILTER (
                ALL ( 'Dimensao_Data'[Date] ),
                YEAR ( 'Dimensao_Data'[Date] ) = YEAR ( MaxDataCtx )
                    && MONTH ( 'Dimensao_Data'[Date] ) = MONTH ( MaxDataCtx )
            ),
            -1,
            MONTH
        )
    )
RETURN
    DIVIDE ( Atual - Anterior, Anterior )
"@
Add-Measure $tFato "Crescimento do Valor Faturado em relação ao Mês Anterior" $daxCrescFat "+0.00%;-0.00%;0.00%"

Add-Measure $tFato "Valor Faturado (Mês Recente)" 'CALCULATE ( [Valor Faturado], ''Dimensao_Data''[Mes_Mais_Recente] = "Sim" )' '"R$" #,0.00;-"R$" #,0.00;"R$" 0.00'
Add-Measure $tFato "Quantidade de Clientes (Mês Recente)" 'CALCULATE ( [Quantidade de Clientes], ''Dimensao_Data''[Mes_Mais_Recente] = "Sim" )' "#,0"
Add-Measure $tFato "Valor Médio da Tarifa (Mês Recente)" 'CALCULATE ( [Valor Médio da Tarifa], ''Dimensao_Data''[Mes_Mais_Recente] = "Sim" )' '"R$" #,0.00;-"R$" #,0.00;"R$" 0.00'
Add-Measure $tFato "Qtd Aeroportos Destino Atendidos" "DISTINCTCOUNT ( 'Fato_Tarifas'[DESTINO] )" "#,0"
Add-Measure $tFato "Cor Crescimento Faturado MoM" 'VAR v = [Crescimento do Valor Faturado em relação ao Mês Anterior] RETURN IF ( ISBLANK ( v ), "#5C5C61", IF ( v >= 0, "#00875A", "#C92A2A" ) )' $null $true
Add-Measure $tFato "Cor Crescimento Clientes MoM" 'VAR v = [Crescimento da Quantidade de Clientes em relação ao Mês Anterior] RETURN IF ( ISBLANK ( v ), "#5C5C61", IF ( v >= 0, "#00875A", "#C92A2A" ) )' $null $true

$model.Tables.Add($tFato)

# Tabela 2: Dimensao_Empresas_Aereas
$tEmp = New-Object Microsoft.AnalysisServices.Tabular.Table
$tEmp.Name = "Dimensao_Empresas_Aereas"
$colEmpKey  = New-Col "EMPRESA_SIGLA" "EMPRESA_SIGLA" ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$colEmpKey.IsKey = $true
$colEmpNome = New-Col "EMPRESA_NOME"  "EMPRESA_NOME"  ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$colEmpCurta = New-Col "Empresa"      "Empresa"       ([Microsoft.AnalysisServices.Tabular.DataType]::String)
foreach ($c in @($colEmpKey,$colEmpNome,$colEmpCurta)) { $tEmp.Columns.Add($c) }

$pEmp = New-Object Microsoft.AnalysisServices.Tabular.Partition
$pEmp.Name = "Dimensao_Empresas_Aereas"
$pEmp.Mode = [Microsoft.AnalysisServices.Tabular.ModeType]::Import
$mEmpSrc = New-Object Microsoft.AnalysisServices.Tabular.MPartitionSource
$mEmpSrc.Expression = @"
let
    Arquivo = Excel.Workbook(File.Contents(".\dados\Empesas Aéreas.xlsx"), null, true),
    Planilha = Arquivo{[Item="Planilha1",Kind="Sheet"]}[Data],
    Cabecalho = Table.PromoteHeaders(Planilha, [PromoteAllScalars=true]),
    Limpeza = Table.TransformColumns(Cabecalho, {
        {"EMPRESA_SIGLA", each Text.Upper(Text.Trim(Text.From(_))), type text},
        {"EMPRESA_NOME", each Text.Trim(Text.From(_)), type text}
    }),
    Filtrado = Table.SelectRows(Limpeza, each [EMPRESA_SIGLA] <> null and [EMPRESA_SIGLA] <> ""),
    Unicos = Table.Distinct(Filtrado, {"EMPRESA_SIGLA"}),
    ComNomeCurto = Table.AddColumn(Unicos, "Empresa", each
        if [EMPRESA_SIGLA] = "TAM" then "LATAM (TAM)"
        else if [EMPRESA_SIGLA] = "AZU" then "AZUL (AZU)"
        else if [EMPRESA_SIGLA] = "GLO" then "GOL (GLO)"
        else if [EMPRESA_SIGLA] = "PTB" then "VOEPASS (PTB)"
        else if [EMPRESA_SIGLA] = "ABJ" then "ABAETÉ (ABJ)"
        else [EMPRESA_NOME], type text)
in
    ComNomeCurto
"@
$pEmp.Source = $mEmpSrc
$tEmp.Partitions.Add($pEmp)
$model.Tables.Add($tEmp)

# Tabela 3: Dimensao_Aerodromos_Origem
$tOrig = New-Object Microsoft.AnalysisServices.Tabular.Table
$tOrig.Name = "Dimensao_Aerodromos_Origem"
$colOrigKey = New-Col "Codigo_OACI_Origem" "Codigo_OACI_Origem" ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$colOrigKey.IsKey = $true
$colOrigNom = New-Col "Aeroporto_Origem"   "Aeroporto_Origem"   ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$colOrigMun = New-Col "Municipio_Origem"   "Municipio_Origem"   ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$colOrigUF  = New-Col "UF_Origem"          "UF_Origem"          ([Microsoft.AnalysisServices.Tabular.DataType]::String)
foreach ($c in @($colOrigKey,$colOrigNom,$colOrigMun,$colOrigUF)) { $tOrig.Columns.Add($c) }

$pOrig = New-Object Microsoft.AnalysisServices.Tabular.Partition
$pOrig.Name = "Dimensao_Aerodromos_Origem"
$pOrig.Mode = [Microsoft.AnalysisServices.Tabular.ModeType]::Import
$mOrigSrc = New-Object Microsoft.AnalysisServices.Tabular.MPartitionSource
$mOrigSrc.Expression = @"
let
    Fonte = Dimensao_Aerodromos_Publicos,
    Renomeado = Table.RenameColumns(Fonte, {
        {"Código OACI", "Codigo_OACI_Origem"},
        {"Nome", "Aeroporto_Origem"},
        {"Município", "Municipio_Origem"},
        {"UF", "UF_Origem"}
    })
in
    Renomeado
"@
$pOrig.Source = $mOrigSrc
$tOrig.Partitions.Add($pOrig)
$model.Tables.Add($tOrig)

# Tabela 4: Dimensao_Aerodromos_Destino
$tDest = New-Object Microsoft.AnalysisServices.Tabular.Table
$tDest.Name = "Dimensao_Aerodromos_Destino"
$colDestKey = New-Col "Codigo_OACI_Destino" "Codigo_OACI_Destino" ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$colDestKey.IsKey = $true
$colDestNom = New-Col "Aeroporto_Destino"   "Aeroporto_Destino"   ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$colDestMun = New-Col "Municipio_Destino"   "Municipio_Destino"   ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$colDestUF  = New-Col "UF_Destino"          "UF_Destino"          ([Microsoft.AnalysisServices.Tabular.DataType]::String)
foreach ($c in @($colDestKey,$colDestNom,$colDestMun,$colDestUF)) { $tDest.Columns.Add($c) }

$pDest = New-Object Microsoft.AnalysisServices.Tabular.Partition
$pDest.Name = "Dimensao_Aerodromos_Destino"
$pDest.Mode = [Microsoft.AnalysisServices.Tabular.ModeType]::Import
$mDestSrc = New-Object Microsoft.AnalysisServices.Tabular.MPartitionSource
$mDestSrc.Expression = @"
let
    Fonte = Dimensao_Aerodromos_Publicos,
    Renomeado = Table.RenameColumns(Fonte, {
        {"Código OACI", "Codigo_OACI_Destino"},
        {"Nome", "Aeroporto_Destino"},
        {"Município", "Municipio_Destino"},
        {"UF", "UF_Destino"}
    })
in
    Renomeado
"@
$pDest.Source = $mDestSrc
$tDest.Partitions.Add($pDest)
$model.Tables.Add($tDest)

# Tabela 5: Dimensao_Data (Calculated em DAX)
$tData = New-Object Microsoft.AnalysisServices.Tabular.Table
$tData.Name = "Dimensao_Data"
$tData.DataCategory = "Time"

function New-CalcCol($name, $src, $type, $fmt = $null) {
    $cc = New-Object Microsoft.AnalysisServices.Tabular.CalculatedTableColumn
    $cc.Name = $name
    $cc.SourceColumn = $src
    $cc.DataType = $type
    $cc.IsNameInferred = $true
    $cc.IsDataTypeInferred = $true
    if ($fmt) { $cc.FormatString = $fmt }
    return $cc
}

$ccDate    = New-CalcCol "Date"             "[Date]"             ([Microsoft.AnalysisServices.Tabular.DataType]::DateTime) "Short Date"
$ccDate.IsKey = $true
$ccAno     = New-CalcCol "Ano"              "[Ano]"              ([Microsoft.AnalysisServices.Tabular.DataType]::Int64)    "0"
$ccMesNum  = New-CalcCol "Mes_Numero"       "[Mes_Numero]"       ([Microsoft.AnalysisServices.Tabular.DataType]::Int64)    "0"
$ccMesNom  = New-CalcCol "Mes_Nome"         "[Mes_Nome]"         ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$ccMesNom.SortByColumn = $ccMesNum
$ccOrd     = New-CalcCol "Ano_Mes_Ordem"    "[Ano_Mes_Ordem]"    ([Microsoft.AnalysisServices.Tabular.DataType]::Int64)    "0"
$ccMesAno  = New-CalcCol "Mes_Ano"          "[Mes_Ano]"          ([Microsoft.AnalysisServices.Tabular.DataType]::String)
$ccMesAno.SortByColumn = $ccOrd
$ccRecente = New-CalcCol "Mes_Mais_Recente" "[Mes_Mais_Recente]" ([Microsoft.AnalysisServices.Tabular.DataType]::String)
foreach ($c in @($ccDate,$ccAno,$ccMesNum,$ccMesNom,$ccOrd,$ccMesAno,$ccRecente)) { $tData.Columns.Add($c) }

$pData = New-Object Microsoft.AnalysisServices.Tabular.Partition
$pData.Name = "Dimensao_Data"
$pData.Mode = [Microsoft.AnalysisServices.Tabular.ModeType]::Import
$cDataSrc = New-Object Microsoft.AnalysisServices.Tabular.CalculatedPartitionSource
$cDataSrc.Expression = @"
VAR MinAno = MIN ( 'Fato_Tarifas'[ANO] )
VAR MaxDataFato = MAX ( 'Fato_Tarifas'[Data] )
VAR MaxAnoMes = YEAR ( MaxDataFato ) * 100 + MONTH ( MaxDataFato )
RETURN
ADDCOLUMNS (
    CALENDAR ( DATE ( MinAno, 1, 1 ), EOMONTH ( MaxDataFato, 0 ) ),
    "Ano", YEAR ( [Date] ),
    "Mes_Numero", MONTH ( [Date] ),
    "Mes_Nome", FORMAT ( [Date], "MMMM", "pt-BR" ),
    "Mes_Ano", FORMAT ( [Date], "MMM/yyyy", "pt-BR" ),
    "Ano_Mes_Ordem", YEAR ( [Date] ) * 100 + MONTH ( [Date] ),
    "Mes_Mais_Recente", IF ( YEAR ( [Date] ) * 100 + MONTH ( [Date] ) = MaxAnoMes, "Sim", "Não" )
)
"@
$pData.Source = $cDataSrc
$tData.Partitions.Add($pData)
$model.Tables.Add($tData)

# 4 Relacionamentos Estrela 1:* Ativos
function Add-Rel($name, $fromCol, $toCol) {
    $r = New-Object Microsoft.AnalysisServices.Tabular.SingleColumnRelationship
    $r.Name = $name
    $r.FromColumn = $fromCol
    $r.ToColumn   = $toCol
    $r.CrossFilteringBehavior = [Microsoft.AnalysisServices.Tabular.CrossFilteringBehavior]::OneDirection
    $model.Relationships.Add($r)
}
Add-Rel "Rel_Fato_Data"             $colDt   $ccDate
Add-Rel "Rel_Fato_Empresas"         $colEmp  $colEmpKey
Add-Rel "Rel_Fato_AeroportoOrigem"  $colOrig $colOrigKey
Add-Rel "Rel_Fato_AeroportoDestino" $colDest $colDestKey

$dataModelSchemaJson = [Microsoft.AnalysisServices.Tabular.JsonSerializer]::SerializeDatabase($db)
# Teste round-trip TOM para garantir JSON 100% valido
$null = [Microsoft.AnalysisServices.Tabular.JsonSerializer]::DeserializeDatabase($dataModelSchemaJson)
Write-Host ("DataModelSchema TOM serializado e validado ({0:N0} chars)" -f $dataModelSchemaJson.Length)

# ==============================================================================
# 2. CONSTRUIR VISUAIS PBIR 2.0 (PAGINA 1 PANORAMA + PAGINA 2 STORYTELLING AZUL)
# ==============================================================================
$reportFiles = @{}

$reportFiles["Report/definition/version.json"] = '{"$schema":"https://developer.microsoft.com/json-schemas/fabric/item/report/definition/versionMetadata/1.0.0/schema.json","version":"2.0.0"}'

$reportJson = @{
    '$schema' = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/3.4.0/schema.json"
    themeCollection = @{
        baseTheme = @{ name = "CY18SU07"; reportVersionAtImport = @{ page="1.3.36"; visual="1.8.36"; report="2.0.36" }; type = "SharedResources" }
        customTheme = @{ name = "Tema_Infnet.json"; reportVersionAtImport = @{ visual="2.15.0"; report="3.4.0"; page="2.3.1" }; type = "RegisteredResources" }
    }
    filterConfig = @{
        filters = @(
            @{ name="flt_mes"; displayName="Mês"; field=@{ Column=@{ Expression=@{ SourceRef=@{ Entity="Dimensao_Data" } }; Property="Mes_Ano" } }; type="Categorical"; howCreated="User" },
            @{ name="flt_emp"; displayName="Empresa Aérea"; field=@{ Column=@{ Expression=@{ SourceRef=@{ Entity="Dimensao_Empresas_Aereas" } }; Property="Empresa" } }; type="Categorical"; howCreated="User" },
            @{ name="flt_uforig"; displayName="UF Origem"; field=@{ Column=@{ Expression=@{ SourceRef=@{ Entity="Dimensao_Aerodromos_Origem" } }; Property="UF_Origem" } }; type="Categorical"; howCreated="User" },
            @{ name="flt_ufdest"; displayName="UF Destino"; field=@{ Column=@{ Expression=@{ SourceRef=@{ Entity="Dimensao_Aerodromos_Destino" } }; Property="UF_Destino" } }; type="Categorical"; howCreated="User" }
        )
    }
    objects = @{
        section = @(@{ properties=@{ verticalAlignment=@{ expr=@{ Literal=@{ Value="'Top'" } } } } })
        outspacePane = @(@{ properties=@{ expanded=@{ expr=@{ Literal=@{ Value="false" } } } } })
    }
    resourcePackages = @(
        @{ name="SharedResources"; type="SharedResources"; items=@(@{ name="CY18SU07"; path="BaseThemes/CY18SU07.json"; type="BaseTheme" }) },
        @{ name="RegisteredResources"; type="RegisteredResources"; items=@(
            @{ name="logo_infnet_pbi.png"; path="logo_infnet_pbi.png"; type="Image" },
            @{ name="Tema_Infnet.json"; path="Tema_Infnet.json"; type="CustomTheme" }
        )}
    )
    settings = @{
        useStylableVisualContainerHeader=$true
        exportDataMode="AllowSummarized"
        defaultDrillFilterOtherVisuals=$true
        allowChangeFilterTypes=$true
        useEnhancedTooltips=$true
    }
    linguisticSchemaSyncVersion = 2
} | ConvertTo-Json -Depth 20
$reportFiles["Report/definition/report.json"] = $reportJson

$pagesJson = @{
    '$schema' = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json"
    activePageName = "ReportSectionPanorama"
    pageOrder = @("ReportSectionPanorama", "ReportSectionStorytelling")
} | ConvertTo-Json -Depth 10
$reportFiles["Report/definition/pages/pages.json"] = $pagesJson

# Helpers para montar visuais PBIR 2.0 limpos
function Lit($v) { return @{ expr = @{ Literal = @{ Value = $v } } } }
function ColRef($ent, $prop) { return @{ Column = @{ Expression = @{ SourceRef = @{ Entity = $ent } }; Property = $prop } } }
function MeasRef($ent, $prop) { return @{ Measure = @{ Expression = @{ SourceRef = @{ Entity = $ent } }; Property = $prop } } }
function SolidLit($hex) { return @{ solid = @{ color = (Lit "'$hex'") } } }
function SolidMeas($ent, $prop) { return @{ solid = @{ color = @{ expr = (MeasRef $ent $prop) } } } }
function CardContainer($title, $bg = "#FFFFFF", $border = "#D9E4F4", $titleColor = "#5C5C61", $titleSize = "'9'") {
    return @{
        title = @(@{ properties = @{ show=(Lit "true"); text=(Lit "'$title'"); alignment=(Lit "'left'"); fontColor=(SolidLit $titleColor); fontSize=(Lit $titleSize) } })
        background = @(@{ properties = @{ show=(Lit "true"); color=(SolidLit $bg); transparency=(Lit "0D") } })
        border = @(@{ properties = @{ show=(Lit "true"); color=(SolidLit $border); radius=(Lit "6D") } })
    }
}
function New-VisualBase($name, $x, $y, $w, $h, $z, $type, $query, $objects, $vco) {
    $v = @{
        '$schema' = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.15.0/schema.json"
        name = $name
        position = @{ x=$x; y=$y; width=$w; height=$h; z=$z; tabOrder=$z }
        visual = @{
            visualType = $type
            drillFilterOtherVisuals = $true
        }
    }
    if ($query)   { $v.visual.query = $query }
    if ($objects) { $v.visual.objects = $objects }
    if ($vco)     { $v.visual.visualContainerObjects = $vco }
    return ($v | ConvertTo-Json -Depth 25)
}
function New-MobileJson($x, $y, $w, $h) {
    return (@{
        '$schema' = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainerMobileState/2.5.0/schema.json"
        position = @{ x=$x; y=$y; width=$w; height=$h }
    } | ConvertTo-Json -Depth 10)
}
function Add-HeaderVisuals($pagePrefix, $secDir, $tituloTxt, $subTxt) {
    $reportFiles["$secDir/visuals/${pagePrefix}_hdr_bg/visual.json"] = New-VisualBase "${pagePrefix}_hdr_bg" 16 10 1408 64 100 "basicShape" $null @{
        general = @(@{ properties=@{ shapeType=(Lit "'rectangle'") } })
        line = @(@{ properties=@{ weight=(Lit "2D"); lineColor=(SolidLit "#156EB7"); roundEdge=(Lit "6D") } })
        fill = @(@{ properties=@{ show=(Lit "true"); fillColor=(SolidLit "#FFFFFF"); transparency=(Lit "0D") } })
    } @{ background=@(@{ properties=@{ show=(Lit "false") } }); border=@(@{ properties=@{ show=(Lit "false") } }) }

    $reportFiles["$secDir/visuals/${pagePrefix}_hdr_logo/visual.json"] = (@{
        '$schema' = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.15.0/schema.json"
        name = "${pagePrefix}_hdr_logo"
        position = @{ x=28; y=16; width=206; height=52; z=200; tabOrder=200 }
        visual = @{
            visualType = "image"
            drillFilterOtherVisuals = $true
            objects = @{ general = @(@{ properties=@{ imageUrl=@{ expr=@{ ResourcePackageItem=@{ PackageName="RegisteredResources"; PackageType=1; ItemName="logo_infnet_pbi.png" } } } } }) }
            visualContainerObjects = @{ background=@(@{ properties=@{ show=(Lit "false") } }); border=@(@{ properties=@{ show=(Lit "false") } }) }
        }
    } | ConvertTo-Json -Depth 15)

    $reportFiles["$secDir/visuals/${pagePrefix}_hdr_tit/visual.json"] = New-VisualBase "${pagePrefix}_hdr_tit" 250 14 1158 56 300 "textbox" $null @{
        general = @(@{ properties=@{ paragraphs=@(
            @{ horizontalTextAlignment="right"; textRuns=@(@{ value=$tituloTxt; textStyle=@{ fontWeight="bold"; fontFamily="Segoe UI"; fontSize="17pt"; color="#213664" } }) },
            @{ horizontalTextAlignment="right"; textRuns=@(@{ value=$subTxt; textStyle=@{ fontFamily="Segoe UI"; fontSize="9.5pt"; color="#5c5c61" } }) }
        ) } })
    } @{ background=@(@{ properties=@{ show=(Lit "false") } }); border=@(@{ properties=@{ show=(Lit "false") } }) }
}

# ------------------------------------------------------------------------------
# PAGINA 1: PANORAMA DE COMPETITIVIDADE (1440 x 920)
# ------------------------------------------------------------------------------
$sec1 = "Report/definition/pages/ReportSectionPanorama"
$interactiveP1 = @("p1_evolucao","p1_share_fat","p1_share_cli","p1_uf_dest","p1_tabela_rotas")
$targetsP1 = @("p1_kpi_m_fat","p1_kpi_m_cfat","p1_kpi_m_cli","p1_kpi_m_ccli","p1_kpi_m_tar") + @("p1_kpi_p_fat","p1_kpi_p_cli","p1_kpi_p_tar") + $interactiveP1
$visInter = @()
foreach ($src in $interactiveP1) {
    foreach ($tgt in $targetsP1) {
        if ($src -ne $tgt) { $visInter += @{ source=$src; target=$tgt; type="DataFilter" } }
    }
}
$reportFiles["$sec1/page.json"] = (@{
    '$schema' = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json"
    name = "ReportSectionPanorama"
    displayName = "Panorama de Competitividade"
    displayOption = "FitToPage"
    width = 1440
    height = 920
    visualInteractions = $visInter
    objects = @{
        background = @(@{ properties=@{ color=(SolidLit "#F4F7FC"); transparency=(Lit "0D") } })
        outspace   = @(@{ properties=@{ color=(SolidLit "#E2E8F0"); transparency=(Lit "0D") } })
    }
} | ConvertTo-Json -Depth 15)

Add-HeaderVisuals "p1" $sec1 "Panorama de Competitividade — Mercado de Aviação Civil" "XPTO Aviação Ltda.  •  Base ANAC (Jan–Mai/2024)  •  Instituto Infnet"

# Molduras dos 2 Blocos de Big Numbers
$reportFiles["$sec1/visuals/p1_blk1_box/visual.json"] = New-VisualBase "p1_blk1_box" 16 82 884 122 400 "basicShape" $null @{
    general = @(@{ properties=@{ shapeType=(Lit "'rectangle'") } })
    line = @(@{ properties=@{ weight=(Lit "1D"); lineColor=(SolidLit "#8FA7D6"); roundEdge=(Lit "6D") } })
    fill = @(@{ properties=@{ show=(Lit "true"); fillColor=(SolidLit "#EBF2FA"); transparency=(Lit "0D") } })
} @{ background=@(@{ properties=@{ show=(Lit "false") } }); border=@(@{ properties=@{ show=(Lit "false") } }) }

$reportFiles["$sec1/visuals/p1_blk1_lbl/visual.json"] = New-VisualBase "p1_blk1_lbl" 24 85 868 22 410 "textbox" $null @{
    general = @(@{ properties=@{ paragraphs=@(@{ horizontalTextAlignment="left"; textRuns=@(@{ value="BLOCO 1 — MÊS MAIS RECENTE DA BASE (MAIO/2024)"; textStyle=@{ fontWeight="bold"; fontFamily="Segoe UI"; fontSize="8.5pt"; color="#213664" } }) }) } })
} @{ background=@(@{ properties=@{ show=(Lit "false") } }); border=@(@{ properties=@{ show=(Lit "false") } }) }

$reportFiles["$sec1/visuals/p1_blk2_box/visual.json"] = New-VisualBase "p1_blk2_box" 912 82 512 122 420 "basicShape" $null @{
    general = @(@{ properties=@{ shapeType=(Lit "'rectangle'") } })
    line = @(@{ properties=@{ weight=(Lit "1D"); lineColor=(SolidLit "#8FA7D6"); roundEdge=(Lit "6D") } })
    fill = @(@{ properties=@{ show=(Lit "true"); fillColor=(SolidLit "#E8EEF7"); transparency=(Lit "0D") } })
} @{ background=@(@{ properties=@{ show=(Lit "false") } }); border=@(@{ properties=@{ show=(Lit "false") } }) }

$reportFiles["$sec1/visuals/p1_blk2_lbl/visual.json"] = New-VisualBase "p1_blk2_lbl" 920 85 496 22 430 "textbox" $null @{
    general = @(@{ properties=@{ paragraphs=@(@{ horizontalTextAlignment="left"; textRuns=@(@{ value="BLOCO 2 — ACUMULADO DO PERÍODO (JAN–MAI/2024)"; textStyle=@{ fontWeight="bold"; fontFamily="Segoe UI"; fontSize="8.5pt"; color="#213664" } }) }) } })
} @{ background=@(@{ properties=@{ show=(Lit "false") } }); border=@(@{ properties=@{ show=(Lit "false") } }) }

function Add-KpiCard($sec, $vName, $x, $y, $w, $h, $z, $title, $measureName, $units, $condColorMeasure = $null) {
    $colorExpr = if ($condColorMeasure) { SolidMeas "Fato_Tarifas" $condColorMeasure } else { SolidLit "#213664" }
    $q = @{ queryState = @{ Values = @{ projections = @(@{ field=(MeasRef "Fato_Tarifas" $measureName); queryRef="Fato_Tarifas.$measureName" }) } } }
    $objs = @{
        labels = @(@{ properties=@{ color=$colorExpr; labelDisplayUnits=(Lit $units); fontSize=(Lit "19D") } })
        categoryLabels = @(@{ properties=@{ show=(Lit "false") } })
    }
    $reportFiles["$sec/visuals/$vName/visual.json"] = New-VisualBase $vName $x $y $w $h $z "card" $q $objs (CardContainer $title "#FFFFFF" "#D9E4F4" "#5C5C61" "'8.5'")
}

# Bloco 1: 5 KPIs do Mes Mais Recente
Add-KpiCard $sec1 "p1_kpi_m_fat"  22  108 168 90 1000 "Valor Faturado (Mês)"   "Valor Faturado (Mês Recente)"                                     "0D"
Add-KpiCard $sec1 "p1_kpi_m_cfat" 197 108 168 90 1100 "Cresc. Faturado MoM"    "Crescimento do Valor Faturado em relação ao Mês Anterior"         "1D" "Cor Crescimento Faturado MoM"
Add-KpiCard $sec1 "p1_kpi_m_cli"  372 108 168 90 1200 "Qtd. Clientes (Mês)"    "Quantidade de Clientes (Mês Recente)"                             "0D"
Add-KpiCard $sec1 "p1_kpi_m_ccli" 547 108 168 90 1300 "Cresc. Clientes MoM"    "Crescimento da Quantidade de Clientes em relação ao Mês Anterior" "1D" "Cor Crescimento Clientes MoM"
Add-KpiCard $sec1 "p1_kpi_m_tar"  722 108 168 90 1400 "Tarifa Média (Mês)"     "Valor Médio da Tarifa (Mês Recente)"                              "1D"

# Bloco 2: 3 KPIs de Todo o Periodo
Add-KpiCard $sec1 "p1_kpi_p_fat" 918  108 160 90 1500 "Valor Faturado Total"   "Valor Faturado"         "0D"
Add-KpiCard $sec1 "p1_kpi_p_cli" 1086 108 160 90 1600 "Qtd. Clientes Total"    "Quantidade de Clientes" "0D"
Add-KpiCard $sec1 "p1_kpi_p_tar" 1254 108 160 90 1700 "Tarifa Média Total"     "Valor Médio da Tarifa"  "1D"

# Grafico 1: Evolucao Temporal (Eixo Duplo Colunas + Linhas)
$qEv = @{
    queryState = @{
        Category = @{ projections = @(@{ field=(ColRef "Dimensao_Data" "Mes_Ano"); queryRef="Dimensao_Data.Mes_Ano"; active=$true }) }
        Y        = @{ projections = @(@{ field=(MeasRef "Fato_Tarifas" "Valor Faturado"); queryRef="Fato_Tarifas.Valor Faturado"; displayName="Valor Faturado" }) }
        Y2       = @{ projections = @(@{ field=(MeasRef "Fato_Tarifas" "Quantidade de Clientes"); queryRef="Fato_Tarifas.Quantidade de Clientes"; displayName="Quantidade de Clientes" }) }
    }
    sortDefinition = @{ sort = @(@{ field=(ColRef "Dimensao_Data" "Mes_Ano"); direction="Ascending" }) }
}
$objEv = @{
    valueAxis = @(@{ properties=@{ show=(Lit "true"); showAxisTitle=(Lit "false"); fontSize=(Lit "8D"); secShow=(Lit "true"); secShowAxisTitle=(Lit "false"); secFontSize=(Lit "8D") } })
    categoryAxis = @(@{ properties=@{ show=(Lit "true"); showAxisTitle=(Lit "false"); fontSize=(Lit "8.5D") } })
    dataPoint = @(
        @{ properties=@{ fill=(SolidLit "#213664") }; selector=@{ metadata="Fato_Tarifas.Valor Faturado" } },
        @{ properties=@{ fill=(SolidLit "#156EB7") }; selector=@{ metadata="Fato_Tarifas.Quantidade de Clientes" } }
    )
    lineStyles = @(@{ properties=@{ showMarker=(Lit "true"); markerSize=(Lit "5D"); strokeWidth=(Lit "3D") } })
    legend = @(@{ properties=@{ show=(Lit "true"); position=(Lit "'Top'"); fontSize=(Lit "8.5D") } })
}
$reportFiles["$sec1/visuals/p1_evolucao/visual.json"] = New-VisualBase "p1_evolucao" 16 214 540 286 2000 "lineClusteredColumnComboChart" $qEv $objEv (CardContainer "Evolução Temporal: Valor Faturado × Quantidade de Clientes" "#FFFFFF" "#D9E4F4" "#213664" "'10'")

# Grafico 2 e 3: Share por Empresa (Faturado e Clientes)
function Add-DonutShare($sec, $vName, $x, $y, $w, $h, $z, $title, $measureName) {
    $q = @{
        queryState = @{
            Category = @{ projections = @(@{ field=(ColRef "Dimensao_Empresas_Aereas" "Empresa"); queryRef="Dimensao_Empresas_Aereas.Empresa"; active=$true }) }
            Y        = @{ projections = @(@{ field=(MeasRef "Fato_Tarifas" $measureName); queryRef="Fato_Tarifas.$measureName"; displayName=$measureName }) }
        }
        sortDefinition = @{ sort = @(@{ field=(MeasRef "Fato_Tarifas" $measureName); direction="Descending" }) }
    }
    $objs = @{
        legend = @(@{ properties=@{ show=(Lit "true"); position=(Lit "'BottomCenter'"); fontSize=(Lit "8D") } })
        labels = @(@{ properties=@{ show=(Lit "true"); labelStyle=(Lit "'Category, percent of total'"); fontSize=(Lit "8D") } })
    }
    $reportFiles["$sec/visuals/$vName/visual.json"] = New-VisualBase $vName $x $y $w $h $z "donutChart" $q $objs (CardContainer $title "#FFFFFF" "#D9E4F4" "#213664" "'10'")
}
Add-DonutShare $sec1 "p1_share_fat" 568 214 422 286 2100 "Market Share por Empresa — Valor Faturado" "Valor Faturado"
Add-DonutShare $sec1 "p1_share_cli" 1002 214 422 286 2200 "Market Share por Empresa — Qtd. Clientes" "Quantidade de Clientes"

# Grafico 4: UFs de Destino por Quantidade de Clientes (Barra Horizontal)
$qUf = @{
    queryState = @{
        Category = @{ projections = @(@{ field=(ColRef "Dimensao_Aerodromos_Destino" "UF_Destino"); queryRef="Dimensao_Aerodromos_Destino.UF_Destino"; active=$true }) }
        Y        = @{ projections = @(@{ field=(MeasRef "Fato_Tarifas" "Quantidade de Clientes"); queryRef="Fato_Tarifas.Quantidade de Clientes"; displayName="Quantidade de Clientes" }) }
    }
    sortDefinition = @{ sort = @(@{ field=(MeasRef "Fato_Tarifas" "Quantidade de Clientes"); direction="Descending" }) }
}
$objUf = @{
    valueAxis = @(@{ properties=@{ show=(Lit "false"); showAxisTitle=(Lit "false") } })
    categoryAxis = @(@{ properties=@{ show=(Lit "true"); showAxisTitle=(Lit "false"); fontSize=(Lit "8.5D"); maxMarginFactor=(Lit "45D") } })
    dataPoint = @(@{ properties=@{ fill=(SolidLit "#156EB7") } })
    labels = @(@{ properties=@{ show=(Lit "true"); fontSize=(Lit "8.5D"); labelDisplayUnits=(Lit "0D") } })
}
$reportFiles["$sec1/visuals/p1_uf_dest/visual.json"] = New-VisualBase "p1_uf_dest" 16 510 460 398 2300 "clusteredBarChart" $qUf $objUf (CardContainer "UFs de Destino por Quantidade de Clientes" "#FFFFFF" "#D9E4F4" "#213664" "'10'")

# Grafico 5: Tabela Detalhamento Granular Origem x Destino
$qTab = @{
    queryState = @{
        Values = @{
            projections = @(
                @{ field=(ColRef "Dimensao_Aerodromos_Origem" "UF_Origem"); queryRef="Dimensao_Aerodromos_Origem.UF_Origem"; displayName="UF Origem" },
                @{ field=(ColRef "Dimensao_Aerodromos_Origem" "Aeroporto_Origem"); queryRef="Dimensao_Aerodromos_Origem.Aeroporto_Origem"; displayName="Aeroporto de Origem" },
                @{ field=(ColRef "Dimensao_Aerodromos_Destino" "UF_Destino"); queryRef="Dimensao_Aerodromos_Destino.UF_Destino"; displayName="UF Destino" },
                @{ field=(ColRef "Dimensao_Aerodromos_Destino" "Aeroporto_Destino"); queryRef="Dimensao_Aerodromos_Destino.Aeroporto_Destino"; displayName="Aeroporto de Destino" },
                @{ field=(MeasRef "Fato_Tarifas" "Valor Faturado"); queryRef="Fato_Tarifas.Valor Faturado"; displayName="Valor Faturado" },
                @{ field=(MeasRef "Fato_Tarifas" "Quantidade de Clientes"); queryRef="Fato_Tarifas.Quantidade de Clientes"; displayName="Qtd. Clientes" }
            )
        }
    }
    sortDefinition = @{ sort = @(@{ field=(MeasRef "Fato_Tarifas" "Valor Faturado"); direction="Descending" }) }
}
$objTab = @{
    values = @(@{ properties=@{ fontSize=(Lit "8.5D"); backColorPrimary=(SolidLit "#FFFFFF"); backColorSecondary=(SolidLit "#F4F7FC"); fontColorPrimary=(SolidLit "#202020"); fontColorSecondary=(SolidLit "#202020") } })
    columnHeaders = @(@{ properties=@{ fontFamily=(Lit "'Segoe UI Semibold'"); fontSize=(Lit "9D"); backColor=(SolidLit "#213664"); fontColor=(SolidLit "#FFFFFF") } })
    grid = @(@{ properties=@{ gridHorizontal=(Lit "true"); gridVertical=(Lit "false"); gridHorizontalColor=(SolidLit "#D9E4F4"); outlineColor=(SolidLit "#156EB7"); outlineWeight=(Lit "1D") } })
    total = @(@{ properties=@{ totals=(Lit "true"); fontSize=(Lit "9D"); backColor=(SolidLit "#D9E4F4"); fontColor=(SolidLit "#213664") } })
    columnWidth = @(
        @{ properties=@{ value=(Lit "112D") }; selector=@{ metadata="Dimensao_Aerodromos_Origem.UF_Origem" } },
        @{ properties=@{ value=(Lit "235D") }; selector=@{ metadata="Dimensao_Aerodromos_Origem.Aeroporto_Origem" } },
        @{ properties=@{ value=(Lit "112D") }; selector=@{ metadata="Dimensao_Aerodromos_Destino.UF_Destino" } },
        @{ properties=@{ value=(Lit "235D") }; selector=@{ metadata="Dimensao_Aerodromos_Destino.Aeroporto_Destino" } },
        @{ properties=@{ value=(Lit "130D") }; selector=@{ metadata="Fato_Tarifas.Valor Faturado" } },
        @{ properties=@{ value=(Lit "100D") }; selector=@{ metadata="Fato_Tarifas.Quantidade de Clientes" } }
    )
}
$reportFiles["$sec1/visuals/p1_tabela_rotas/visual.json"] = New-VisualBase "p1_tabela_rotas" 488 510 936 398 2400 "tableEx" $qTab $objTab (CardContainer "Detalhamento de Aeroportos (Origem e Destino) — Ordenado por Valor Faturado" "#FFFFFF" "#D9E4F4" "#213664" "'10'")

# ------------------------------------------------------------------------------
# PAGINA 2: STORYTELLING — PERSONA AZUL (1440 x 920)
# ------------------------------------------------------------------------------
$sec2 = "Report/definition/pages/ReportSectionStorytelling"
$reportFiles["$sec2/page.json"] = (@{
    '$schema' = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json"
    name = "ReportSectionStorytelling"
    displayName = "Storytelling — Persona Azul"
    displayOption = "FitToPage"
    width = 1440
    height = 920
    objects = @{
        background = @(@{ properties=@{ color=(SolidLit "#F4F7FC"); transparency=(Lit "0D") } })
        outspace   = @(@{ properties=@{ color=(SolidLit "#E2E8F0"); transparency=(Lit "0D") } })
    }
} | ConvertTo-Json -Depth 15)

Add-HeaderVisuals "p2" $sec2 "Storytelling Executivo — Benchmarking da Persona AZUL (AZU)" "XPTO Aviação Ltda.  •  Estratégia de Malha e Yield Tarifário (Jan–Mai/2024)"

# Quadro Resumo de Insights Storytelling
$reportFiles["$sec2/visuals/p2_story_box/visual.json"] = New-VisualBase "p2_story_box" 16 84 1408 86 400 "textbox" $null @{
    general = @(@{ properties=@{ paragraphs=@(
        @{ horizontalTextAlignment="left"; textRuns=@(@{ value="TESE CENTRAL DO STORYTELLING (PERSONA: AZUL LINHAS AÉREAS - AZU):"; textStyle=@{ fontWeight="bold"; fontFamily="Segoe UI"; fontSize="10.5pt"; color="#213664" } }) },
        @{ horizontalTextAlignment="left"; textRuns=@(@{ value="A Azul (35,63% da receita total) alcança a maior Tarifa Média entre as grandes companhias (R$ 615,99 vs. R$ 580,85 LATAM e R$ 530,23 GOL) operando 158 aeródromos de destino (+105% de capilaridade frente à LATAM e +139% frente à GOL), capturando demanda regional de menor concorrência e protegendo margem mesmo durante a queda tarifária geral de Mai/2024 (-0,97% MoM no mercado)."; textStyle=@{ fontFamily="Segoe UI"; fontSize="9.5pt"; color="#202020" } }) }
    ) } })
} @{ background=@(@{ properties=@{ show=(Lit "true"); color=(SolidLit "#EBF2FA"); transparency=(Lit "0D") } }); border=@(@{ properties=@{ show=(Lit "true"); color=(SolidLit "#156EB7"); radius=(Lit "6D") } }) }

# Grafico A (Pagina 2): Capilaridade — Qtd Aeroportos de Destino Atendidos por Empresa
$qCap = @{
    queryState = @{
        Category = @{ projections = @(@{ field=(ColRef "Dimensao_Empresas_Aereas" "Empresa"); queryRef="Dimensao_Empresas_Aereas.Empresa"; active=$true }) }
        Y        = @{ projections = @(@{ field=(MeasRef "Fato_Tarifas" "Qtd Aeroportos Destino Atendidos"); queryRef="Fato_Tarifas.Qtd Aeroportos Destino Atendidos"; displayName="Aeroportos Destino" }) }
    }
    sortDefinition = @{ sort = @(@{ field=(MeasRef "Fato_Tarifas" "Qtd Aeroportos Destino Atendidos"); direction="Descending" }) }
}
$objCap = @{
    valueAxis = @(@{ properties=@{ show=(Lit "false"); showAxisTitle=(Lit "false") } })
    categoryAxis = @(@{ properties=@{ show=(Lit "true"); showAxisTitle=(Lit "false"); fontSize=(Lit "9D"); maxMarginFactor=(Lit "40D") } })
    dataPoint = @(@{ properties=@{ fill=(SolidLit "#156EB7") } })
    labels = @(@{ properties=@{ show=(Lit "true"); fontSize=(Lit "9.5D"); labelDisplayUnits=(Lit "1D") } })
}
$reportFiles["$sec2/visuals/p2_capilaridade/visual.json"] = New-VisualBase "p2_capilaridade" 16 182 694 310 1000 "clusteredBarChart" $qCap $objCap (CardContainer "Capilaridade de Malha: Aeroportos de Destino Atendidos por Empresa" "#FFFFFF" "#D9E4F4" "#213664" "'10'")

# Grafico B (Pagina 2): Yield — Valor Medio da Tarifa por Empresa
$qTar = @{
    queryState = @{
        Category = @{ projections = @(@{ field=(ColRef "Dimensao_Empresas_Aereas" "Empresa"); queryRef="Dimensao_Empresas_Aereas.Empresa"; active=$true }) }
        Y        = @{ projections = @(@{ field=(MeasRef "Fato_Tarifas" "Valor Médio da Tarifa"); queryRef="Fato_Tarifas.Valor Médio da Tarifa"; displayName="Tarifa Média" }) }
    }
    sortDefinition = @{ sort = @(@{ field=(MeasRef "Fato_Tarifas" "Valor Médio da Tarifa"); direction="Descending" }) }
}
$objTar = @{
    valueAxis = @(@{ properties=@{ show=(Lit "true"); showAxisTitle=(Lit "false"); fontSize=(Lit "8.5D") } })
    categoryAxis = @(@{ properties=@{ show=(Lit "true"); showAxisTitle=(Lit "false"); fontSize=(Lit "9D") } })
    dataPoint = @(@{ properties=@{ fill=(SolidLit "#213664") } })
    labels = @(@{ properties=@{ show=(Lit "true"); fontSize=(Lit "9.5D"); labelDisplayUnits=(Lit "1D") } })
}
$reportFiles["$sec2/visuals/p2_tarifa_emp/visual.json"] = New-VisualBase "p2_tarifa_emp" 726 182 698 310 1100 "clusteredColumnChart" $qTar $objTar (CardContainer "Posicionamento de Preço: Valor Médio da Tarifa (R$) por Empresa" "#FFFFFF" "#D9E4F4" "#213664" "'10'")

# Grafico C (Pagina 2): Evolucao Temporal Exclusiva da AZUL (Visual Level Filter AZU)
$qEvAz = @{
    queryState = @{
        Category = @{ projections = @(@{ field=(ColRef "Dimensao_Data" "Mes_Ano"); queryRef="Dimensao_Data.Mes_Ano"; active=$true }) }
        Y        = @{ projections = @(@{ field=(MeasRef "Fato_Tarifas" "Valor Faturado"); queryRef="Fato_Tarifas.Valor Faturado"; displayName="Valor Faturado (AZU)" }) }
        Y2       = @{ projections = @(@{ field=(MeasRef "Fato_Tarifas" "Valor Médio da Tarifa"); queryRef="Fato_Tarifas.Valor Médio da Tarifa"; displayName="Tarifa Média (AZU)" }) }
    }
    sortDefinition = @{ sort = @(@{ field=(ColRef "Dimensao_Data" "Mes_Ano"); direction="Ascending" }) }
}
$objEvAz = @{
    valueAxis = @(@{ properties=@{ show=(Lit "true"); showAxisTitle=(Lit "false"); fontSize=(Lit "8D"); secShow=(Lit "true"); secShowAxisTitle=(Lit "false"); secFontSize=(Lit "8D") } })
    categoryAxis = @(@{ properties=@{ show=(Lit "true"); showAxisTitle=(Lit "false"); fontSize=(Lit "8.5D") } })
    dataPoint = @(
        @{ properties=@{ fill=(SolidLit "#156EB7") }; selector=@{ metadata="Fato_Tarifas.Valor Faturado" } },
        @{ properties=@{ fill=(SolidLit "#C92A2A") }; selector=@{ metadata="Fato_Tarifas.Valor Médio da Tarifa" } }
    )
    lineStyles = @(@{ properties=@{ showMarker=(Lit "true"); markerSize=(Lit "5D"); strokeWidth=(Lit "3D") } })
    legend = @(@{ properties=@{ show=(Lit "true"); position=(Lit "'Top'"); fontSize=(Lit "8.5D") } })
}
$fltAzu = @{
    filters = @(@{
        name = "flt_azu_only"
        field = (ColRef "Dimensao_Empresas_Aereas" "EMPRESA_SIGLA")
        type = "Categorical"
        filter = @{
            Version = 2
            From = @(@{ Name="d"; Entity="Dimensao_Empresas_Aereas"; Type=0 })
            Where = @(@{ Condition=@{ In=@{ Expressions=@(@{ Column=@{ Expression=@{ SourceRef=@{ Source="d" } }; Property="EMPRESA_SIGLA" } }); Values=@(@(@{ Literal=@{ Value="'AZU'" } })) } } })
        }
    })
}
$visEvAzuObj = @{
    '$schema' = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.15.0/schema.json"
    name = "p2_evolucao_azu"
    position = @{ x=16; y=506; width=600; height=402; z=1200; tabOrder=1200 }
    visual = @{ visualType="lineClusteredColumnComboChart"; drillFilterOtherVisuals=$true; query=$qEvAz; objects=$objEvAz; visualContainerObjects=(CardContainer "AZUL (AZU): Faturamento Mensal × Queda da Tarifa Média em Abr–Mai" "#FFFFFF" "#D9E4F4" "#213664" "'10'") }
    filterConfig = $fltAzu
}
$reportFiles["$sec2/visuals/p2_evolucao_azu/visual.json"] = ($visEvAzuObj | ConvertTo-Json -Depth 25)

# Grafico D (Pagina 2): Tabela Comparativa das Companhias + Resumo Executivo
$qComp = @{
    queryState = @{
        Values = @{
            projections = @(
                @{ field=(ColRef "Dimensao_Empresas_Aereas" "EMPRESA_NOME"); queryRef="Dimensao_Empresas_Aereas.EMPRESA_NOME"; displayName="Nome da Empresa Aérea" },
                @{ field=(ColRef "Dimensao_Empresas_Aereas" "EMPRESA_SIGLA"); queryRef="Dimensao_Empresas_Aereas.EMPRESA_SIGLA"; displayName="Sigla" },
                @{ field=(MeasRef "Fato_Tarifas" "Qtd Aeroportos Destino Atendidos"); queryRef="Fato_Tarifas.Qtd Aeroportos Destino Atendidos"; displayName="Aerop. Destino" },
                @{ field=(MeasRef "Fato_Tarifas" "Valor Médio da Tarifa"); queryRef="Fato_Tarifas.Valor Médio da Tarifa"; displayName="Tarifa Média" },
                @{ field=(MeasRef "Fato_Tarifas" "Quantidade de Clientes"); queryRef="Fato_Tarifas.Quantidade de Clientes"; displayName="Qtd. Clientes" },
                @{ field=(MeasRef "Fato_Tarifas" "Valor Faturado"); queryRef="Fato_Tarifas.Valor Faturado"; displayName="Valor Faturado" },
                @{ field=(MeasRef "Fato_Tarifas" "Crescimento do Valor Faturado em relação ao Mês Anterior"); queryRef="Fato_Tarifas.Crescimento do Valor Faturado em relação ao Mês Anterior"; displayName="Cresc. MoM" }
            )
        }
    }
    sortDefinition = @{ sort = @(@{ field=(MeasRef "Fato_Tarifas" "Valor Faturado"); direction="Descending" }) }
}
$objComp = @{
    values = @(@{ properties=@{ fontSize=(Lit "8.5D"); backColorPrimary=(SolidLit "#FFFFFF"); backColorSecondary=(SolidLit "#F4F7FC"); fontColorPrimary=(SolidLit "#202020"); fontColorSecondary=(SolidLit "#202020") } })
    columnHeaders = @(@{ properties=@{ fontFamily=(Lit "'Segoe UI Semibold'"); fontSize=(Lit "9D"); backColor=(SolidLit "#213664"); fontColor=(SolidLit "#FFFFFF") } })
    grid = @(@{ properties=@{ gridHorizontal=(Lit "true"); gridVertical=(Lit "false"); gridHorizontalColor=(SolidLit "#D9E4F4"); outlineColor=(SolidLit "#156EB7"); outlineWeight=(Lit "1D") } })
    total = @(@{ properties=@{ totals=(Lit "true"); fontSize=(Lit "9D"); backColor=(SolidLit "#D9E4F4"); fontColor=(SolidLit "#213664") } })
}
$reportFiles["$sec2/visuals/p2_tabela_comp/visual.json"] = New-VisualBase "p2_tabela_comp" 630 506 794 402 1300 "tableEx" $qComp $objComp (CardContainer "Comparativo Executivo por Companhia Aérea (Jan–Mai/2024)" "#FFFFFF" "#D9E4F4" "#213664" "'10'")

# ==============================================================================
# 3. EMPACOTAR TEMPLATE .PBIT COMPLETO EM ZIP VALIDO
# ==============================================================================
if (Test-Path $pbitPath) { Remove-Item $pbitPath -Force }
$zOut = [System.IO.Compression.ZipFile]::Open($pbitPath, [System.IO.Compression.ZipArchiveMode]::Create)
$zTp3 = [System.IO.Compression.ZipFile]::OpenRead($tp3Pbix)

function Write-ZipText($arc, $entryName, $text, $encoding) {
    $e = $arc.CreateEntry($entryName, [System.IO.Compression.CompressionLevel]::Optimal)
    $bytes = $encoding.GetBytes($text)
    $s = $e.Open(); $s.Write($bytes, 0, $bytes.Length); $s.Close()
}
function Write-ZipBytes($arc, $entryName, $bytes) {
    $e = $arc.CreateEntry($entryName, [System.IO.Compression.CompressionLevel]::Optimal)
    $s = $e.Open(); $s.Write($bytes, 0, $bytes.Length); $s.Close()
}

$utf16NoBom = New-Object System.Text.UnicodeEncoding($false, $false)
$utf8NoBom  = New-Object System.Text.UTF8Encoding($false)

Write-ZipText $zOut "[Content_Types].xml" '<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="json" ContentType="" /><Default Extension="png" ContentType="" /><Override PartName="/Version" ContentType="" /><Override PartName="/Settings" ContentType="application/json" /><Override PartName="/Metadata" ContentType="application/json" /><Override PartName="/DataModelSchema" ContentType="application/json" /></Types>' $utf8NoBom
Write-ZipText $zOut "Version" "1.32" $utf16NoBom
Write-ZipText $zOut "Settings" '{"Version":1,"ReportSettings":{},"QueriesSettings":{"TypeDetectionEnabled":true,"RelationshipImportEnabled":true,"Version":"2.70.5494.701"}}' $utf16NoBom
Write-ZipText $zOut "Metadata" '{"Version":5,"AutoCreatedRelationships":[],"CreatedFrom":"Cloud","CreatedFromRelease":"2026.11"}' $utf16NoBom
Write-ZipText $zOut "DataModelSchema" $dataModelSchemaJson $utf16NoBom

# Copiar BaseTheme CY18SU07 e Tema_Infnet.json do TP3 + Logo Infnet
foreach ($resName in @("Report/StaticResources/SharedResources/BaseThemes/CY18SU07.json", "Report/StaticResources/RegisteredResources/Tema_Infnet.json")) {
    $tp3Entry = $zTp3.GetEntry($resName)
    $ms = New-Object System.IO.MemoryStream
    $es = $tp3Entry.Open(); $es.CopyTo($ms); $es.Close()
    Write-ZipBytes $zOut $resName ($ms.ToArray())
    $ms.Dispose()
}
$logoBytes = [System.IO.File]::ReadAllBytes((Join-Path $root "assets\logo_infnet_ssrs.png"))
Write-ZipBytes $zOut "Report/StaticResources/RegisteredResources/logo_infnet_pbi.png" $logoBytes

foreach ($kv in $reportFiles.GetEnumerator()) {
    Write-ZipText $zOut $kv.Key $kv.Value $utf8NoBom
}

$zTp3.Dispose()
$zOut.Dispose()
Write-Host ("Template .PBIT gerado com sucesso: {0} ({1:N0} bytes)" -f $pbitPath, (Get-Item $pbitPath).Length)
