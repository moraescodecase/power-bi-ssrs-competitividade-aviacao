$ErrorActionPreference = "Stop"
Add-Type -Path "C:\Program Files (x86)\Microsoft SQL Server Management Studio 18\Common7\IDE\Microsoft.AnalysisServices.Core.dll"
Add-Type -Path "C:\Program Files (x86)\Microsoft SQL Server Management Studio 18\Common7\IDE\Microsoft.AnalysisServices.Tabular.dll"
Add-Type -Path "C:\Program Files (x86)\Microsoft SQL Server Management Studio 18\Common7\IDE\Microsoft.AnalysisServices.AdomdClient.dll"

Write-Host "=== PORTAO DE TESTE DAX AO VIVO (AS ENGINE POWER BI DESKTOP) ==="
$wsRoot = Join-Path $env:LOCALAPPDATA "Microsoft\Power BI Desktop\AnalysisServicesWorkspaces"
$portFile = Get-ChildItem $wsRoot -Recurse -Filter "msmdsrv.port.txt" -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
if (-not $portFile) { throw "FALHA: Nenhuma instancia ativa do Analysis Services do Power BI Desktop encontrada em $wsRoot" }

$port = (Get-Content $portFile.FullName -Encoding Unicode).Trim()
Write-Host "Conectando ao AS local em localhost:$port..."

$svr = New-Object Microsoft.AnalysisServices.Tabular.Server
$svr.Connect("Data Source=localhost:$port")
$targetDb = $svr.Databases | Where-Object { $_.Model.Tables.Count -gt 0 } | Select-Object -First 1
if (-not $targetDb) { throw "FALHA: Nenhum database com tabelas carregado em localhost:$port" }
$dbId = $targetDb.Name
Write-Host "Database ativo: $dbId (Compat=$($targetDb.CompatibilityLevel) | Tabelas=$($targetDb.Model.Tables.Count) | Exprs=$($targetDb.Model.Expressions.Count) | Rels=$($targetDb.Model.Relationships.Count))"
foreach ($t in $targetDb.Model.Tables) {
    $st = ($t.Partitions | ForEach-Object { "$($_.State)" }) -join ","
    Write-Host "  Tabela: $($t.Name) | Estado: $st"
}
$svr.Disconnect()

$conn = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection("Data Source=localhost:$port;Initial Catalog=$dbId")
$conn.Open()

function Invoke-Dax($dax) {
    $cmd = $conn.CreateCommand()
    $cmd.CommandText = $dax
    $da = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdDataAdapter($cmd)
    $ds = New-Object System.Data.DataSet
    $ds.EnforceConstraints = $false
    $null = $da.Fill($ds)
    return ,$ds.Tables[0]
}

# 1. Verificar tabelas e contagens de linhas carregadas
$dtTables = Invoke-Dax @"
EVALUATE
ROW(
    "Rows_Fato", COUNTROWS('Fato_Tarifas'),
    "Rows_Empresas", COUNTROWS('Dimensao_Empresas_Aereas'),
    "Rows_Orig", COUNTROWS('Dimensao_Aerodromos_Origem'),
    "Rows_Dest", COUNTROWS('Dimensao_Aerodromos_Destino'),
    "Rows_Data", COUNTROWS('Dimensao_Data')
)
"@
$rT = $dtTables.Rows[0]
Write-Host ("Contagens DAX: Fato={0} | Emp={1} | Orig={2} | Dest={3} | Data={4}" -f $rT[0], $rT[1], $rT[2], $rT[3], $rT[4])
if ([long]$rT[0] -ne 2779662) { throw "FALHA: Rows_Fato = $($rT[0]) (esperado 2779662)" }
if ([long]$rT[4] -ne 152)     { throw "FALHA: Rows_Data = $($rT[4]) (esperado 152 dias de 01/01 a 31/05/2024)" }

# 2. Verificar as 5 medidas principais no periodo total e no mes mais recente
$dtKpi = Invoke-Dax @"
EVALUATE
ROW(
    "Tot_Cli", [Quantidade de Clientes],
    "Tot_Fat", ROUND([Valor Faturado], 2),
    "Tot_Tar", ROUND([Valor Médio da Tarifa], 2),
    "Rec_Cli", [Quantidade de Clientes (Mês Recente)],
    "Rec_Fat", ROUND([Valor Faturado (Mês Recente)], 2),
    "Rec_Tar", ROUND([Valor Médio da Tarifa (Mês Recente)], 2),
    "Rec_Cresc_Cli", ROUND([Crescimento da Quantidade de Clientes em relação ao Mês Anterior], 4),
    "Rec_Cresc_Fat", ROUND([Crescimento do Valor Faturado em relação ao Mês Anterior], 4)
)
"@
$k = $dtKpi.Rows[0]
$totCli = [long]$k[0]; $totFat = [decimal]$k[1]; $totTar = [decimal]$k[2]
$recCli = [long]$k[3]; $recFat = [decimal]$k[4]; $recTar = [decimal]$k[5]
$crescCli = [double]$k[6]; $crescFat = [double]$k[7]
Write-Host ("Total Periodo: Clientes={0} | Faturado={1} | TarMed={2}" -f $totCli, $totFat, $totTar)
Write-Host ("Maio/2024    : Clientes={0} ({1:P2}) | Faturado={2} ({3:P2}) | TarMed={4}" -f $recCli, $crescCli, $recFat, $crescFat, $recTar)

if ($totCli -ne 12426967) { throw "FALHA: Tot_Cli != 12426967" }
if ([math]::Abs($totFat - 7203852393.66) -gt 0.5) { throw "FALHA: Tot_Fat != 7203852393.66" }
if ($recCli -ne 2855645) { throw "FALHA: Rec_Cli != 2855645" }
if ([math]::Abs($recFat - 1525842241.86) -gt 0.5) { throw "FALHA: Rec_Fat != 1525842241.86" }
if ($crescCli -le 0) { throw "FALHA: Crescimento clientes Maio deveria ser positivo (+2.57%)" }
if ($crescFat -ge 0) { throw "FALHA: Crescimento faturamento Maio deveria ser negativo (-0.97%)" }

# 3. Extrair metrica real por empresa + evolucao mensal AZU (para Storytelling)
$dtEmp = Invoke-Dax @"
EVALUATE
SUMMARIZECOLUMNS(
    'Dimensao_Empresas_Aereas'[EMPRESA_SIGLA],
    'Dimensao_Empresas_Aereas'[Empresa],
    "Cli", [Quantidade de Clientes],
    "Fat", ROUND([Valor Faturado], 2),
    "Tar", ROUND([Valor Médio da Tarifa], 2),
    "Destinos", [Qtd Aeroportos Destino Atendidos],
    "CrescFatMoM", ROUND([Crescimento do Valor Faturado em relação ao Mês Anterior], 4),
    "CrescCliMoM", ROUND([Crescimento da Quantidade de Clientes em relação ao Mês Anterior], 4)
)
ORDER BY [Fat] DESC
"@
Write-Host "=== RESUMO POR EMPRESA (VIA DAX) ==="
$dtEmp | Format-Table -AutoSize

# 4. Verificar evolucao mensal geral e da AZU
$dtMes = Invoke-Dax @"
EVALUATE
SUMMARIZECOLUMNS(
    'Dimensao_Data'[Ano_Mes_Ordem],
    'Dimensao_Data'[Mes_Ano],
    "Cli", [Quantidade de Clientes],
    "Fat", ROUND([Valor Faturado], 2),
    "Tar", ROUND([Valor Médio da Tarifa], 2),
    "AZU_Fat", ROUND(CALCULATE([Valor Faturado], 'Dimensao_Empresas_Aereas'[EMPRESA_SIGLA] = "AZU"), 2),
    "AZU_Cli", CALCULATE([Quantidade de Clientes], 'Dimensao_Empresas_Aereas'[EMPRESA_SIGLA] = "AZU"),
    "AZU_Tar", ROUND(CALCULATE([Valor Médio da Tarifa], 'Dimensao_Empresas_Aereas'[EMPRESA_SIGLA] = "AZU"), 2)
)
ORDER BY 'Dimensao_Data'[Ano_Mes_Ordem] ASC
"@
Write-Host "=== EVOLUCAO MENSAL MERCADO E PERSONA AZU (VIA DAX) ==="
$dtMes | Format-Table -AutoSize

# 5. Verificar zero (Em branco) em UF Destino e Origem via relacionamento estrela
$dtUfCheck = Invoke-Dax @"
EVALUATE
FILTER(
    SUMMARIZECOLUMNS('Dimensao_Aerodromos_Destino'[UF_Destino], "Cli", [Quantidade de Clientes]),
    ISBLANK('Dimensao_Aerodromos_Destino'[UF_Destino])
)
"@
if ($dtUfCheck.Rows.Count -gt 0) { throw "FALHA: Existem chaves orfas (Em branco) em Dimensao_Aerodromos_Destino!" }
Write-Host "[OK] Zero registros em branco no relacionamento Estrela de Destinos!"

$conn.Close()
Write-Host "PORTAO DAX VALIDADO COM SUCESSO (100% PASS)."
