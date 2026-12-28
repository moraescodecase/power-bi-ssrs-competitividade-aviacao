$ErrorActionPreference = "Stop"

Write-Host "=== PORTAO DE TESTE - ETAPA 1 ==="
$root = "."
$reqFiles = @(
    "dados\202401.CSV",
    "dados\202402.CSV",
    "dados\202403.CSV",
    "dados\202404.CSV",
    "dados\202405.CSV",
    "dados\AerodromosPublicos.csv",
    "dados\Empesas Aéreas.xlsx",
    "assets\logo_infnet.png",
    "assets\logo_infnet_ssrs.png"
)
foreach ($f in $reqFiles) {
    $fp = Join-Path $root $f
    if (-not (Test-Path $fp)) { throw "FALHA: Arquivo ausente: $fp" }
    Write-Host "[OK] Arquivo presente: $f"
}

$sqlTest = @"
SET NOCOUNT ON;
SELECT
    (SELECT COUNT(*) FROM dbo.Dim_Empresas_Aereas)    AS Qtd_Empresas,
    (SELECT COUNT(*) FROM dbo.Dim_Aerodromos_Publicos) AS Qtd_Aerodromos,
    (SELECT COUNT(*) FROM dbo.Fato_Tarifas_202405)     AS Qtd_Linhas_Fato;

WITH Qry_SSRS AS (
    SELECT
        f.EMPRESA                                                     AS Codigo_Empresa,
        COALESCE(e.EMPRESA_NOME, f.EMPRESA)                           AS Nome_Empresa_Aerea,
        COALESCE(ao.Nome, N'Aeródromo ' + f.ORIGEM)                   AS Nome_Aeroporto_Origem,
        COALESCE(NULLIF(LTRIM(RTRIM(ao.UF)), N''), N'Não Cadastrado') AS Estado_Aeroporto_Origem,
        COALESCE(ad.Nome, N'Aeródromo ' + f.DESTINO)                  AS Nome_Aeroporto_Destino,
        COALESCE(NULLIF(LTRIM(RTRIM(ad.UF)), N''), N'Não Cadastrado') AS Estado_Aeroporto_Destino,
        SUM(CAST(f.ASSENTOS AS BIGINT))                               AS Quantidade_Clientes,
        SUM(CAST(f.TARIFA * f.ASSENTOS AS DECIMAL(18,2)))             AS Valor_Faturado
    FROM dbo.Fato_Tarifas_202405 AS f
    LEFT JOIN dbo.Dim_Empresas_Aereas     AS e  ON f.EMPRESA = e.EMPRESA_SIGLA
    LEFT JOIN dbo.Dim_Aerodromos_Publicos AS ao ON f.ORIGEM  = ao.Codigo_OACI
    LEFT JOIN dbo.Dim_Aerodromos_Publicos AS ad ON f.DESTINO = ad.Codigo_OACI
    GROUP BY
        f.EMPRESA,
        COALESCE(e.EMPRESA_NOME, f.EMPRESA),
        COALESCE(ao.Nome, N'Aeródromo ' + f.ORIGEM),
        COALESCE(NULLIF(LTRIM(RTRIM(ao.UF)), N''), N'Não Cadastrado'),
        COALESCE(ad.Nome, N'Aeródromo ' + f.DESTINO),
        COALESCE(NULLIF(LTRIM(RTRIM(ad.UF)), N''), N'Não Cadastrado')
)
SELECT
    COUNT(*) AS Qtd_Rotas_Agrupadas,
    SUM(Quantidade_Clientes) AS Total_Clientes_SSRS,
    SUM(Valor_Faturado) AS Total_Faturado_SSRS
FROM Qry_SSRS;
"@

$out = sqlcmd -S localhost -E -d DW_XPTO_Aviacao -h -1 -s "|" -W -Q $sqlTest
if ($LASTEXITCODE -ne 0) { throw "FALHA na execucao de validacao SQL." }
$lines = $out | Where-Object { $_ -match '\|' }
if ($lines.Count -lt 2) { throw "FALHA: Saida SQL inesperada: $($out -join "`n")" }

$p1 = $lines[0].Split('|')
$p2 = $lines[1].Split('|')

$qtdEmp   = [int]$p1[0]
$qtdAero  = [int]$p1[1]
$qtdFato  = [int]$p1[2]
$qtdRotas = [int]$p2[0]
$totCli   = [long]$p2[1]
$totFat   = $p2[2].Trim()

Write-Host "Dim_Empresas_Aereas   = $qtdEmp (esperado: 306)"
Write-Host "Dim_Aerodromos_Pub    = $qtdAero (esperado: 497)"
Write-Host "Fato_Tarifas_202405   = $qtdFato (esperado: 639314)"
Write-Host "Rotas SSRS agrupadas  = $qtdRotas"
Write-Host "Total Clientes SSRS   = $totCli (esperado: 2855645)"
Write-Host "Total Faturado SSRS   = $totFat (esperado: 1525842241.86)"

if ($qtdEmp -ne 306) { throw "FALHA: Dim_Empresas_Aereas != 306" }
if ($qtdAero -ne 497) { throw "FALHA: Dim_Aerodromos_Publicos != 497" }
if ($qtdFato -ne 639314) { throw "FALHA: Fato_Tarifas_202405 != 639314" }
if ($totCli -ne 2855645) { throw "FALHA: Total Clientes SSRS != 2855645" }
if ($totFat -ne "1525842241.86") { throw "FALHA: Total Faturado SSRS != 1525842241.86" }

$freeGB = (Get-PSDrive C).Free / 1GB
Write-Host ("Espaco livre C: = {0:N2} GB (esperado > 0.85 GB)" -f $freeGB)
if ($freeGB -le 0.85) { throw "FALHA: Espaco em disco abaixo do limite de seguranca!" }

Write-Host "ETAPA 1 VALIDADA COM SUCESSO (100% PASS)."
