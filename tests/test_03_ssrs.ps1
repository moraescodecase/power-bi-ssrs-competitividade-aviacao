$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

Write-Host "=== PORTAO DE TESTE - ETAPA 3 (SSRS) ==="
$root = "."
$rdlName = "Relatorio_Competitividade_Rotas"
$rdlPath = Join-Path $root "$rdlName.rdl"
$baseApi = "http://localhost/Reports/api/v2.0"

# 1. Validar XML do .rdl local
[xml]$rdl = Get-Content $rdlPath -Raw -Encoding UTF8
$ds = $rdl.Report.DataSets.DataSet | Where-Object { $_.Name -eq "CompetitividadeRotas" }
$fields = @($ds.Fields.Field | ForEach-Object { $_.Name })
$reqFields = @("Codigo_Empresa","Nome_Empresa_Aerea","Nome_Aeroporto_Origem","Estado_Aeroporto_Origem","Nome_Aeroporto_Destino","Estado_Aeroporto_Destino","Quantidade_Clientes","Valor_Faturado")
foreach ($rf in $reqFields) {
    if ($fields -notcontains $rf) { throw "FALHA: Campo obrigatorio ausente no DataSet SQL: $rf" }
}
Write-Host "[OK] Todos os 8 campos obrigatorios presentes no DataSet CompetitividadeRotas"

$params = @($rdl.Report.ReportParameters.ReportParameter | ForEach-Object { $_.Name })
foreach ($rp in @("NomeEmpresaAerea","NomeAeroportoOrigem","NomeAeroportoDestino")) {
    if ($params -notcontains $rp) { throw "FALHA: Parametro ausente no RDL: $rp" }
}
Write-Host "[OK] Todos os 3 filtros configurados: $($params -join ', ')"

# Validar 5 colunas no Tablix
$tablix = $rdl.Report.ReportSections.ReportSection.Body.ReportItems.Tablix
$colCount = @($tablix.TablixBody.TablixColumns.TablixColumn).Count
if ($colCount -ne 5) { throw "FALHA: Esperadas 5 colunas no Tablix, encontradas: $colCount" }
Write-Host "[OK] Tablix contem exatamente 5 colunas conforme solicitado"

# Validar logo Infnet embutida
$img = $rdl.Report.EmbeddedImages.EmbeddedImage | Where-Object { $_.Name -eq "LogoInfnet" }
if (-not $img) { throw "FALHA: LogoInfnet ausente em EmbeddedImages" }
Write-Host "[OK] LogoInfnet embutida no RDL"

# 2. Validar catalogo ao vivo no SSRS REST API
$rpt = (Invoke-RestMethod "$baseApi/Reports" -UseDefaultCredentials).value | Where-Object { $_.Name -eq $rdlName } | Select-Object -First 1
if (-not $rpt) { throw "FALHA: Relatorio nao encontrado no catalogo SSRS" }
$ssrsParams = (Invoke-RestMethod "$baseApi/Reports($($rpt.Id))/ParameterDefinitions" -UseDefaultCredentials).value
if ($ssrsParams.Count -ne 3) { throw "FALHA: SSRS reportou $($ssrsParams.Count) parametros (esperado 3)" }
Write-Host "[OK] SSRS reconheceu relatorio publicado (/$( $rpt.Name )) e seus 3 parametros"

# 3. Testar exportacao PDF nativa do SSRS (primeiras verificacoes)
$pdfTest = Join-Path $root "src\_tmp_ssrs_test.pdf"
Invoke-WebRequest -Uri "http://localhost/ReportServer?/$rdlName&rs:Command=Render&rs:Format=PDF" -UseDefaultCredentials -OutFile $pdfTest
$pdfSig = [System.Text.Encoding]::ASCII.GetString((Get-Content $pdfTest -Encoding Byte -TotalCount 5))
$pdfLen = (Get-Item $pdfTest).Length
Remove-Item $pdfTest -Force -ErrorAction SilentlyContinue
if ($pdfSig -ne "%PDF-" -or $pdfLen -lt 50000) { throw "FALHA: Exportacao PDF nativa SSRS invalida ($pdfSig, $pdfLen bytes)" }
Write-Host ("[OK] Renderizacao PDF nativa do SSRS OK ({0:N0} bytes)" -f $pdfLen)

# 4. Validar prints da Etapa 3
foreach ($p in @("prints\p3_02_ssrs_render_pagina1.png","prints\p3_03_ssrs_filtrado.png","prints\p3_04_ssrs_portal_live.png","prints\p3_05_ssrs_portal_catalogo.png")) {
    $fp = Join-Path $root $p
    if (-not (Test-Path $fp) -or (Get-Item $fp).Length -lt 25000) { throw "FALHA: Print SSRS ausente ou invalido: $fp" }
    $im = [System.Drawing.Image]::FromFile($fp)
    Write-Host ("[OK] {0} | {1}x{2} px | {3:N0} bytes" -f $p, $im.Width, $im.Height, (Get-Item $fp).Length)
    $im.Dispose()
}

Write-Host "ETAPA 3 VALIDADA COM SUCESSO (100% PASS)."
