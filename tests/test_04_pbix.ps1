$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

Write-Host "=== PORTAO DE TESTE - ETAPA 4 (.PBIX FINAL) ==="
$pbixPath = ".\powerbi\Relatorio_Competitividade_Aviacao.pbix"
if (-not (Test-Path $pbixPath)) { throw "FALHA: Arquivo .pbix nao encontrado em $pbixPath" }
$sz = (Get-Item $pbixPath).Length
Write-Host ("Arquivo .pbix encontrado: {0:N0} bytes" -f $sz)
if ($sz -lt 500000) { throw "FALHA: Arquivo .pbix muito pequeno ($sz bytes)" }

$z = [System.IO.Compression.ZipFile]::OpenRead($pbixPath)
$entries = $z.Entries | ForEach-Object { $_.FullName }
$dm = $z.GetEntry("DataModel")
if (-not $dm -or $dm.Length -lt 1000000) {
    $z.Dispose()
    throw "FALHA: Stream DataModel ausente ou vazio no .pbix (esperado > 1 MB)"
}
Write-Host ("Stream DataModel populado: {0:N0} bytes" -f $dm.Length)

$hasPbir = ($entries -contains "Report/definition/pages/pages.json")
$hasP1   = ($entries -contains "Report/definition/pages/ReportSectionPanorama/page.json")
$hasP2   = ($entries -contains "Report/definition/pages/ReportSectionStorytelling/page.json")
$hasLogo = ($entries -contains "Report/StaticResources/RegisteredResources/logo_infnet_pbi.png")
$hasTema = ($entries -contains "Report/StaticResources/RegisteredResources/Tema_Infnet.json")
Write-Host "PBIR=$hasPbir | Page1=$hasP1 | Page2=$hasP2 | Logo=$hasLogo | Tema=$hasTema"
if (-not ($hasPbir -and $hasP1 -and $hasP2 -and $hasLogo -and $hasTema)) {
    $z.Dispose()
    throw "FALHA: Estrutura PBIR 2.0 / recursos Infnet incompleta no .pbix"
}
$z.Dispose()

$freeGB = (Get-PSDrive C).Free / 1GB
Write-Host ("Espaco livre C: {0:N2} GB" -f $freeGB)
Write-Host "ETAPA 4 (.PBIX) VALIDADA COM SUCESSO (100% PASS)."
