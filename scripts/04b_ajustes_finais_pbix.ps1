$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$root = "."
$pbix = Join-Path $root "powerbi\Relatorio_Competitividade_Aviacao.pbix"
$tmp  = Join-Path $root "src\_patched_xpto.pbix"

# Encerrar PBIDesktop se estiver aberto para garantir escrita limpa do .pbix
$pbi = Get-Process PBIDesktop -ErrorAction SilentlyContinue
if ($pbi) {
    Write-Host "Fechando instancia atual do PBIDesktop (PID $($pbi.Id -join ',')) antes de atualizar o .pbix..."
    $pbi | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 2
}

if (Test-Path $tmp) { Remove-Item $tmp -Force }

$zIn  = [System.IO.Compression.ZipFile]::OpenRead($pbix)
$zOut = [System.IO.Compression.ZipFile]::Open($tmp, [System.IO.Compression.ZipArchiveMode]::Create)
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

foreach ($entry in $zIn.Entries) {
    # Remover SecurityBindings para que o Power BI Desktop regenere assinatura limpa ao abrir/salvar
    if ($entry.FullName -eq "SecurityBindings") { continue }

    $name = $entry.FullName
    if ($name -eq "Report/definition/pages/ReportSectionStorytelling/visuals/p2_evolucao_azu/visual.json") {
        $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        $txt = $sr.ReadToEnd(); $sr.Close()
        # Corrigir 2D array Values:[[]] -> Values:[[{"Literal":{"Value":"'AZU'"}}]]
        $txt = $txt.Replace('"Values":[[]]', '"Values":[[{"Literal":{"Value":"''AZU''"}}]]')
        if ($txt -notmatch "'AZU'") { throw "FALHA ao injetar filtro AZU em p2_evolucao_azu" }
        $bytes = $utf8NoBom.GetBytes($txt)
        $ne = $zOut.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
        $os = $ne.Open(); $os.Write($bytes, 0, $bytes.Length); $os.Close()
        Write-Host "[FIXED] p2_evolucao_azu filter Values=[[{AZU}]]"
    }
    elseif ($name -eq "Report/definition/pages/ReportSectionPanorama/visuals/p1_tabela_rotas/visual.json") {
        $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        $txt = $sr.ReadToEnd(); $sr.Close()
        $txt = $txt.Replace('"112D"', '"94D"').Replace('"235D"', '"208D"').Replace('"130D"', '"138D"').Replace('"100D"', '"118D"')
        $bytes = $utf8NoBom.GetBytes($txt)
        $ne = $zOut.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
        $os = $ne.Open(); $os.Write($bytes, 0, $bytes.Length); $os.Close()
        Write-Host "[POLISHED] p1_tabela_rotas larguras ajustadas sem corte na direita"
    }
    elseif ($name -in @(
        "Report/definition/pages/ReportSectionPanorama/visuals/p1_kpi_m_cli/visual.json",
        "Report/definition/pages/ReportSectionPanorama/visuals/p1_kpi_p_cli/visual.json"
    )) {
        $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        $txt = $sr.ReadToEnd(); $sr.Close()
        $txt = $txt.Replace('"labelDisplayUnits":{"expr":{"Literal":{"Value":"0D"}}}', '"labelDisplayUnits":{"expr":{"Literal":{"Value":"0D"}}},"labelPrecision":{"expr":{"Literal":{"Value":"2D"}}}')
        $bytes = $utf8NoBom.GetBytes($txt)
        $ne = $zOut.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
        $os = $ne.Open(); $os.Write($bytes, 0, $bytes.Length); $os.Close()
        Write-Host "[POLISHED] $name precisao 2 casas decimais (2.86 Mi / 12.43 Mi)"
    }
    elseif ($name -in @(
        "Report/definition/pages/ReportSectionPanorama/visuals/p1_hdr_tit/visual.json",
        "Report/definition/pages/ReportSectionStorytelling/visuals/p2_hdr_tit/visual.json"
    )) {
        $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        $txt = $sr.ReadToEnd(); $sr.Close()
        $txt = $txt.Replace('"height":56', '"height":62').Replace('"y":14', '"y":11').Replace('"fontSize":"17pt"', '"fontSize":"16pt"')
        $bytes = $utf8NoBom.GetBytes($txt)
        $ne = $zOut.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
        $os = $ne.Open(); $os.Write($bytes, 0, $bytes.Length); $os.Close()
        Write-Host "[POLISHED] $name sem barra de rolagem"
    }
    elseif ($name -in @(
        "Report/definition/pages/ReportSectionPanorama/visuals/p1_blk1_lbl/visual.json",
        "Report/definition/pages/ReportSectionPanorama/visuals/p1_blk2_lbl/visual.json"
    )) {
        $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        $txt = $sr.ReadToEnd(); $sr.Close()
        $txt = $txt.Replace('"height":22', '"height":26').Replace('"y":85', '"y":83').Replace('"fontSize":"8.5pt"', '"fontSize":"8pt"')
        $bytes = $utf8NoBom.GetBytes($txt)
        $ne = $zOut.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
        $os = $ne.Open(); $os.Write($bytes, 0, $bytes.Length); $os.Close()
        Write-Host "[POLISHED] $name sem barra de rolagem"
    }
    elseif ($name -eq "[Content_Types].xml") {
        $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        $txt = $sr.ReadToEnd(); $sr.Close()
        $txt = $txt.Replace('<Override PartName="/SecurityBindings" ContentType="" />', '')
        $bytes = $utf8NoBom.GetBytes($txt)
        $ne = $zOut.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
        $os = $ne.Open(); $os.Write($bytes, 0, $bytes.Length); $os.Close()
    }
    else {
        $ne = $zOut.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
        $is = $entry.Open(); $os = $ne.Open()
        $is.CopyTo($os)
        $os.Close(); $is.Close()
    }
}

$zIn.Dispose()
$zOut.Dispose()

Move-Item $tmp $pbix -Force
# Remover copia temporaria do .pbit na raiz para deixar apenas o .pbix oficial
Remove-Item (Join-Path $root "powerbi\Template_Competitividade_Aviacao.pbit") -Force -ErrorAction SilentlyContinue

# Verificar que p2_evolucao_azu tem o JSON correto
$zVer = [System.IO.Compression.ZipFile]::OpenRead($pbix)
$srV = New-Object System.IO.StreamReader($zVer.GetEntry("Report/definition/pages/ReportSectionStorytelling/visuals/p2_evolucao_azu/visual.json").Open(), [System.Text.Encoding]::UTF8)
$vTxt = $srV.ReadToEnd(); $srV.Close()
$zVer.Dispose()
if ($vTxt -notmatch '\[\[\{"Literal":\{"Value":"''AZU''"\}\}\]\]') {
    throw "FALHA de verificacao do filtro AZU em p2_evolucao_azu!"
}
Write-Host "[OK] Verificacao de JSON p2_evolucao_azu confirmada: Values=[[AZU]]!"
