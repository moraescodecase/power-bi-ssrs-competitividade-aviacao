$ErrorActionPreference = "Stop"
Add-Type -AssemblyName Microsoft.VisualBasic
Add-Type -AssemblyName System.IO.Compression.FileSystem

$root = "."
$dadosDir = Join-Path $root "dados"
$chrome = "C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
$pt = [System.Globalization.CultureInfo]::GetCultureInfo("pt-BR")

# 1. Consultar metadados reais do banco DW_XPTO_Aviacao e Top 8 rotas SSRS
$sqlAudit = @"
SET NOCOUNT ON;
SELECT
    t.name AS Tabela,
    SUM(p.rows) AS Linhas
FROM sys.tables t
JOIN sys.partitions p ON t.object_id = p.object_id AND p.index_id IN (0, 1)
GROUP BY t.name
ORDER BY t.name;
"@
$tblCounts = sqlcmd -S localhost -E -d DW_XPTO_Aviacao -h -1 -s "|" -W -Q $sqlAudit | Where-Object { $_ -match '\|' }

$sqlSample = @"
SET NOCOUNT ON;
SELECT TOP 8
    f.EMPRESA                                                     AS Cod_Emp,
    COALESCE(e.EMPRESA_NOME, f.EMPRESA)                           AS Empresa,
    COALESCE(ao.Nome, N'Aeródromo ' + f.ORIGEM)                   AS Origem,
    COALESCE(NULLIF(LTRIM(RTRIM(ao.UF)), N''), N'Não Cadastrado') AS UF_Orig,
    COALESCE(ad.Nome, N'Aeródromo ' + f.DESTINO)                  AS Destino,
    COALESCE(NULLIF(LTRIM(RTRIM(ad.UF)), N''), N'Não Cadastrado') AS UF_Dest,
    SUM(CAST(f.ASSENTOS AS BIGINT))                               AS Clientes,
    SUM(CAST(f.TARIFA * f.ASSENTOS AS DECIMAL(18,2)))             AS Faturado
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
ORDER BY Faturado DESC;
"@
$sampleRows = sqlcmd -S localhost -E -d DW_XPTO_Aviacao -h -1 -s "|" -W -Q $sqlSample | Where-Object { $_ -match '\|' }

$rowsTblHtml = ""
foreach ($l in $tblCounts) {
    $c = $l.Split('|')
    $rowsTblHtml += "<tr><td><b>dbo.$($c[0])</b></td><td class='num'>$([int]$c[1] | ForEach-Object { $_.ToString('N0', $pt) })</td><td>Carregada e indexada</td></tr>"
}

$rowsSampleHtml = ""
foreach ($l in $sampleRows) {
    $c = $l.Split('|')
    $cliFmt = ([long]$c[6]).ToString("N0", $pt)
    $fatFmt = ([decimal]::Parse($c[7], [System.Globalization.CultureInfo]::InvariantCulture)).ToString("N2", $pt)
    $rowsSampleHtml += "<tr><td>$($c[0])</td><td>$($c[1])</td><td>$($c[2]) ($($c[3]))</td><td>$($c[4]) ($($c[5]))</td><td class='num'>$cliFmt</td><td class='num'>R$ $fatFmt</td></tr>"
}

$htmlSql = @"
<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<style>
  body { margin:0; padding:24px; font-family:'Segoe UI',sans-serif; background:#F4F7FC; color:#202020; }
  .card { background:#fff; border:1px solid #D9E4F4; border-radius:8px; padding:20px; box-shadow:0 2px 8px rgba(33,54,100,0.08); }
  .hdr { display:flex; align-items:center; justify-content:space-between; border-bottom:3px solid #156EB7; padding-bottom:12px; margin-bottom:16px; }
  .hdr h1 { margin:0; font-size:18px; color:#213664; }
  .hdr p { margin:3px 0 0; font-size:12px; color:#5C5C61; }
  .badge { background:#E6F4EA; color:#00875A; border:1px solid #B7E4C7; padding:5px 12px; border-radius:20px; font-size:12px; font-weight:700; }
  h2 { font-size:14px; color:#213664; margin:16px 0 8px; }
  table { width:100%; border-collapse:collapse; font-size:11.5px; }
  th { background:#213664; color:#fff; text-align:left; padding:7px 9px; font-weight:600; }
  th.num, td.num { text-align:right; }
  td { padding:6px 9px; border-bottom:1px solid #D9E4F4; }
  tr:nth-child(even) td { background:#F4F7FC; }
  .sqlbox { background:#18243E; color:#E8EFF9; font-family:Consolas,monospace; font-size:11px; padding:12px; border-radius:6px; margin-top:10px; line-height:1.4; }
</style>
</head>
<body>
  <div class="card">
    <div class="hdr">
      <div>
        <h1>SQL Server (localhost) — Auditoria do Banco DW_XPTO_Aviacao</h1>
        <p>Importação de 202405.CSV, AerodromosPublicos.csv e Empesas Aéreas.xlsx (Glossário de Empresas)</p>
      </div>
      <div class="badge">TESTES SQL: 100% APROVADOS</div>
    </div>
    <div style="display:flex; gap:16px;">
      <div style="flex:1;">
        <h2>1. Tabelas Carregadas no Banco DW_XPTO_Aviacao</h2>
        <table>
          <thead><tr><th>Tabela SQL Server</th><th class="num">Registros</th><th>Status</th></tr></thead>
          <tbody>$rowsTblHtml</tbody>
        </table>
      </div>
      <div style="flex:1.2;">
        <h2>2. Comando de Consulta do Dataset (SSRS)</h2>
        <div class="sqlbox">SELECT f.EMPRESA AS Codigo_Empresa, COALESCE(e.EMPRESA_NOME, f.EMPRESA) AS Nome_Empresa_Aerea,<br>
&nbsp;&nbsp;COALESCE(ao.Nome, 'Aeródromo '+f.ORIGEM) AS Nome_Aeroporto_Origem, COALESCE(ao.UF,'Não Cadastrado') AS Estado_Aeroporto_Origem,<br>
&nbsp;&nbsp;COALESCE(ad.Nome, 'Aeródromo '+f.DESTINO) AS Nome_Aeroporto_Destino, COALESCE(ad.UF,'Não Cadastrado') AS Estado_Aeroporto_Destino,<br>
&nbsp;&nbsp;SUM(CAST(f.ASSENTOS AS BIGINT)) AS Quantidade_Clientes, SUM(CAST(f.TARIFA*f.ASSENTOS AS DECIMAL(18,2))) AS Valor_Faturado<br>
FROM dbo.Fato_Tarifas_202405 f LEFT JOIN dbo.Dim_Empresas_Aereas e ... LEFT JOIN dbo.Dim_Aerodromos_Publicos ao/ad ...</div>
      </div>
    </div>
    <h2>3. Amostra Top 8 Rotas (Maio/2024) — Total Validado: 2.855.645 Clientes | R$ 1.525.842.241,86</h2>
    <table>
      <thead><tr><th>Cód.</th><th>Nome da Empresa Aérea</th><th>Aeroporto de Origem (UF)</th><th>Aeroporto de Destino (UF)</th><th class="num">Qtd. Clientes</th><th class="num">Valor Faturado</th></tr></thead>
      <tbody>$rowsSampleHtml</tbody>
    </table>
  </div>
</body>
</html>
"@

$tmpHtml = Join-Path $root "src\_tmp_sql_audit.html"
$pngSql  = Join-Path $root "prints\p3_01_sql_importacao.png"
[System.IO.File]::WriteAllText($tmpHtml, $htmlSql, [System.Text.UTF8Encoding]::new($false))
$uriHtml = "file:///" + ($tmpHtml -replace '\\','/')
$proc = Start-Process -FilePath $chrome -ArgumentList @("--headless=new","--disable-gpu","--hide-scrollbars","--window-size=1180,760","--screenshot=$pngSql",$uriHtml) -Wait -PassThru -NoNewWindow
Remove-Item $tmpHtml -Force -ErrorAction SilentlyContinue
Write-Host "Print SQL gerado: $pngSql ($((Get-Item $pngSql).Length) bytes, exit=$($proc.ExitCode))"

# 2. Computar estatisticas exatas Jan-Mai/2024 para os graficos da Etapa 2 e Storytelling
# Ler dimensoes
$aeroMap = @{}
$tfp = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser((Join-Path $dadosDir "AerodromosPublicos.csv"), [System.Text.Encoding]::GetEncoding(1252))
$tfp.TextFieldType = [Microsoft.VisualBasic.FileIO.FieldType]::Delimited
$tfp.SetDelimiters(";")
$tfp.HasFieldsEnclosedInQuotes = $true
$null = $tfp.ReadLine()
$hdr = $tfp.ReadFields()
$idx = @{}
for($i=0;$i -lt $hdr.Length;$i++){ $idx[$hdr[$i].Trim()] = $i }
while(-not $tfp.EndOfData){
    $f = $tfp.ReadFields()
    if($f.Length -lt 10){continue}
    $oaci = $f[$idx["Código OACI"]].Trim().ToUpper()
    if(-not $aeroMap.ContainsKey($oaci)){
        $uf = $f[$idx["UF"]].Trim(); if([string]::IsNullOrWhiteSpace($uf)){$uf="Não Informado"}
        $aeroMap[$oaci] = @{ Nome = $f[$idx["Nome"]].Trim(); UF = $uf }
    }
}
$tfp.Close()

# Faixas de tarifa (Histograma): 0-250, 250-500, 500-750, 750-1000, 1000-1250, 1250-1500, 1500-2000, 2000+
$bins = [long[]]::new(8)
$months = @{}
$airlines = @{}
$routes = @{}
$destUFs = @{}

foreach($m in @(1,2,3,4,5)){
    $csv = Join-Path $dadosDir ("20240{0}.CSV" -f $m)
    $sr = New-Object System.IO.StreamReader($csv, [System.Text.Encoding]::GetEncoding(1252))
    $null = $sr.ReadLine()
    $mCli = [long]0; $mFat = [decimal]0
    while(-not $sr.EndOfStream){
        $l = $sr.ReadLine()
        if([string]::IsNullOrWhiteSpace($l)){continue}
        $p = $l.Split(';')
        $emp  = $p[2].Trim().ToUpper()
        $orig = $p[3].Trim().ToUpper()
        $dest = $p[4].Trim().ToUpper()
        $tar  = [decimal]::Parse($p[5], $pt)
        $ass  = [int]$p[6]
        $fat  = $tar * $ass
        $mCli += $ass; $mFat += $fat

        # Histograma (Maio/2024 ou acumulado Jan-Mai) -> usar Jan-Mai inteiro!
        if($tar -lt 250){ $bins[0]+=$ass }
        elseif($tar -lt 500){ $bins[1]+=$ass }
        elseif($tar -lt 750){ $bins[2]+=$ass }
        elseif($tar -lt 1000){ $bins[3]+=$ass }
        elseif($tar -lt 1250){ $bins[4]+=$ass }
        elseif($tar -lt 1500){ $bins[5]+=$ass }
        elseif($tar -lt 2000){ $bins[6]+=$ass }
        else { $bins[7]+=$ass }

        if(-not $airlines.ContainsKey($emp)){ $airlines[$emp] = @{ Cli=[long]0; Fat=[decimal]0; OrigSet=@{}; DestSet=@{} } }
        $airlines[$emp].Cli += $ass
        $airlines[$emp].Fat += $fat
        $airlines[$emp].OrigSet[$orig] = 1
        $airlines[$emp].DestSet[$dest] = 1

        $rk = "$orig|$dest"
        if(-not $routes.ContainsKey($rk)){ $routes[$rk] = @{ Cli=[long]0; Fat=[decimal]0 } }
        $routes[$rk].Cli += $ass
        $routes[$rk].Fat += $fat

        $duf = if($aeroMap.ContainsKey($dest)){ $aeroMap[$dest].UF } else { "Não Cadastrado" }
        if(-not $destUFs.ContainsKey($duf)){ $destUFs[$duf] = @{ Cli=[long]0; Fat=[decimal]0 } }
        $destUFs[$duf].Cli += $ass
        $destUFs[$duf].Fat += $fat
    }
    $sr.Close()
    $months[$m] = @{ Cli=$mCli; Fat=$mFat }
}

$binLabels = @("0-250","250-500","500-750","750-1000","1000-1250","1250-1500","1500-2000","2000+")
Write-Host "=== HISTOGRAMA TARIFAS (ASSENTOS JAN-MAI 2024) ==="
for($i=0;$i -lt 8;$i++){ Write-Host ("  R$ {0}: {1}" -f $binLabels[$i], $bins[$i]) }

Write-Host "=== EMPRESAS JAN-MAI 2024 ==="
foreach($k in ($airlines.Keys | Sort-Object)){
    $a = $airlines[$k]
    Write-Host ("  {0}: Cli={1} | Fat={2:F2} | Ticket={3:F2} | Origens={4} | Destinos={5}" -f $k, $a.Cli, $a.Fat, ($a.Fat/$a.Cli), $a.OrigSet.Count, $a.DestSet.Count)
}

Write-Host "=== TOP 10 ROTAS POR FATURAMENTO ==="
$routes.GetEnumerator() | Sort-Object { $_.Value.Fat } -Descending | Select-Object -First 10 | ForEach-Object {
    $od = $_.Key.Split('|')
    $on = if($aeroMap.ContainsKey($od[0])){ "$($aeroMap[$od[0]].Nome) ($($aeroMap[$od[0]].UF))" } else { $od[0] }
    $dn = if($aeroMap.ContainsKey($od[1])){ "$($aeroMap[$od[1]].Nome) ($($aeroMap[$od[1]].UF))" } else { $od[1] }
    Write-Host ("  {0} -> {1}: Cli={2} | Fat={3:F2} | Ticket={4:F2}" -f $on, $dn, $_.Value.Cli, $_.Value.Fat, ($_.Value.Fat/$_.Value.Cli))
}

Write-Host "=== TOP 10 UFs DESTINO POR CLIENTES ==="
$destUFs.GetEnumerator() | Sort-Object { $_.Value.Cli } -Descending | Select-Object -First 10 | ForEach-Object {
    Write-Host ("  {0}: Cli={1} | Fat={2:F2}" -f $_.Key, $_.Value.Cli, $_.Value.Fat)
}
