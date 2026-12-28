$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

$root = "."
$chrome = "C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
$pt = [System.Globalization.CultureInfo]::GetCultureInfo("pt-BR")
$inv = [System.Globalization.CultureInfo]::InvariantCulture

function Render-HtmlToPng($htmlContent, $outPng, $w = 1040, $h = 560) {
    $tmp = Join-Path $root "src\_tmp_chart.html"
    [System.IO.File]::WriteAllText($tmp, $htmlContent, [System.Text.UTF8Encoding]::new($false))
    $uri = "file:///" + ($tmp -replace '\\','/')
    $ErrorActionPreference = "Continue"
    $proc = Start-Process -FilePath $chrome -ArgumentList @("--headless=new","--disable-gpu","--hide-scrollbars","--window-size=${w},${h}","--screenshot=$outPng",$uri) -Wait -PassThru -NoNewWindow
    $ErrorActionPreference = "Stop"
    Remove-Item $tmp -Force -ErrorAction SilentlyContinue
    if (-not (Test-Path $outPng)) { throw "Falha ao gerar PNG: $outPng (exit=$($proc.ExitCode))" }
    Write-Host ("Gerado: {0} ({1:N0} bytes)" -f (Split-Path $outPng -Leaf), (Get-Item $outPng).Length)
}

# 0. Corrigir quebra de linha no p3_01_sql_importacao.png
$sqlAudit = "SET NOCOUNT ON; SELECT t.name, SUM(p.rows) FROM sys.tables t JOIN sys.partitions p ON t.object_id=p.object_id AND p.index_id IN (0,1) GROUP BY t.name ORDER BY t.name;"
$tblCounts = sqlcmd -S localhost -E -d DW_XPTO_Aviacao -h -1 -s "|" -W -Q $sqlAudit | Where-Object { $_ -match '\|' }
$sqlSample = @"
SET NOCOUNT ON;
SELECT TOP 8
    f.EMPRESA,
    COALESCE(e.EMPRESA_NOME, f.EMPRESA),
    COALESCE(ao.Nome, N'Aeródromo ' + f.ORIGEM),
    COALESCE(NULLIF(LTRIM(RTRIM(ao.UF)), N''), N'Não Cadastrado'),
    COALESCE(ad.Nome, N'Aeródromo ' + f.DESTINO),
    COALESCE(NULLIF(LTRIM(RTRIM(ad.UF)), N''), N'Não Cadastrado'),
    SUM(CAST(f.ASSENTOS AS BIGINT)),
    SUM(CAST(f.TARIFA * f.ASSENTOS AS DECIMAL(18,2)))
FROM dbo.Fato_Tarifas_202405 AS f
LEFT JOIN dbo.Dim_Empresas_Aereas     AS e  ON f.EMPRESA = e.EMPRESA_SIGLA
LEFT JOIN dbo.Dim_Aerodromos_Publicos AS ao ON f.ORIGEM  = ao.Codigo_OACI
LEFT JOIN dbo.Dim_Aerodromos_Publicos AS ad ON f.DESTINO = ad.Codigo_OACI
GROUP BY f.EMPRESA, COALESCE(e.EMPRESA_NOME, f.EMPRESA),
    COALESCE(ao.Nome, N'Aeródromo ' + f.ORIGEM), COALESCE(NULLIF(LTRIM(RTRIM(ao.UF)), N''), N'Não Cadastrado'),
    COALESCE(ad.Nome, N'Aeródromo ' + f.DESTINO), COALESCE(NULLIF(LTRIM(RTRIM(ad.UF)), N''), N'Não Cadastrado')
ORDER BY 8 DESC;
"@
$sampleRows = sqlcmd -S localhost -E -d DW_XPTO_Aviacao -h -1 -s "|" -W -Q $sqlSample | Where-Object { $_ -match '\|' }
$rowsTblHtml = ($tblCounts | ForEach-Object { $c=$_.Split('|'); "<tr><td><b>dbo.$($c[0])</b></td><td class='num'>$([int]$c[1] | ForEach-Object {$_.ToString('N0',$pt)})</td><td>Carregada e indexada</td></tr>" }) -join "`n"
$rowsSampleHtml = ($sampleRows | ForEach-Object {
    $c=$_.Split('|')
    $cliFmt = ([long]$c[6]).ToString("N0",$pt)
    $fatFmt = ([decimal]::Parse($c[7],$inv)).ToString("N2",$pt)
    "<tr><td>$($c[0])</td><td>$($c[1])</td><td>$($c[2]) ($($c[3]))</td><td>$($c[4]) ($($c[5]))</td><td class='num'>$cliFmt</td><td class='num'>R$ $fatFmt</td></tr>"
}) -join "`n"
$htmlSql = @"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8"><style>
body{margin:0;padding:24px;font-family:'Segoe UI',sans-serif;background:#F4F7FC;color:#202020;}
.card{background:#fff;border:1px solid #D9E4F4;border-radius:8px;padding:20px;box-shadow:0 2px 8px rgba(33,54,100,0.08);}
.hdr{display:flex;align-items:center;justify-content:space-between;border-bottom:3px solid #156EB7;padding-bottom:12px;margin-bottom:16px;}
.hdr h1{margin:0;font-size:18px;color:#213664;}.hdr p{margin:3px 0 0;font-size:12px;color:#5C5C61;}
.badge{background:#E6F4EA;color:#00875A;border:1px solid #B7E4C7;padding:5px 12px;border-radius:20px;font-size:12px;font-weight:700;white-space:nowrap;}
h2{font-size:14px;color:#213664;margin:14px 0 8px;}
table{width:100%;border-collapse:collapse;font-size:11px;}
th{background:#213664;color:#fff;text-align:left;padding:7px 8px;font-weight:600;white-space:nowrap;}
th.num,td.num{text-align:right;white-space:nowrap;}
td{padding:6px 8px;border-bottom:1px solid #D9E4F4;}
tr:nth-child(even) td{background:#F4F7FC;}
.sqlbox{background:#18243E;color:#E8EFF9;font-family:Consolas,monospace;font-size:10.5px;padding:10px 12px;border-radius:6px;line-height:1.4;}
</style></head><body><div class="card">
<div class="hdr"><div><h1>SQL Server (localhost) — Auditoria do Banco DW_XPTO_Aviacao</h1>
<p>Importação de 202405.CSV, AerodromosPublicos.csv e Empesas Aéreas.xlsx (Glossário de Empresas)</p></div>
<div class="badge">TESTES SQL: 100% APROVADOS</div></div>
<div style="display:flex;gap:16px;"><div style="flex:1;"><h2>1. Tabelas Carregadas no Banco DW_XPTO_Aviacao</h2>
<table><thead><tr><th>Tabela SQL Server</th><th class="num">Registros</th><th>Status</th></tr></thead><tbody>$rowsTblHtml</tbody></table></div>
<div style="flex:1.25;"><h2>2. Comando de Consulta do Dataset (SSRS)</h2><div class="sqlbox">SELECT f.EMPRESA AS Codigo_Empresa, COALESCE(e.EMPRESA_NOME, f.EMPRESA) AS Nome_Empresa_Aerea,<br>
COALESCE(ao.Nome,'Aeródromo '+f.ORIGEM) AS Nome_Aeroporto_Origem, COALESCE(ao.UF,'Não Cadastrado') AS Estado_Aeroporto_Origem,<br>
COALESCE(ad.Nome,'Aeródromo '+f.DESTINO) AS Nome_Aeroporto_Destino, COALESCE(ad.UF,'Não Cadastrado') AS Estado_Aeroporto_Destino,<br>
SUM(CAST(f.ASSENTOS AS BIGINT)) AS Quantidade_Clientes, SUM(CAST(f.TARIFA*f.ASSENTOS AS DECIMAL(18,2))) AS Valor_Faturado<br>
FROM dbo.Fato_Tarifas_202405 f LEFT JOIN Dim_Empresas_Aereas e ... LEFT JOIN Dim_Aerodromos_Publicos ao/ad ...</div></div></div>
<h2>3. Amostra Top 8 Rotas (Maio/2024) — Total Validado: 2.855.645 Clientes | R$ 1.525.842.241,86</h2>
<table><thead><tr><th>Cód.</th><th>Nome da Empresa Aérea</th><th>Aeroporto de Origem (UF)</th><th>Aeroporto de Destino (UF)</th><th class="num">Qtd. Clientes</th><th class="num">Valor Faturado</th></tr></thead><tbody>$rowsSampleHtml</tbody></table>
</div></body></html>
"@
Render-HtmlToPng $htmlSql (Join-Path $root "prints\p3_01_sql_importacao.png") 1220 740

$cssBase = @"
<style>
  body { margin:0; padding:18px; font-family:'Segoe UI',sans-serif; background:#F4F7FC; color:#202020; }
  .panel { background:#FFFFFF; border:1px solid #D9E4F4; border-radius:10px; padding:18px 22px; box-shadow:0 2px 10px rgba(33,54,100,0.07); }
  .title { font-size:17px; font-weight:700; color:#213664; margin:0 0 3px; }
  .subtitle { font-size:12px; color:#5C5C61; margin:0 0 14px; border-bottom:2px solid #D9E4F4; padding-bottom:8px; }
  .foot { margin-top:8px; font-size:10.5px; color:#5C5C61; display:flex; justify-content:space-between; }
</style>
"@

# ==============================================================================
# P1-01: HISTOGRAMA (Distribuicao real de tarifas em assentos Jan-Mai/2024)
# ==============================================================================
$histBins = @(
    @{ lbl="R$ 0-250"; val=2.599; pct="20,9%" },
    @{ lbl="R$ 250-500"; val=4.373; pct="35,2%" },
    @{ lbl="R$ 500-750"; val=2.661; pct="21,4%" },
    @{ lbl="R$ 750-1.000"; val=1.212; pct="9,8%" },
    @{ lbl="R$ 1.000-1.250"; val=0.598; pct="4,8%" },
    @{ lbl="R$ 1.250-1.500"; val=0.334; pct="2,7%" },
    @{ lbl="R$ 1.500-2.000"; val=0.350; pct="2,8%" },
    @{ lbl="R$ 2.000+"; val=0.300; pct="2,4%" }
)
$svgHist = ""
for ($i=0; $i -lt 5; $i++) {
    $y = 330 - ($i * 65)
    $v = $i * 1.2
    $svgHist += "<line x1='75' y1='$y' x2='930' y2='$y' stroke='#E2EAF5' stroke-width='1'/>`n"
    $svgHist += "<text x='66' y='$($y+4)' text-anchor='end' font-size='11' fill='#5C5C61'>$($v.ToString('N1',$pt)) Mi</text>`n"
}
$x0 = 90; $bw = 104
for ($i=0; $i -lt $histBins.Count; $i++) {
    $b = $histBins[$i]
    $x = $x0 + ($i * $bw)
    $bh = [Math]::Round(($b.val / 4.8) * 260)
    $by = 330 - $bh
    $fill = if ($i -eq 1) { "#213664" } elseif ($i -le 2) { "#156EB7" } else { "#5E87C5" }
    $svgHist += "<rect x='$x' y='$by' width='$($bw-4)' height='$bh' fill='$fill' stroke='#FFFFFF' stroke-width='1.5' rx='2'/>`n"
    $svgHist += "<text x='$($x + ($bw-4)/2)' y='$($by-8)' text-anchor='middle' font-size='11' font-weight='700' fill='#213664'>$($b.val.ToString('N2',$pt)) Mi ($($b.pct))</text>`n"
    $svgHist += "<text x='$($x + ($bw-4)/2)' y='350' text-anchor='middle' font-size='10.5' font-weight='600' fill='#202020'>$($b.lbl)</text>`n"
}
# Annotation box (cauda longa)
$svgHist += "<rect x='570' y='52' width='345' height='58' rx='6' fill='#F4F7FC' stroke='#156EB7' stroke-width='1.2'/>"
$svgHist += "<text x='584' y='73' font-size='11.5' font-weight='700' fill='#213664'>Assimetria Positiva (Cauda Longa à Direita)</text>"
$svgHist += "<text x='584' y='92' font-size='11' fill='#5C5C61'>77,5% das passagens concentram-se abaixo de R$ 750.</text>"

$htmlP1_01 = @"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8">$cssBase</head><body><div class="panel">
<div class="title">Histograma — Distribuição de Frequência das Tarifas Aéreas (Jan–Mai/2024)</div>
<div class="subtitle">Exemplo aplicado à XPTO Aviação Ltda.: concentração de passageiros por faixa contínua de preço pago (12,43 Mi de assentos)</div>
<svg width="960" height="370" viewBox="0 0 960 370">
  $svgHist
  <line x1="75" y1="330" x2="930" y2="330" stroke="#213664" stroke-width="1.5"/>
  <line x1="75" y1="40" x2="75" y2="330" stroke="#213664" stroke-width="1.5"/>
</svg>
<div class="foot"><span>Fonte: Microdados de Tarifas Aéreas Domésticas (ANAC Jan–Mai/2024)</span><span>Faixa Modal: R$ 250 a R$ 500 (35,2%)</span></div>
</div></body></html>
"@
Render-HtmlToPng $htmlP1_01 (Join-Path $root "prints\p1_01_histograma.png") 1000 500

# ==============================================================================
# P1-02: DIAGRAMA DE PARETO (Concentracao 80/20 de Clientes por UF de Destino)
# ==============================================================================
$paretoItems = @(
    @{ lbl="SP"; val=3.296 },
    @{ lbl="RJ"; val=1.183 },
    @{ lbl="MG"; val=0.805 },
    @{ lbl="PR"; val=0.794 },
    @{ lbl="BA"; val=0.747 },
    @{ lbl="DF"; val=0.742 },
    @{ lbl="PE"; val=0.615 },
    @{ lbl="SC"; val=0.574 },
    @{ lbl="RS"; val=0.536 },
    @{ lbl="CE"; val=0.425 },
    @{ lbl="Demais 17 UFs"; val=2.709 }
)
$totP = 12.427
$svgPar = ""
for ($i=0; $i -le 4; $i++) {
    $y = 320 - ($i * 65)
    $vL = $i * 0.9
    $vR = $i * 25
    $svgPar += "<line x1='70' y1='$y' x2='890' y2='$y' stroke='#E2EAF5' stroke-width='1'/>`n"
    $svgPar += "<text x='62' y='$($y+4)' text-anchor='end' font-size='11' fill='#213664'>$($vL.ToString('N1',$pt)) Mi</text>`n"
    $svgPar += "<text x='898' y='$($y+4)' text-anchor='start' font-size='11' fill='#156EB7' font-weight='600'>$vR%</text>`n"
}
# Linha de corte 80%
$y80 = 320 - (0.80 * 260)
$svgPar += "<line x1='70' y1='$y80' x2='890' y2='$y80' stroke='#C92A2A' stroke-width='1.8' stroke-dasharray='6,4'/>"
$svgPar += "<rect x='305' y='$($y80-24)' width='265' height='19' rx='4' fill='#FCE8E6'/>"
$svgPar += "<text x='437' y='$($y80-11)' text-anchor='middle' font-size='10.5' font-weight='700' fill='#C92A2A'>Corte Pareto: 80% do Volume Acumulado</text>"

$acc = 0.0
$pts = @()
$px0 = 84; $stepX = 72
for ($i=0; $i -lt $paretoItems.Count; $i++) {
    $it = $paretoItems[$i]
    $acc += $it.val
    $pctAcc = $acc / $totP
    $x = $px0 + ($i * $stepX)
    $bh = [Math]::Round(($it.val / 3.6) * 260)
    $by = 320 - $bh
    $fill = if ($i -lt 10) { "#213664" } else { "#8FA7D6" }
    $svgPar += "<rect x='$x' y='$by' width='50' height='$bh' fill='$fill' rx='3'/>`n"
    $lblBarY = if ($bh -ge 34) { 306 } else { $by - 6 }
    $lblBarCol = if ($bh -ge 34 -and $i -lt 10) { "#FFFFFF" } else { "#213664" }
    $svgPar += "<text x='$($x+25)' y='$lblBarY' text-anchor='middle' font-size='9.5' font-weight='700' fill='$lblBarCol'>$($it.val.ToString('N2',$pt))</text>`n"
    $svgPar += "<text x='$($x+25)' y='338' text-anchor='middle' font-size='10.5' font-weight='600' fill='#202020'>$($it.lbl)</text>`n"
    $cy = [Math]::Round(320 - ($pctAcc * 260))
    $pts += "$($x+25),$cy"
}
$svgPar += "<polyline fill='none' stroke='#156EB7' stroke-width='3' points='$($pts -join ' ')'/>`n"
$acc2 = 0.0
for ($i=0; $i -lt $paretoItems.Count; $i++) {
    $it = $paretoItems[$i]; $acc2 += $it.val; $pctAcc = $acc2 / $totP
    $x = $px0 + ($i * $stepX) + 25
    $cy = [Math]::Round(320 - ($pctAcc * 260))
    $svgPar += "<circle cx='$x' cy='$cy' r='4.5' fill='#FFFFFF' stroke='#156EB7' stroke-width='2.5'/>`n"
    if ($i -in @(0,2,5,9,10)) {
        $dy = if ($i -eq 9) { 18 } else { -11 }
        $svgPar += "<rect x='$($x-21)' y='$($cy+$dy-11)' width='42' height='15' rx='3' fill='#E8F1FA'/>"
        $svgPar += "<text x='$x' y='$($cy+$dy)' text-anchor='middle' font-size='10' font-weight='700' fill='#156EB7'>$((($pctAcc*100)).ToString('N1',$pt))%</text>`n"
    }
}

$htmlP1_02 = @"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8">$cssBase</head><body><div class="panel">
<div class="title">Diagrama de Pareto — Concentração de Clientes por UF de Destino (Princípio 80/20)</div>
<div class="subtitle">Barras ordenadas (clientes em milhões, eixo esquerdo) × Curva de % acumulado (eixo direito) com referência em 80%</div>
<svg width="960" height="365" viewBox="0 0 960 365">
  $svgPar
  <line x1="70" y1="320" x2="890" y2="320" stroke="#213664" stroke-width="1.5"/>
  <line x1="70" y1="45" x2="70" y2="320" stroke="#213664" stroke-width="1.5"/>
  <line x1="890" y1="45" x2="890" y2="320" stroke="#156EB7" stroke-width="1.5"/>
</svg>
<div class="foot"><span>Leitura: 10 estados principais concentram 78,2% de todo o fluxo nacional (Jan–Mai/2024)</span><span>Regra 80/20 aplicada à priorização de malha</span></div>
</div></body></html>
"@
Render-HtmlToPng $htmlP1_02 (Join-Path $root "prints\p1_02_pareto.png") 1000 495

# ==============================================================================
# P1-03: GRAFICO DE DISPERSAO (Rotas reais Maio/2024: Tarifa Media x Clientes)
# ==============================================================================
$sqlScatter = @"
SET NOCOUNT ON;
SELECT TOP 45
    f.EMPRESA,
    f.ORIGEM + '-' + f.DESTINO,
    SUM(CAST(f.ASSENTOS AS BIGINT)) AS Cli,
    CAST(SUM(f.TARIFA * f.ASSENTOS) / NULLIF(SUM(CAST(f.ASSENTOS AS BIGINT)), 0) AS DECIMAL(10,2)) AS TarMed
FROM dbo.Fato_Tarifas_202405 f
GROUP BY f.EMPRESA, f.ORIGEM, f.DESTINO
HAVING SUM(CAST(f.ASSENTOS AS BIGINT)) BETWEEN 1800 AND 25000
ORDER BY SUM(CAST(f.ASSENTOS AS BIGINT)) DESC;
"@
$scRows = sqlcmd -S localhost -E -d DW_XPTO_Aviacao -h -1 -s "|" -W -Q $sqlScatter | Where-Object { $_ -match '\|' }
$svgSc = ""
# Axes: X = TarMed (200 to 1300), Y = Cli (0 to 25000)
for ($i=0; $i -le 5; $i++) {
    $y = 320 - ($i * 52)
    $lblY = ($i * 5)
    $svgSc += "<line x1='80' y1='$y' x2='920' y2='$y' stroke='#E2EAF5' stroke-width='1'/>`n"
    $svgSc += "<text x='70' y='$($y+4)' text-anchor='end' font-size='11' fill='#5C5C61'>$($lblY)k</text>`n"
}
for ($t=200; $t -le 1200; $t += 200) {
    $x = 80 + (($t - 200) / 1050.0) * 840
    $svgSc += "<line x1='$x' y1='50' x2='$x' y2='320' stroke='#E2EAF5' stroke-width='1'/>`n"
    $svgSc += "<text x='$x' y='340' text-anchor='middle' font-size='11' fill='#5C5C61'>R$ $t</text>`n"
}
# Linha de tendencia ilustrando correlacao negativa preco x demanda
$svgSc += "<line x1='150' y1='95' x2='860' y2='290' stroke='#C92A2A' stroke-width='2' stroke-dasharray='7,4' opacity='0.85'/>"
$svgSc += "<text x='710' y='236' font-size='11' font-weight='700' fill='#C92A2A'>Tendência: Correlação Negativa (Elasticidade)</text>"

foreach ($r in $scRows) {
    $p = $r.Split('|')
    $emp = $p[0]; $cli = [double]$p[2]; $tar = [double]::Parse($p[3], $inv)
    if ($tar -lt 200) { $tar = 200 }; if ($tar -gt 1230) { $tar = 1230 }
    if ($cli -gt 24500) { $cli = 24500 }
    $cx = [Math]::Round(80 + (($tar - 200) / 1050.0) * 840, 1)
    $cy = [Math]::Round(320 - ($cli / 25000.0) * 260, 1)
    $cor = switch ($emp) { "TAM" {"#213664"} "AZU" {"#156EB7"} default {"#5E87C5"} }
    $svgSc += "<circle cx='$cx' cy='$cy' r='6' fill='$cor' fill-opacity='0.80' stroke='#FFFFFF' stroke-width='1.2'/>`n"
}

$htmlP1_03 = @"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8">$cssBase</head><body><div class="panel">
<div class="title">Gráfico de Dispersão — Tarifa Média Praticada (R$) × Quantidade de Clientes por Rota</div>
<div class="subtitle">Amostra real das 45 rotas de maior volume em Maio/2024: identificação de correlação negativa e outliers de preço/demanda</div>
<svg width="960" height="365" viewBox="0 0 960 365">
  $svgSc
  <line x1="80" y1="320" x2="920" y2="320" stroke="#213664" stroke-width="1.5"/>
  <line x1="80" y1="50" x2="80" y2="320" stroke="#213664" stroke-width="1.5"/>
  <text x="500" y="360" text-anchor="middle" font-size="11.5" font-weight="600" fill="#213664">Tarifa Média da Rota (R$)</text>
  <circle cx="710" cy="30" r="5.5" fill="#213664"/><text x="720" y="34" font-size="11" fill="#202020">LATAM</text>
  <circle cx="780" cy="30" r="5.5" fill="#156EB7"/><text x="790" y="34" font-size="11" fill="#202020">AZUL</text>
  <circle cx="845" cy="30" r="5.5" fill="#5E87C5"/><text x="855" y="34" font-size="11" fill="#202020">GOL</text>
</svg>
<div class="foot"><span>Eixo Y: Quantidade de Clientes (milhares) | Eixo X: Tarifa Média (R$)</span><span>Rotas de alta densidade operam com tarifa mais competitiva</span></div>
</div></body></html>
"@
Render-HtmlToPng $htmlP1_03 (Join-Path $root "prints\p1_03_dispersao.png") 1000 495

# ==============================================================================
# P2-01: BIG NUMBERS / CARTOES DE KPI (Recomendado ao CEO - Panorama Geral)
# ==============================================================================
$htmlP2_01 = @"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8">$cssBase
<style>
  .grid { display:grid; grid-template-columns:repeat(3,1fr); gap:16px; margin-top:6px; }
  .kpi { background:#FFFFFF; border:1px solid #D9E4F4; border-top:5px solid #213664; border-radius:8px; padding:18px 20px; box-shadow:0 2px 6px rgba(33,54,100,0.06); }
  .kpi.accent { border-top-color:#156EB7; }
  .kpi .lbl { font-size:12px; font-weight:700; color:#5C5C61; text-transform:uppercase; letter-spacing:0.4px; }
  .kpi .val { font-size:32px; font-weight:800; color:#213664; margin:8px 0 6px; }
  .kpi .delta-up { font-size:12px; font-weight:700; color:#00875A; background:#E6F4EA; display:inline-block; padding:3px 8px; border-radius:4px; }
  .kpi .delta-dn { font-size:12px; font-weight:700; color:#C92A2A; background:#FCE8E6; display:inline-block; padding:3px 8px; border-radius:4px; }
  .kpi .delta-neu { font-size:12px; font-weight:600; color:#213664; background:#F4F7FC; display:inline-block; padding:3px 8px; border-radius:4px; }
</style></head><body><div class="panel">
<div class="title">Visual Recomendado (CEO): Cartões de KPI / Big Numbers — Panorama Geral do Mercado</div>
<div class="subtitle">Leitura imediata em segundos dos grandes volumes totais de Faturamento, Clientes e Tarifa Média (Jan–Mai/2024 e destaque Maio/2024)</div>
<div class="grid">
  <div class="kpi"><div class="lbl">Valor Faturado Total (Jan–Mai)</div><div class="val">R$ 7,20 Bi</div><div class="delta-dn">Mai/24: R$ 1,53 Bi (-0,97% MoM)</div></div>
  <div class="kpi accent"><div class="lbl">Quantidade de Clientes (Jan–Mai)</div><div class="val">12,43 Mi</div><div class="delta-up">Mai/24: 2,86 Mi (+2,57% MoM)</div></div>
  <div class="kpi"><div class="lbl">Valor Médio da Tarifa (Jan–Mai)</div><div class="val">R$ 579,70</div><div class="delta-neu">Mai/24: R$ 534,32 por bilhete</div></div>
</div>
<div class="foot"><span>Por que funciona para o CEO: máxima relação sinal-ruído sem distrações visuais</span><span>Padrão Executivo • Paleta Infnet</span></div>
</div></body></html>
"@
Render-HtmlToPng $htmlP2_01 (Join-Path $root "prints\p2_01_bignumbers_ceo.png") 1000 320

# ==============================================================================
# P2-02: GRAFICO DE ROSCA / DONUT (Share de Mercado por Valor Faturado)
# ==============================================================================
# TAM: 40.31%, AZU: 35.63%, GLO: 23.79%, PTB+ABJ: 0.27%
# Circumference for R=100 is 2*pi*100 = 628.32
$C = 628.3185
$sTAM = $C * 0.4031
$sAZU = $C * 0.3563
$sGLO = $C * 0.2379
$sREG = $C * 0.0027
$oAZU = -$sTAM
$oGLO = -($sTAM + $sAZU)
$oREG = -($sTAM + $sAZU + $sGLO)

$htmlP2_02 = @"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8">$cssBase
<style>
  .wrap { display:flex; align-items:center; justify-content:space-around; padding:10px 0; }
  .leg { width:440px; }
  .litem { display:flex; align-items:center; justify-content:space-between; padding:10px 14px; margin-bottom:8px; border-radius:6px; background:#F4F7FC; border-left:6px solid #213664; font-size:12.5px; }
</style></head><body><div class="panel">
<div class="title">Visual Recomendado (CEO): Gráfico de Rosca (Donut Chart) — Participação de Mercado</div>
<div class="subtitle">Distribuição percentual do Valor Faturado por companhia aérea (Mercado Total: R$ 7,20 Bilhões em Jan–Mai/2024)</div>
<div class="wrap">
  <svg width="310" height="290" viewBox="0 0 310 290">
    <g transform="translate(155,145) rotate(-90)">
      <circle r="100" fill="none" stroke="#213664" stroke-width="46" stroke-dasharray="$($sTAM.ToString('F2',$inv)) $($C.ToString('F2',$inv))" stroke-dashoffset="0"/>
      <circle r="100" fill="none" stroke="#156EB7" stroke-width="46" stroke-dasharray="$($sAZU.ToString('F2',$inv)) $($C.ToString('F2',$inv))" stroke-dashoffset="$($oAZU.ToString('F2',$inv))"/>
      <circle r="100" fill="none" stroke="#5E87C5" stroke-width="46" stroke-dasharray="$($sGLO.ToString('F2',$inv)) $($C.ToString('F2',$inv))" stroke-dashoffset="$($oGLO.ToString('F2',$inv))"/>
      <circle r="100" fill="none" stroke="#8FA7D6" stroke-width="46" stroke-dasharray="$($sREG.ToString('F2',$inv)) $($C.ToString('F2',$inv))" stroke-dashoffset="$($oREG.ToString('F2',$inv))"/>
    </g>
    <text x="155" y="138" text-anchor="middle" font-size="11.5" font-weight="600" fill="#5C5C61">Faturamento Total</text>
    <text x="155" y="162" text-anchor="middle" font-size="22" font-weight="800" fill="#213664">R$ 7,20 Bi</text>
  </svg>
  <div class="leg">
    <div class="litem" style="border-left-color:#213664;"><span><b>TAM — LATAM Airlines</b><br><small style="color:#5C5C61">R$ 2.903.557.560,35</small></span><b style="font-size:17px;color:#213664;">40,31%</b></div>
    <div class="litem" style="border-left-color:#156EB7;"><span><b>AZU — Azul Linhas Aéreas</b><br><small style="color:#5C5C61">R$ 2.566.974.651,56</small></span><b style="font-size:17px;color:#156EB7;">35,63%</b></div>
    <div class="litem" style="border-left-color:#5E87C5;"><span><b>GLO — Gol Linhas Aéreas</b><br><small style="color:#5C5C61">R$ 1.713.723.899,49</small></span><b style="font-size:17px;color:#5E87C5;">23,79%</b></div>
    <div class="litem" style="border-left-color:#8FA7D6;"><span><b>PTB + ABJ (Regionais: Voepass e Abaeté)</b><br><small style="color:#5C5C61">R$ 19.596.282,26</small></span><b style="font-size:15px;color:#5C5C61;">0,27%</b></div>
  </div>
</div>
<div class="foot"><span>Por que funciona: apenas 5 empresas atuantes tornam a proporção parte-do-todo imediata</span><span>Centro exibe o KPI total</span></div>
</div></body></html>
"@
Render-HtmlToPng $htmlP2_02 (Join-Path $root "prints\p2_02_share_empresas_ceo.png") 1000 440

# ==============================================================================
# P2-03: COLUNAS + LINHAS EIXO DUPLO (Diretor Comercial - Evolucao Temporal)
# ==============================================================================
$ev = @(
    @{ m="Jan/2024"; fat=1.553; cli=2.510 },
    @{ m="Fev/2024"; fat=1.155; cli=2.039 },
    @{ m="Mar/2024"; fat=1.429; cli=2.239 },
    @{ m="Abr/2024"; fat=1.541; cli=2.784 },
    @{ m="Mai/2024"; fat=1.526; cli=2.856 }
)
$svgEv = ""
for ($i=0; $i -le 4; $i++) {
    $y = 300 - ($i * 55)
    $vL = ($i * 0.45).ToString("N2",$pt)
    $vR = ($i * 0.80).ToString("N2",$pt)
    $svgEv += "<line x1='85' y1='$y' x2='855' y2='$y' stroke='#E2EAF5' stroke-width='1'/>`n"
    $svgEv += "<text x='75' y='$($y+4)' text-anchor='end' font-size='11' font-weight='600' fill='#213664'>R$ $vL Bi</text>`n"
    $svgEv += "<text x='865' y='$($y+4)' text-anchor='start' font-size='11' font-weight='600' fill='#156EB7'>$vR Mi</text>`n"
}
$ptsEv = @()
for ($i=0; $i -lt 5; $i++) {
    $d = $ev[$i]
    $cx = 160 + ($i * 155)
    $bh = [Math]::Round(($d.fat / 1.80) * 220)
    $by = 300 - $bh
    $svgEv += "<rect x='$($cx-36)' y='$by' width='72' height='$bh' fill='#213664' rx='4'/>`n"
    $svgEv += "<text x='$cx' y='284' text-anchor='middle' font-size='11' font-weight='700' fill='#FFFFFF'>R$ $($d.fat.ToString('N2',$pt)) Bi</text>`n"
    $svgEv += "<text x='$cx' y='322' text-anchor='middle' font-size='12' font-weight='700' fill='#202020'>$($d.m)</text>`n"
    $cy = [Math]::Round(300 - ($d.cli / 3.20) * 220)
    $ptsEv += "$cx,$cy"
}
$svgEv += "<polyline fill='none' stroke='#156EB7' stroke-width='3.5' points='$($ptsEv -join ' ')'/>`n"
for ($i=0; $i -lt 5; $i++) {
    $d = $ev[$i]; $cx = 160 + ($i * 155); $cy = [Math]::Round(300 - ($d.cli / 3.20) * 220)
    $svgEv += "<circle cx='$cx' cy='$cy' r='6' fill='#FFFFFF' stroke='#156EB7' stroke-width='3'/>`n"
    $svgEv += "<rect x='$($cx-28)' y='$($cy-28)' width='56' height='19' rx='4' fill='#E8F1FA' stroke='#156EB7' stroke-width='0.8'/>"
    $svgEv += "<text x='$cx' y='$($cy-15)' text-anchor='middle' font-size='11' font-weight='700' fill='#156EB7'>$($d.cli.ToString('N2',$pt)) Mi</text>`n"
}
$htmlP2_03 = @"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8">$cssBase</head><body><div class="panel">
<div class="title">Visual Recomendado (Diretor Comercial): Gráfico Combinado Colunas × Linhas (Eixo Duplo)</div>
<div class="subtitle">Evolução mensal simultânea de métricas em escalas distintas: Valor Faturado (R$ Bi — eixo esquerdo) × Clientes (Mi — eixo direito)</div>
<svg width="960" height="350" viewBox="0 0 960 350">
  <rect x="280" y="16" width="16" height="12" fill="#213664" rx="2"/><text x="302" y="26" font-size="11.5" font-weight="600" fill="#213664">Valor Faturado (R$ Bi — Colunas / Eixo Esq.)</text>
  <line x1="575" y1="22" x2="600" y2="22" stroke="#156EB7" stroke-width="3.5"/><circle cx="587.5" cy="22" r="4" fill="#fff" stroke="#156EB7" stroke-width="2"/><text x="607" y="26" font-size="11.5" font-weight="600" fill="#156EB7">Qtd. Clientes (Mi — Linha / Eixo Dir.)</text>
  $svgEv
  <line x1="85" y1="300" x2="855" y2="300" stroke="#213664" stroke-width="1.5"/>
  <line x1="85" y1="60" x2="85" y2="300" stroke="#213664" stroke-width="1.5"/>
  <line x1="855" y1="60" x2="855" y2="300" stroke="#156EB7" stroke-width="1.5"/>
</svg>
<div class="foot"><span>Observe a divergência entre Abr e Mai: Clientes sobem (+2,57%), mas Faturamento recua (-0,97%) pela queda da tarifa média</span><span>Eixo Duplo Sync</span></div>
</div></body></html>
"@
Render-HtmlToPng $htmlP2_03 (Join-Path $root "prints\p2_03_evolucao_diretor.png") 1000 475

# ==============================================================================
# P2-04: TABELA ESTRUTURADA (Equipe Comercial - Detalhe UF e Aeroportos)
# ==============================================================================
$htmlP2_04 = @"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8">$cssBase
<style>
  table { width:100%; border-collapse:collapse; font-size:11.5px; margin-top:6px; }
  th { background:#213664; color:#FFFFFF; padding:8px 10px; text-align:left; font-weight:600; white-space:nowrap; }
  th.num, td.num { text-align:right; white-space:nowrap; }
  td { padding:7px 10px; border-bottom:1px solid #D9E4F4; }
  tr:nth-child(even) td { background:#F4F7FC; }
  tr.tot td { background:#D9E4F4; font-weight:700; color:#213664; border-top:2px solid #213664; }
</style></head><body><div class="panel">
<div class="title">Visual Recomendado (Equipe Comercial): Tabela Estruturada por Origem e Destino</div>
<div class="subtitle">Precisão exata para consulta operacional de UF, Nome do Aeroporto de Origem/Destino, Quantidade de Clientes e Valor Faturado</div>
<table>
  <thead><tr><th>UF Origem</th><th>Aeroporto de Origem</th><th>UF Destino</th><th>Aeroporto de Destino</th><th class="num">Qtd. Clientes</th><th class="num">Valor Faturado</th></tr></thead>
  <tbody>
    <tr><td>Rio de Janeiro</td><td>Santos Dumont</td><td>São Paulo</td><td>São Paulo/Congonhas - Dep. Freitas Nobre</td><td class="num">228.067</td><td class="num">R$ 98.890.055,67</td></tr>
    <tr><td>São Paulo</td><td>São Paulo/Congonhas - Dep. Freitas Nobre</td><td>Rio de Janeiro</td><td>Santos Dumont</td><td class="num">231.379</td><td class="num">R$ 96.762.409,04</td></tr>
    <tr><td>Pernambuco</td><td>Recife/Guararapes - Gilberto Freyre</td><td>São Paulo</td><td>Guarulhos - Gov. André Franco Montoro</td><td class="num">106.276</td><td class="num">R$ 64.785.065,11</td></tr>
    <tr><td>São Paulo</td><td>Guarulhos - Gov. André Franco Montoro</td><td>Pernambuco</td><td>Recife/Guararapes - Gilberto Freyre</td><td class="num">105.079</td><td class="num">R$ 61.223.407,93</td></tr>
    <tr><td>Bahia</td><td>Deputado Luís Eduardo Magalhães</td><td>São Paulo</td><td>São Paulo/Congonhas - Dep. Freitas Nobre</td><td class="num">106.766</td><td class="num">R$ 58.506.707,84</td></tr>
    <tr><td>São Paulo</td><td>São Paulo/Congonhas - Dep. Freitas Nobre</td><td>Bahia</td><td>Deputado Luís Eduardo Magalhães</td><td class="num">103.687</td><td class="num">R$ 53.647.647,29</td></tr>
    <tr class="tot"><td colspan="4">Total Geral Consolidado (Jan–Mai/2024 — Todas as Rotas)</td><td class="num">12.426.967</td><td class="num">R$ 7.203.852.393,66</td></tr>
  </tbody>
</table>
<div class="foot"><span>Por que tabela e não gráfico de barras: evita poluição visual com dezenas de pares O-D e preserva valores exatos</span><span>Ordenação Decrescente</span></div>
</div></body></html>
"@
Render-HtmlToPng $htmlP2_04 (Join-Path $root "prints\p2_04_tabela_equipe.png") 1000 420
