$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

Write-Host "=== PORTAO DE TESTE - ETAPA 2 ==="
$root = "."
$prints = @(
    "prints\p3_01_sql_importacao.png",
    "prints\p1_01_histograma.png",
    "prints\p1_02_pareto.png",
    "prints\p1_03_dispersao.png",
    "prints\p2_01_bignumbers_ceo.png",
    "prints\p2_02_share_empresas_ceo.png",
    "prints\p2_03_evolucao_diretor.png",
    "prints\p2_04_tabela_equipe.png"
)

foreach ($p in $prints) {
    $fp = Join-Path $root $p
    if (-not (Test-Path $fp)) { throw "FALHA: Imagem ausente: $fp" }
    $len = (Get-Item $fp).Length
    if ($len -lt 25000) { throw "FALHA: Imagem muito pequena ($len bytes): $fp" }
    $img = [System.Drawing.Image]::FromFile($fp)
    $w = $img.Width; $h = $img.Height
    $img.Dispose()
    Write-Host ("[OK] {0,-32} | {1}x{2} px | {3:N0} bytes" -f $p, $w, $h, $len)
}
Write-Host "ETAPA 2 VALIDADA COM SUCESSO (100% PASS)."
