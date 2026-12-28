$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName Microsoft.VisualBasic

$root = "."
$dirs = @("dados", "assets", "prints", "src", "tests")
foreach ($d in $dirs) {
    $p = Join-Path $root $d
    if (-not (Test-Path $p)) { New-Item -ItemType Directory -Path $p -Force | Out-Null }
}

# 1. Higiene de disco: remover logs MSI temporarios e copiar logos Infnet
Get-ChildItem "$env:TEMP\Microsoft_PowerBI_Desktop_(x64)_*_ProductMSI.log" -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
Copy-Item ".\assets\logo_infnet.png" (Join-Path $root "assets\logo_infnet.png") -Force
Copy-Item ".\assets\logo_infnet_ssrs.png" (Join-Path $root "assets\logo_infnet_ssrs.png") -Force

$freeBefore = (Get-PSDrive C).Free / 1GB
Write-Host ("Espaco livre inicial em C: {0:N2} GB" -f $freeBefore)

# 2. Extracao controlada dos 7 arquivos para dados\
$dadosDir = Join-Path $root "dados"
$zips = @(
    (Get-ChildItem "$root\*PARTE 1*.zip" | Select-Object -First 1).FullName,
    (Get-ChildItem "$root\*PARTE 2*.zip" | Select-Object -First 1).FullName
)

foreach ($zp in $zips) {
    $arc = [System.IO.Compression.ZipFile]::OpenRead($zp)
    foreach ($entry in $arc.Entries) {
        if ($entry.Length -eq 0) { continue }
        $rawName = $entry.Name
        if ($rawName -match '\.xlsx$') {
            $targetName = "Empesas Aéreas.xlsx"
        } else {
            $targetName = $rawName
        }
        $destPath = Join-Path $dadosDir $targetName
        $inStream = $entry.Open()
        $outStream = [System.IO.File]::Create($destPath)
        $inStream.CopyTo($outStream)
        $outStream.Close()
        $inStream.Close()
        Write-Host ("Extraido: {0} ({1:N0} bytes)" -f $targetName, (Get-Item $destPath).Length)
    }
    $arc.Dispose()
}

# 3. Ler Empesas Aereas.xlsx via OpenXML nativo e deduplicar EMPRESA_SIGLA
$xlsxPath = Join-Path $dadosDir "Empesas Aéreas.xlsx"
$xz = [System.IO.Compression.ZipFile]::OpenRead($xlsxPath)

$ssSr = New-Object System.IO.StreamReader($xz.GetEntry("xl/sharedStrings.xml").Open(), [System.Text.Encoding]::UTF8)
[xml]$ssXml = $ssSr.ReadToEnd(); $ssSr.Close()
$shared = @()
foreach ($si in $ssXml.sst.si) {
    if ($si.t -is [string]) { $shared += $si.t }
    elseif ($null -ne $si.t -and $si.t.'#text') { $shared += $si.t.'#text' }
    elseif ($si.r) {
        $txt = ($si.r | ForEach-Object { if ($_.t -is [string]) { $_.t } elseif ($null -ne $_.t) { $_.t.'#text' } else { "" } }) -join ""
        $shared += $txt
    } else { $shared += "" }
}

$shSr = New-Object System.IO.StreamReader($xz.GetEntry("xl/worksheets/sheet1.xml").Open(), [System.Text.Encoding]::UTF8)
[xml]$shXml = $shSr.ReadToEnd(); $shSr.Close()
$xz.Dispose()

$seenEmp = @{}
$dtEmp = New-Object System.Data.DataTable
$null = $dtEmp.Columns.Add("EMPRESA_SIGLA", [string])
$null = $dtEmp.Columns.Add("EMPRESA_NOME", [string])

foreach ($r in ($shXml.worksheet.sheetData.row | Select-Object -Skip 1)) {
    $cells = @{}
    foreach ($c in $r.c) {
        $col = ($c.r -replace '\d+','')
        $v = $c.v
        if ($c.t -eq 's' -and $null -ne $v) { $v = $shared[[int]$v] }
        $cells[$col] = $v
    }
    $sigla = "$($cells['A'])".Trim().ToUpper()
    $nome  = "$($cells['B'])".Trim()
    if ([string]::IsNullOrWhiteSpace($sigla)) { continue }
    if (-not $seenEmp.ContainsKey($sigla)) {
        $seenEmp[$sigla] = $nome
        $row = $dtEmp.NewRow()
        $row["EMPRESA_SIGLA"] = $sigla
        $row["EMPRESA_NOME"]  = $nome
        $dtEmp.Rows.Add($row)
    }
}
Write-Host "Empresas unicas carregadas em memoria: $($dtEmp.Rows.Count)"

# 4. Ler AerodromosPublicos.csv (Encoding 1252, skip line 1)
$aeroPath = Join-Path $dadosDir "AerodromosPublicos.csv"
$dtAero = New-Object System.Data.DataTable
$null = $dtAero.Columns.Add("Codigo_OACI", [string])
$null = $dtAero.Columns.Add("CIAD", [string])
$null = $dtAero.Columns.Add("Nome", [string])
$null = $dtAero.Columns.Add("Municipio", [string])
$null = $dtAero.Columns.Add("UF", [string])
$null = $dtAero.Columns.Add("Latitude", [object])
$null = $dtAero.Columns.Add("Longitude", [object])

$tfp = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser($aeroPath, [System.Text.Encoding]::GetEncoding(1252))
$tfp.TextFieldType = [Microsoft.VisualBasic.FileIO.FieldType]::Delimited
$tfp.SetDelimiters(";")
$tfp.HasFieldsEnclosedInQuotes = $true
$null = $tfp.ReadLine() # skip line 1 ("Atualizado em: ...")
$headers = $tfp.ReadFields()
$idx = @{}
for ($i=0; $i -lt $headers.Length; $i++) { $idx[$headers[$i].Trim()] = $i }

$aeroMap = @{}
$invCult = [System.Globalization.CultureInfo]::InvariantCulture
while (-not $tfp.EndOfData) {
    $f = $tfp.ReadFields()
    if ($f.Length -lt 10) { continue }
    $oaci = $f[$idx["Código OACI"]].Trim().ToUpper()
    if ([string]::IsNullOrWhiteSpace($oaci) -or $aeroMap.ContainsKey($oaci)) { continue }
    $ciad = $f[$idx["CIAD"]].Trim()
    $nome = $f[$idx["Nome"]].Trim()
    $mun  = $f[$idx["Município"]].Trim()
    $uf   = $f[$idx["UF"]].Trim()
    if ([string]::IsNullOrWhiteSpace($uf)) { $uf = "Não Informado" }
    $latStr = $f[$idx["LATGEOPOINT"]].Trim().Replace(',', '.')
    $lonStr = $f[$idx["LONGEOPOINT"]].Trim().Replace(',', '.')
    $latVal = [DBNull]::Value
    $lonVal = [DBNull]::Value
    $tmpLat = 0.0; $tmpLon = 0.0
    if ([double]::TryParse($latStr, [System.Globalization.NumberStyles]::Float, $invCult, [ref]$tmpLat)) { $latVal = $tmpLat }
    if ([double]::TryParse($lonStr, [System.Globalization.NumberStyles]::Float, $invCult, [ref]$tmpLon)) { $lonVal = $tmpLon }
    $aeroMap[$oaci] = $true
    $row = $dtAero.NewRow()
    $row["Codigo_OACI"] = $oaci
    $row["CIAD"]        = $ciad
    $row["Nome"]        = $nome
    $row["Municipio"]   = $mun
    $row["UF"]          = $uf
    $row["Latitude"]    = $latVal
    $row["Longitude"]   = $lonVal
    $dtAero.Rows.Add($row)
}
$tfp.Close()
Write-Host "Aerodromos publicos carregados em memoria: $($dtAero.Rows.Count)"

# Auditar codigos OACI ausentes nos 5 CSVs (informativo para modelagem Etapa 4)
$missingAll = @{}
foreach ($csvName in @("202401.CSV","202402.CSV","202403.CSV","202404.CSV","202405.CSV")) {
    $srCheck = New-Object System.IO.StreamReader((Join-Path $dadosDir $csvName), [System.Text.Encoding]::GetEncoding(1252))
    $null = $srCheck.ReadLine()
    while (-not $srCheck.EndOfStream) {
        $l = $srCheck.ReadLine()
        if ([string]::IsNullOrWhiteSpace($l)) { continue }
        $p = $l.Split(';')
        $o = $p[3].Trim().ToUpper(); $d = $p[4].Trim().ToUpper()
        if (-not $aeroMap.ContainsKey($o)) { $missingAll[$o] = 1 }
        if (-not $aeroMap.ContainsKey($d)) { $missingAll[$d] = 1 }
    }
    $srCheck.Close()
}
Write-Host ("Codigos OACI presentes em 202401-202405 ausentes de AerodromosPublicos.csv ({0}): {1}" -f $missingAll.Count, (($missingAll.Keys | Sort-Object) -join ", "))

# 5. Criar banco DW_XPTO_Aviacao no SQL Server (RECOVERY SIMPLE, arquivos enxutos)
$sqlSetup = @"
IF DB_ID('DW_XPTO_Aviacao') IS NOT NULL
BEGIN
    ALTER DATABASE DW_XPTO_Aviacao SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
    DROP DATABASE DW_XPTO_Aviacao;
END
GO
CREATE DATABASE DW_XPTO_Aviacao
ON PRIMARY (NAME = N'DW_XPTO_Aviacao_Data', FILENAME = N'.\dados\DW_XPTO_Aviacao.mdf', SIZE = 32MB, FILEGROWTH = 16MB)
LOG ON (NAME = N'DW_XPTO_Aviacao_Log', FILENAME = N'.\dados\DW_XPTO_Aviacao_log.ldf', SIZE = 8MB, FILEGROWTH = 8MB);
GO
ALTER DATABASE DW_XPTO_Aviacao SET RECOVERY SIMPLE;
GO
USE DW_XPTO_Aviacao;
GO
CREATE TABLE dbo.Dim_Empresas_Aereas (
    EMPRESA_SIGLA VARCHAR(10)  NOT NULL CONSTRAINT PK_Dim_Empresas PRIMARY KEY,
    EMPRESA_NOME  NVARCHAR(255) NOT NULL
);
CREATE TABLE dbo.Dim_Aerodromos_Publicos (
    Codigo_OACI VARCHAR(10)   NOT NULL CONSTRAINT PK_Dim_Aerodromos PRIMARY KEY,
    CIAD        VARCHAR(20)   NULL,
    Nome        NVARCHAR(255) NOT NULL,
    Municipio   NVARCHAR(150) NULL,
    UF          NVARCHAR(100) NOT NULL,
    Latitude    FLOAT         NULL,
    Longitude   FLOAT         NULL
);
CREATE TABLE dbo.Fato_Tarifas_202405 (
    ANO      SMALLINT       NOT NULL,
    MES      TINYINT        NOT NULL,
    EMPRESA  VARCHAR(10)    NOT NULL,
    ORIGEM   VARCHAR(10)    NOT NULL,
    DESTINO  VARCHAR(10)    NOT NULL,
    TARIFA   DECIMAL(12,2)  NOT NULL,
    ASSENTOS INT            NOT NULL
);
GO
"@
$setupSqlPath = Join-Path $root "src\setup_dw_xpto.sql"
$sqlSetup | Set-Content -Path $setupSqlPath -Encoding UTF8
sqlcmd -S localhost -E -b -i $setupSqlPath
if ($LASTEXITCODE -ne 0) { throw "Falha ao criar banco DW_XPTO_Aviacao via sqlcmd." }

# 6. BulkCopy para as 3 tabelas
$conn = New-Object System.Data.SqlClient.SqlConnection("Server=localhost;Database=DW_XPTO_Aviacao;Integrated Security=True;")
$conn.Open()

$bcEmp = New-Object System.Data.SqlClient.SqlBulkCopy($conn)
$bcEmp.DestinationTableName = "dbo.Dim_Empresas_Aereas"
$bcEmp.WriteToServer($dtEmp)
$bcEmp.Close()
Write-Host "BulkCopy dbo.Dim_Empresas_Aereas concluido."

$bcAero = New-Object System.Data.SqlClient.SqlBulkCopy($conn)
$bcAero.DestinationTableName = "dbo.Dim_Aerodromos_Publicos"
$bcAero.WriteToServer($dtAero)
$bcAero.Close()
Write-Host "BulkCopy dbo.Dim_Aerodromos_Publicos concluido."

# Carregar 202405.CSV em lotes de 100.000 para manter memoria baixa
$dtFato = New-Object System.Data.DataTable
$null = $dtFato.Columns.Add("ANO", [int16])
$null = $dtFato.Columns.Add("MES", [byte])
$null = $dtFato.Columns.Add("EMPRESA", [string])
$null = $dtFato.Columns.Add("ORIGEM", [string])
$null = $dtFato.Columns.Add("DESTINO", [string])
$null = $dtFato.Columns.Add("TARIFA", [decimal])
$null = $dtFato.Columns.Add("ASSENTOS", [int])

$bcFato = New-Object System.Data.SqlClient.SqlBulkCopy($conn)
$bcFato.DestinationTableName = "dbo.Fato_Tarifas_202405"
$bcFato.BatchSize = 50000
$bcFato.BulkCopyTimeout = 120

$cultPt = [System.Globalization.CultureInfo]::GetCultureInfo("pt-BR")
$sr5 = New-Object System.IO.StreamReader((Join-Path $dadosDir "202405.CSV"), [System.Text.Encoding]::GetEncoding(1252))
$null = $sr5.ReadLine()
$cnt = 0
while (-not $sr5.EndOfStream) {
    $line = $sr5.ReadLine()
    if ([string]::IsNullOrWhiteSpace($line)) { continue }
    $p = $line.Split(';')
    $r = $dtFato.NewRow()
    $r["ANO"]      = [int16]$p[0]
    $r["MES"]      = [byte]$p[1]
    $r["EMPRESA"]  = $p[2].Trim().ToUpper()
    $r["ORIGEM"]   = $p[3].Trim().ToUpper()
    $r["DESTINO"]  = $p[4].Trim().ToUpper()
    $r["TARIFA"]   = [decimal]::Parse($p[5], $cultPt)
    $r["ASSENTOS"] = [int]$p[6]
    $dtFato.Rows.Add($r)
    $cnt++
    if ($dtFato.Rows.Count -ge 100000) {
        $bcFato.WriteToServer($dtFato)
        $dtFato.Clear()
    }
}
if ($dtFato.Rows.Count -gt 0) {
    $bcFato.WriteToServer($dtFato)
    $dtFato.Clear()
}
$sr5.Close()
$bcFato.Close()
$conn.Close()
Write-Host "BulkCopy dbo.Fato_Tarifas_202405 concluido ($cnt linhas)."

# Criar indice de cobertura na fato para consulta rapida do SSRS
sqlcmd -S localhost -E -b -d DW_XPTO_Aviacao -Q "CREATE INDEX IX_Fato_202405_Rota ON dbo.Fato_Tarifas_202405 (EMPRESA, ORIGEM, DESTINO) INCLUDE (TARIFA, ASSENTOS);"
if ($LASTEXITCODE -ne 0) { throw "Falha ao criar indice IX_Fato_202405_Rota." }

$freeAfter = (Get-PSDrive C).Free / 1GB
Write-Host ("Espaco livre apos Etapa 1: {0:N2} GB" -f $freeAfter)
