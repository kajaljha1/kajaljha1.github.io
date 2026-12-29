# Compares the DAX measures of the model open in Power BI Desktop with the answer key.
# Usage: open the report in Power BI Desktop and click Refresh first (a refresh started from outside can freeze it), then: .\05_test_report.ps1 -AnswerKey <answer_key.json>
param([Parameter(Mandatory)][string]$AnswerKey)
$ErrorActionPreference = 'Stop'
$dll = Get-ChildItem "$env:ProgramFiles\Microsoft.NET\ADOMD.NET" -Recurse -Filter Microsoft.AnalysisServices.AdomdClient.dll | Select-Object -Last 1; Add-Type -Path $dll.FullName
$c = $null; $db = $null
function Get-Rows($dax) { $k = $c.CreateCommand(); $k.CommandText = $dax; $r = $k.ExecuteReader(); while ($r.Read()) { , @(0..($r.FieldCount - 1) | ForEach-Object { if ($r.IsDBNull($_)) { 0 } else { $r.GetValue($_) } }) }; $r.Close() }
foreach ($e in Get-Process msmdsrv -ErrorAction SilentlyContinue) {
    $line = netstat -ano | Select-String "LISTENING\s+$($e.Id)$" | Select-Object -First 1; if (-not $line) { continue }
    $c = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection "Data Source=localhost:$(($line.ToString() -split '\s+')[2] -replace '.*:')"; $c.Open()
    $db = @(Get-Rows 'SELECT [CATALOG_NAME] FROM $SYSTEM.DBSCHEMA_CATALOGS')[0]
    if (@(Get-Rows 'SELECT [Name] FROM $SYSTEM.TMSCHEMA_TABLES' | Where-Object { $_[0] -eq 'Cost Type' }).Count) { break }; $c.Close(); $db = $null }
if (-not $db) { throw 'ProductProfit is not open in Power BI Desktop' }
$key = Get-Content $AnswerKey -Raw | ConvertFrom-Json; $script:n = 0; $script:bad = 0
function Test-Value($name, $got, $want, $tol = 0.011) { $script:n++; if ([math]::Abs([double]$got - [double]$want) -gt $tol) { $script:bad++; "  FAIL ${name}: report $got expected $want" } }
$cols = 'net_sales', 'cost', 'fees', 'shipping', 'ads', 'profit', 'units'; $ms = '"a",[Net Sales],"b",[Product Cost],"c",[Channel Fees],"d",[Shipping],"e",[Ad Spend],"f",[Profit],"g",[Units]'
foreach ($g in @('months', "'Date'[MonthStart]"), @('products', "'Date'[Year],Product[SKU]"), @('channels', "'Date'[Year],Channel[Channel]")) {
    $seen = 0
    foreach ($r in Get-Rows "EVALUATE SUMMARIZECOLUMNS($($g[1]),$ms)") {
        $q = $r.Count - 7; $id = if ($g[0] -eq 'months') { ([datetime]$r[0]).ToString('yyyy-MM') } else { "$($r[0])|$($r[1])" -replace 'NO-PRODUCT', 'BRAND' }
        $want = $key.($g[0]).$id; if (-not $want) { $script:bad++; "  FAIL unexpected row $id"; continue }; $seen++
        for ($i = 0; $i -lt 7; $i++) { Test-Value "$($g[0]) $id $($cols[$i])" $r[$q + $i] $want.($cols[$i]) } }
    Test-Value "$($g[0]) row count" $seen @($key.($g[0]).PSObject.Properties).Count }
# Comparison with last year must use January to November only, because December 2026 has not happened yet
$ly = @{ s = 0; p = 0 }; $ty = @{ s = 0; p = 0 }
foreach ($m in $key.months.PSObject.Properties) { if ($m.Name -like '2026-*') { $ty.s += $m.Value.net_sales; $ty.p += $m.Value.profit } elseif ($m.Name -ne '2025-12') { $ly.s += $m.Value.net_sales; $ly.p += $m.Value.profit } }
$r = @(Get-Rows "EVALUATE CALCULATETABLE(ROW(`"a`",[Net Sales],`"b`",[Net Sales LY],`"c`",[Profit],`"d`",[Profit LY],`"e`",[Products Losing Money],`"f`",[Sales Note],`"g`",[Profit Note],`"h`",[Loss Note],`"i`",[Checks Result]),'Date'[Year]=2026)")[0]
if ($r[0] -is [array]) { $r = $r[0] }
Test-Value '2026 sales' $r[0] $ty.s 0.2; Test-Value 'same months 2025 sales' $r[1] $ly.s 0.2; Test-Value '2026 profit' $r[2] $ty.p 0.2; Test-Value 'same months 2025 profit' $r[3] $ly.p 0.2
$loss = @($key.products.PSObject.Properties | Where-Object { $_.Name -like '2026|*-*' -and $_.Name -notlike '*HL-999' -and $_.Value.profit -lt 0 }).Count; Test-Value 'products losing money' $r[4] $loss
"$($r[5]) | $($r[6]) | $($r[7]) | $($r[8])"; "$($n - $bad) of $n report figures match the answer key"; $c.Close(); if ($bad) { exit 1 }
