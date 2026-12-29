# Compares the measures of the report open in Power BI Desktop with the answer key.
# Usage: open ServiceDesk.pbip in Power BI Desktop, click Refresh, then: .\03_test_report.ps1 -AnswerKey <path to answer_key.json>
param([Parameter(Mandatory)][string]$AnswerKey)
$ErrorActionPreference = 'Stop'
$dll = Get-ChildItem "$env:ProgramFiles\Microsoft.NET\ADOMD.NET" -Recurse -Filter Microsoft.AnalysisServices.AdomdClient.dll | Select-Object -Last 1; Add-Type -Path $dll.FullName
function Get-Rows($dax) { $k = $c.CreateCommand(); $k.CommandText = $dax; $r = $k.ExecuteReader(); while ($r.Read()) { , @(0..($r.FieldCount - 1) | ForEach-Object { if ($r.IsDBNull($_)) { 0 } else { $r.GetValue($_) } }) }; $r.Close() }
$found = $false
foreach ($e in Get-Process msmdsrv -ErrorAction SilentlyContinue) {
    $line = netstat -ano | Select-String "LISTENING\s+$($e.Id)$" | Select-Object -First 1; if (-not $line) { continue }
    $c = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection "Data Source=localhost:$(($line.ToString() -split '\s+')[2] -replace '.*:')"; $c.Open()
    if (@(Get-Rows 'SELECT [Name] FROM $SYSTEM.TMSCHEMA_TABLES' | Where-Object { $_[0] -eq 'Holidays' }).Count) { $found = $true; break }; $c.Close() }
if (-not $found) { throw 'ServiceDesk is not open in Power BI Desktop' }
$key = Get-Content $AnswerKey -Raw | ConvertFrom-Json; $script:n = 0; $script:bad = 0
function Test-Value($name, $got, $want, $tol = 0.011) { $script:n++; if ([math]::Abs([double]$got - [double]$want) -gt $tol) { $script:bad++; "  FAIL ${name}: report $got expected $want" } }
$ms = '"r",[Received],"f",[Finished],"o",[On Time],"p",[On Time %],"d",[Average Days],"l",[Late]'
function Test-Facts($name, $r, $q, $w) {
    Test-Value "$name received" $r[$q] $w.received; Test-Value "$name finished" $r[$q + 1] $w.done; Test-Value "$name on time" $r[$q + 2] $w.on_time; Test-Value "$name late" $r[$q + 5] ($w.done - $w.on_time)
    if ($w.done) { Test-Value "$name share" $r[$q + 3] ($w.on_time / $w.done) 1e-6; Test-Value "$name days" $r[$q + 4] ($w.days / $w.done) 1e-6 } }
foreach ($r in Get-Rows "EVALUATE SUMMARIZECOLUMNS('Date'[MonthNo],$ms,`"open`",[Open at End],`"c`",[Completed])") { $m = '2026-{0:00}' -f $r[0]; Test-Facts $m $r 1 $key.months.$m; Test-Value "$m open" $r[7] $key.open.$m; Test-Value "$m completed" $r[8] $key.completed.$m }
foreach ($r in Get-Rows "EVALUATE SUMMARIZECOLUMNS('Language'[Language],$ms,`"fee`",[Fees],`"h`",[Production Hours])") { if ($r[1] -eq 0) { continue }; Test-Facts $r[0] $r 1 $key.languages.($r[0]); Test-Value "$($r[0]) fees" $r[7] $key.fees.($r[0]); Test-Value "$($r[0]) hours" $r[8] $key.production.($r[0]) 0.05 }
$seen = 0
foreach ($r in Get-Rows "EVALUATE SUMMARIZECOLUMNS(Service[Service],'Language'[Language],$ms)") { if ($r[2] -eq 0) { continue }; $seen++; Test-Facts "$($r[0])|$($r[1])" $r 2 $key.services."$($r[0])|$($r[1])" }
Test-Value 'service rows' $seen @($key.services.PSObject.Properties).Count
foreach ($r in Get-Rows "EVALUATE SUMMARIZECOLUMNS('Time'[Person],`"h`",[Hours],`"p`",[Production Hours],`"c`",[Done by Person],`"d`",[Hours per Day])") {
    $w = $key.people.($r[0]); Test-Value "$($r[0]) hours" $r[1] $w.hours 0.05; Test-Value "$($r[0]) production" $r[2] $w.production 0.05; Test-Value "$($r[0]) completed" $r[3] $w.completed; Test-Value "$($r[0]) per day" $r[4] ($w.hours / $w.days) 0.001 }
foreach ($r in Get-Rows "EVALUATE SUMMARIZECOLUMNS('Time'[Task],`"h`",[Hours])") { Test-Value "task $($r[0])" $r[1] $key.tasks.($r[0]) 0.05 }
foreach ($r in Get-Rows "EVALUATE SELECTCOLUMNS('Data Check',`"n`",'Data Check'[CheckNo],`"f`",'Data Check'[Found])") { switch ($r[0]) { 2 { Test-Value 'repeats' $r[1] $key.issues.repeats } 4 { Test-Value 'bad dates' $r[1] $key.issues.dates } 5 { Test-Value 'no price' $r[1] $key.issues.price } } }
$r = @(Get-Rows "EVALUATE ROW(`"a`",[Fee per Hour],`"b`",[On Time Note],`"c`",[Late Note],`"d`",[Fee Note],`"e`",[Open Note])"); if ($r[0] -is [array]) { $r = $r[0] }
Test-Value 'fee per hour' $r[0] ($key.fees.all / $key.production.all) 0.01
$r -join ' | '; "$($n - $bad) of $n report figures match the answer key"; $c.Close(); if ($bad) { exit 1 }
