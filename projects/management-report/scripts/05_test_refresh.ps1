# Proves the refresh works. Each part uses its own copy, so the original workbook is not changed.
# Usage: .\05_test_refresh.ps1 -Workbook <xlsx> -Data <generator output folder> -Work <temp folder> -Part Months|December|Broken
param([Parameter(Mandatory)][string]$Workbook, [Parameter(Mandatory)][string]$Data, [Parameter(Mandatory)][string]$Work, [ValidateSet('Months','December','Broken')][string]$Part)
$ErrorActionPreference = 'Stop'; $env:PYTHONIOENCODING = 'utf-8'; $env:PYTHONDONTWRITEBYTECODE = '1'
$dir = Join-Path $Work "$Part-$(Get-Date -Format HHmmssfff)"; New-Item -ItemType Directory $dir | Out-Null
Copy-Item $Workbook "$dir\book.xlsx"; $todo = @()
$x = New-Object -ComObject Excel.Application; $x.DisplayAlerts = $false
try {
    $wb = $x.Workbooks.Open("$dir\book.xlsx"); $s = $wb.Worksheets.Item('Settings'); $c = $wb.Worksheets.Item('Checks')
    if ($Part -eq 'Months') { foreach ($m in 3, 8) { $s.Range('C6').Formula = "2026-0$m-01"; $x.CalculateFull(); $wb.SaveCopyAs("$dir\m$m.xlsx"); $todo += $m } }
    else {
        Copy-Item "$Data\source_data" "$dir\src" -Recurse; Copy-Item "$Data\next_month_example\*" "$dir\src" -Recurse -Force
        if ($Part -eq 'Broken') { $k = "$dir\src\bank\bank_2026-08.csv"; $l = Get-Content $k; ($l[0..9] + $l[11..($l.Count - 1)]) | Set-Content $k -Encoding utf8 }
        $s.Range('C7').Formula = "$dir\src"; $s.Range('C6').Formula = '2026-12-01'; $sw = [Diagnostics.Stopwatch]::StartNew()
        $wb.RefreshAll(); $x.CalculateUntilAsyncQueriesDone(); $x.CalculateFull()
        "$Part refresh: $([int]$sw.Elapsed.TotalSeconds) seconds"
        if ($Part -eq 'December') { $wb.SaveCopyAs("$dir\m12.xlsx"); $todo += 12 } else { "One bank line removed on purpose: $($c.Range('F15').Text), bank difference $($c.Range('E5').Text)"; if ($c.Range('F5').Text -notlike '*Check*') { throw 'The missing bank line was NOT caught' } }
    }
} finally { try { $wb.Close($false) } catch {}; $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
foreach ($m in $todo) { python "$PSScriptRoot\03_test_workbook.py" "$dir\m$m.xlsx" "$Data\answer_key.json" $m }
