# Opens the workbook in Excel, recalculates, saves. Optional: applies test edits first and saves to another file.
# Usage: .\03_recalculate.ps1 -Workbook <xlsx> [-Scenarios <json>] [-OutDir <folder>]
param([Parameter(Mandatory)][string]$Workbook, [string]$Scenarios, [string]$OutDir)
$x = New-Object -ComObject Excel.Application; $x.DisplayAlerts = $false; $x.Visible = $false
try {
    if (-not $Scenarios) {
        $wb = $x.Workbooks.Open($Workbook, 0); $sw = [Diagnostics.Stopwatch]::StartNew(); $x.CalculateFull(); "Full recalculation: $([math]::Round($sw.Elapsed.TotalSeconds, 2)) s"
        $wb.RemovePersonalInformation = $true; $wb.Save(); $wb.Close($false); return
    }
    New-Item -ItemType Directory -Force $OutDir | Out-Null
    foreach ($s in (Get-Content $Scenarios -Raw -Encoding UTF8 | ConvertFrom-Json)) {
        $wb = $x.Workbooks.Open($Workbook, 0, $true); $x.Calculation = -4135
        foreach ($e in $s.edits) {
            $c = $wb.Worksheets.Item($e.sheet).Range($e.cell)
            if ($null -eq $e.value) { [void]$c.ClearContents() } elseif ($e.date) { $c.Value2 = [datetime]::Parse($e.value).ToOADate() } elseif ($e.value -is [string]) { $c.Value2 = [string]$e.value } else { $c.Value2 = [double]$e.value }
        }
        $sw = [Diagnostics.Stopwatch]::StartNew(); $x.Calculation = -4105; $x.CalculateFull()
        $wb.SaveCopyAs((Join-Path $OutDir "$($s.name).xlsx")); $wb.Close($false); "$($s.name): $([math]::Round($sw.Elapsed.TotalSeconds, 2)) s"
    }
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
