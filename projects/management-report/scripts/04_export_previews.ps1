# Saves PNG pictures of the report pages. Usage: .\04_export_previews.ps1 -Workbook <xlsx> -OutDir <folder>
param([Parameter(Mandatory)][string]$Workbook, [Parameter(Mandatory)][string]$OutDir, [double]$Scale = 1.5)
# Excel groups digits by the PC's region (1,26,761 in India). Pictures use 126,761, as most overseas clients will see it.
# Only the read-only copy in memory is changed; the values stay the same.
function Get-Total($r) { $n = 0.0; foreach ($v in $r.Value2) { if ($v -is [double]) { $n += $v } }; [math]::Round($n, 4) }
function Set-Commas($r) {
    foreach ($c in $r.Cells) { $s = [string]$c.Text; if ($s -notmatch '\d,\d\d,\d{3}') { continue }
        $new = [regex]::Replace($s, '\d[\d,]*\d', { param($m) $d = $m.Value.Replace(',', ''); if ($m.Value.Contains(',')) { ([decimal]$d).ToString('#,##0', [Globalization.CultureInfo]::InvariantCulture) } else { $m.Value } })
        if ($c.Value2 -is [double]) { $q = '"' + $new + '"'; $c.NumberFormat = "$q;$q;$q" } else { $c.Value2 = $new } }
}
New-Item -ItemType Directory -Force $OutDir | Out-Null
$x = New-Object -ComObject Excel.Application; $x.DisplayAlerts = $false; $x.Visible = $false; $x.ScreenUpdating = $true; $hints = $x.ErrorCheckingOptions.BackgroundChecking
try {
    $wb = $x.Workbooks.Open($Workbook, 0, $true); $x.ErrorCheckingOptions.BackgroundChecking = $false; $x.Calculation = -4135; $tmp = $wb.Worksheets.Add()   # manual calculation: nothing is worked out again
    foreach ($p in @('Summary','A1:L47','1_summary'),@('P&L','A1:M26','2_profit_and_loss'),@('Trend','A1:O24','3_trend'),@('Receivables','B1:J30','4_receivables'),@('Actions','B1:F47','5_actions'),@('Checks','A1:F18','6_checks'),@('Data_Issues','A1:N8','7_data_issues'),@('Start','A1:B40','0_start')) {
        $w = $wb.Worksheets.Item($p[0]); $w.Activate(); $r = $w.Range($p[1]); $before = Get-Total $r; Set-Commas $r; if ((Get-Total $r) -ne $before) { throw "Values changed on $($p[0])" }; $wd = $r.Width * $Scale; $ht = $r.Height * $Scale
        [void]$r.CopyPicture(1, -4147); $tmp.Activate(); $o = $tmp.ChartObjects().Add(0, 0, $wd, $ht); $o.Activate(); $o.Chart.ChartArea.Format.Line.Visible = 0; [void]$o.Chart.Paste()
        $s = $o.Chart.Shapes.Item(1); $s.LockAspectRatio = 0; $s.Left = 0; $s.Top = 0; $s.Width = $wd; $s.Height = $ht
        [void]$o.Chart.Export((Join-Path $OutDir "$($p[2]).png")); [void]$o.Delete(); "$($p[2]).png"
    }
} finally { $x.ErrorCheckingOptions.BackgroundChecking = $hints; try { $wb.Close($false) } catch {}; $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
