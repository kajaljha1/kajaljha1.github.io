# Saves PNG pictures of the sheets. The workbook is opened read-only. Usage: .\05_export_pictures.ps1 -Workbook <xlsx> -OutDir <folder>
param([Parameter(Mandatory)][string]$Workbook, [Parameter(Mandatory)][string]$OutDir, [double]$Scale = 1.5)
New-Item -ItemType Directory -Force $OutDir | Out-Null
$x = New-Object -ComObject Excel.Application; $x.DisplayAlerts = $false; $x.Visible = $false; $hints = $x.ErrorCheckingOptions.BackgroundChecking
try {
    $wb = $x.Workbooks.Open($Workbook, 0, $true); $x.ErrorCheckingOptions.BackgroundChecking = $false; $x.Calculation = -4135; $tmp = $wb.Worksheets.Add()
    foreach ($p in @('Start','A1:C32','0_start'),@('Home','A1:J39','1_home'),@('Entries','A1:H5,A240:H262','2_entries'),@('Plan','A1:H41','3_plan'),@('Stock','A1:P29','4_stock'),@('Order','A1:I29','5_order'),@('Batch_Sheet','A1:F30','6_batch_sheet'),@('Items','A1:J30','7_items'),@('Recipes','A1:K30','8_recipes'),@('Checks','A1:F17','9_checks')) {
        $w = $wb.Worksheets.Item($p[0]); $w.Activate()
        if ($p[1] -match ',') { $w.Rows.Item('6:239').Hidden = $true; $r = $w.Range('A1:H262') } else { $r = $w.Range($p[1]) }
        $wd = $r.Width * $Scale; $ht = $r.Height * $Scale
        $tmp.Activate(); $o = $tmp.ChartObjects().Add(0, 0, $wd, $ht); $o.Activate(); $o.Chart.ChartArea.Format.Line.Visible = 0
        for ($n = 0; $n -lt 8 -and $o.Chart.Shapes.Count -eq 0; $n++) { if ($n) { Start-Sleep -Milliseconds 500 }; try { [void]$r.CopyPicture(1, -4147); $o.Activate(); [void]$o.Chart.Paste() } catch { Write-Verbose "$($p[2]) try $n`: $($_.Exception.Message)" -Verbose } }   # the clipboard is sometimes busy
        $s = $o.Chart.Shapes.Item(1); $s.LockAspectRatio = 0; $s.Left = 0; $s.Top = 0; $s.Width = $wd; $s.Height = $ht
        [void]$o.Chart.Export((Join-Path $OutDir "$($p[2]).png")); [void]$o.Delete(); "$($p[2]).png"
    }
} finally { $x.ErrorCheckingOptions.BackgroundChecking = $hints; try { $wb.Close($false) } catch {}; $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
