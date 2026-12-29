# Builds the reporting workbook with desktop Excel: Power Query, tables, report sheets and charts.
# Usage: .\02_build_workbook.ps1 -Source <folder with sales, expenses, bank, setup> -Out <new .xlsx path>
param([Parameter(Mandatory)][string]$Source, [Parameter(Mandatory)][string]$Out, [string]$ShownFolder = 'C:\Reporting\source_data')
$ErrorActionPreference = 'Stop'
function C([string]$h) { [Convert]::ToInt32($h.Substring(4,2) + $h.Substring(2,2) + $h.Substring(0,2), 16) }
$navy = C '1F3A5F'; $blue = C '257DE0'; $ink = C '191919'; $grey = C '666666'; $line = C 'D9DEE5'; $pale = C 'F2F5F9'; $yellow = C 'FFF2CC'; $white = C 'FFFFFF'; $bad = C 'B42324'; $good = C '006C10'
$money = '#,##0;(#,##0);"-"'; $pct = '0.0%;(0.0%);"-"'; $day = 'dd mmm yyyy'; $mon = 'mmm yyyy'
$x = New-Object -ComObject Excel.Application; $x.DisplayAlerts = $false; $x.ScreenUpdating = $false
function F($ws, $a, $v) { try { $ws.Range($a).Formula = [string]$v } catch { throw "$($ws.Name)!$a rejected: $v" } }
function Head($ws, $a, $vals) { $r = $ws.Range($a); for ($i = 0; $i -lt $vals.Count; $i++) { $r.Offset(0, $i).Formula = [string]$vals[$i] }; $h = $r.Resize(1, $vals.Count); $h.Font.Bold = $true; $h.Font.Color = $white; $h.Interior.Color = $navy; $h.WrapText = $true; $h.VerticalAlignment = -4108 }
function Fmt($ws, $a, $f) { try { $ws.Range([string]$a).NumberFormat = [string]$f } catch { throw "$($ws.Name)!$a format rejected: $f" } }
function Widths($ws, $w) { for ($i = 0; $i -lt $w.Count; $i++) { $ws.Columns.Item($i + 1).ColumnWidth = [double]$w[$i] } }
function Title($ws, $t, $s) { F $ws 'B1' $t; $ws.Range('B1').Font.Size = 18; $ws.Range('B1').Font.Bold = $true; $ws.Range('B1').Font.Color = $navy; F $ws 'B2' $s; $ws.Range('B2').Font.Color = $grey }
function Sect($ws, $a, $t) { F $ws $a $t; $ws.Range($a).Font.Bold = $true; $ws.Range($a).Font.Size = 12; $ws.Range($a).Font.Color = $navy }
function Rule($ws, $a) { $b = $ws.Range($a).Borders.Item(12); $b.LineStyle = 1; $b.Color = $line; $b = $ws.Range($a).Borders.Item(9); $b.LineStyle = 1; $b.Color = $line }
function Total($ws, $a) { $ws.Range($a).Font.Bold = $true; $ws.Range($a).Interior.Color = $pale; $b = $ws.Range($a).Borders.Item(8); $b.LineStyle = 1; $b.Color = $navy }
try {
    $wb = $x.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item(2).Delete() }
    $wb.Styles.Item('Normal').Font.Name = 'Arial'; $wb.Styles.Item('Normal').Font.Size = 10
    $names = 'Start','Summary','P&L','Trend','Receivables','Actions','Checks','Settings','Data_Issues','Data_Sales','Data_Expenses','Data_Bank','Data_Budget','Data_Customers'
    $S = @{}; $wb.Worksheets.Item(1).Name = $names[0]
    foreach ($n in $names[1..13]) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $wb.Worksheets.Item($wb.Worksheets.Count).Name = $n }
    foreach ($n in $names) { $S[$n] = $wb.Worksheets.Item($n) }

    # ---- Settings
    $w = $S['Settings']; Title $w 'Settings' 'Change only the yellow cells.'
    Head $w 'B4' @('Setting','Value','What it does')
    $set = @(@('Business name','Brightleaf Supplies','Shown on every report','BizName'), @('Report month','2026-11-01','Pick the month to report. Every page follows it','ReportMonth'),
        @('Source folder',$Source,'Folder that holds the sales, expenses, bank and setup sub-folders','SourceFolder'), @('First month of the year','2026-01-01','Year-to-date figures start here','FYStart'),
        @('Opening bank balance','110000','Balance before the first bank line loaded','OpeningBank'), @('Flag a variance above (%)','0.1','A line is flagged only if it passes BOTH limits','VarPct'), @('Flag a variance above ($)','500','See above','VarAmt'))
    $r = 5; foreach ($i in $set) { F $w "B$r" $i[0]; F $w "C$r" $i[1]; F $w "D$r" $i[2]; [void]$wb.Names.Add($i[3], "=Settings!`$C`$$r"); $r++ }
    F $w 'B12' 'Report date (month end)'; F $w 'C12' '=EOMONTH(ReportMonth,0)'; F $w 'D12' 'Worked out for you'; [void]$wb.Names.Add('AsOf', '=Settings!$C$12')
    $w.Range('C5:C11').Interior.Color = $yellow; $w.Range('C5:C12').HorizontalAlignment = -4131
    Fmt $w 'C6' $mon; Fmt $w 'C8' $mon; Fmt $w 'C9' '$#,##0'; Fmt $w 'C10' '0%'; Fmt $w 'C11' '$#,##0'; Fmt $w 'C12' $day
    F $w 'F4' 'Months'; F $w 'F5' '=FYStart'; F $w 'F6:F16' '=EDATE(F5,1)'; Fmt $w 'F5:F16' $mon; $w.Range('F4:F16').Font.Color = $grey
    [void]$w.Range('C6').Validation.Add(3, 1, 1, '=$F$5:$F$16'); $w.Range('C6').Validation.ErrorMessage = 'Please pick a month from the list.'
    Rule $w 'B5:D12'; Widths $w @(2, 28, 46, 62, 3, 11)

    # ---- Power Query
    $wb.Queries.FastCombine = $true
    $load = @()
    foreach ($b in ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'power_query.m')) -split '(?m)^//# ' | Select-Object -Skip 1)) {
        $nl = $b.IndexOf("`n"); $h = $b.Substring(0, $nl).Trim() -split ' \| '; [void]$wb.Queries.Add($h[0], $b.Substring($nl + 1).Trim())
        if ($h[1] -like 'tbl*') { $load += ,@($h[0], $h[1]) }
    }
    $where = @{ tblSales = 'Data_Sales','A1'; tblExpenses = 'Data_Expenses','A1'; tblBank = 'Data_Bank','A1'; tblBudget = 'Data_Budget','A1'; tblCustomers = 'Data_Customers','A1'; tblIssues = 'Data_Issues','A1'; tblImport = 'Data_Issues','J1' }
    $T = @{}
    foreach ($q in $load) {
        $w = $S[$where[$q[1]][0]]
        $lo = $w.ListObjects.Add(0, "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=$($q[0]);Extended Properties=`"`"", $true, 1, $w.Range($where[$q[1]][1]))
        $lo.QueryTable.CommandType = 2; $lo.QueryTable.CommandText = @("SELECT * FROM [$($q[0])]"); $lo.QueryTable.BackgroundQuery = $false; $lo.QueryTable.AdjustColumnWidth = $false
        [void]$lo.QueryTable.Refresh($false); $lo.Name = $q[1]; $lo.TableStyle = 'TableStyleLight9'; $T[$q[1]] = $lo
        "{0}: {1} rows" -f $q[1], $lo.ListRows.Count
    }
    function Calc($tb, $n, $f, $fmt) { $c = $T[$tb].ListColumns.Add(); $c.Name = $n; $c.DataBodyRange.NumberFormat = 'General'; $c.DataBodyRange.Formula = $f; $c.DataBodyRange.NumberFormat = $fmt }
    $m2 = '#,##0.00;(#,##0.00);"-"'
    Calc 'tblBank' 'Check' '=IF([@Date]>AsOf,"Later month",IF([@[Matched To]]="Several","Covers several invoices",IF([@[Matched To]]="","No reference",IF(COUNTIFS(tblSales[Invoice No],[@[Matched To]])+COUNTIFS(tblExpenses[Bill No],[@[Matched To]])=0,"Number not found","Matched"))))' 'General'
    Calc 'tblBank' 'In Key' '=IF(AND([@[Money In]]>0,[@Check]<>"Matched",[@Check]<>"Later month"),[@[Money In]]+ROW()/10^7,0)' $m2
    Calc 'tblBank' 'Out Key' '=IF(AND([@[Money Out]]>0,[@Check]<>"Matched",[@Check]<>"Later month"),[@[Money Out]]+ROW()/10^7,0)' $m2
    Calc 'tblSales' 'Credits' '=IF([@Type]="Invoice",SUMIFS([Amount],[Applies To],[@[Invoice No]],[Invoice Date],"<="&AsOf),0)' $m2
    Calc 'tblSales' 'Received' '=IF([@Type]="Invoice",SUMIFS(tblBank[Money In],tblBank[Matched To],[@[Invoice No]],tblBank[Date],"<="&AsOf),0)' $m2
    Calc 'tblSales' 'Outstanding' '=IF(AND([@Type]="Invoice",[@[Invoice Date]]<=AsOf),ROUND([@Amount]+[@Credits]-[@Received],2),0)' $m2
    Calc 'tblSales' 'Days Overdue' '=IF([@Outstanding]>0,MAX(0,AsOf-[@[Due Date]]),0)' '0;-0;"-"'
    Calc 'tblSales' 'List Key' '=IF([@[Days Overdue]]>0,[@Outstanding]+ROW()/10^7,0)' $m2
    Calc 'tblSales' 'Overpaid Key' '=IF([@Outstanding]<0,-[@Outstanding]+ROW()/10^7,0)' $m2
    Calc 'tblExpenses' 'Paid' '=SUMIFS(tblBank[Money Out],tblBank[Matched To],[@[Bill No]],tblBank[Date],"<="&AsOf)' $m2
    Calc 'tblExpenses' 'Overpaid' '=IF([@[Bill Date]]<=AsOf,MAX(0,ROUND([@Paid]-[@Amount],2)),0)' $m2
    Calc 'tblExpenses' 'List Key' '=IF([@Overpaid]>0,[@Overpaid]+ROW()/10^7,0)' $m2
    $own = 'tblSales[Customer],[@Customer],tblSales[Outstanding],">0",tblSales[Days Overdue]'
    Calc 'tblCustomers' 'Total Owed' '=SUMIFS(tblSales[Outstanding],tblSales[Customer],[@Customer],tblSales[Outstanding],">0")' $m2
    Calc 'tblCustomers' 'Not Due' "=SUMIFS(tblSales[Outstanding],$own,0)" $m2
    Calc 'tblCustomers' 'Late 1-30' "=SUMIFS(tblSales[Outstanding],$own,`">0`",tblSales[Days Overdue],`"<=30`")" $m2
    Calc 'tblCustomers' 'Late 31-60' "=SUMIFS(tblSales[Outstanding],$own,`">30`",tblSales[Days Overdue],`"<=60`")" $m2
    Calc 'tblCustomers' 'Late 61-90' "=SUMIFS(tblSales[Outstanding],$own,`">60`",tblSales[Days Overdue],`"<=90`")" $m2
    Calc 'tblCustomers' 'Over 90' "=SUMIFS(tblSales[Outstanding],$own,`">90`")" $m2
    Calc 'tblCustomers' 'Sort Key' '=IF([@[Total Owed]]>0,[@[Total Owed]]-[@[Not Due]]+[@[Total Owed]]/10^6+ROW()/10^9,0)' $m2
    foreach ($p in @('tblSales','Invoice Date',$day),@('tblSales','Month',$mon),@('tblSales','Amount',$m2),@('tblSales','Due Date',$day),@('tblExpenses','Bill Date',$day),@('tblExpenses','Month',$mon),@('tblExpenses','Amount',$m2),@('tblBank','Date',$day),@('tblBank','Money In',$m2),@('tblBank','Money Out',$m2),@('tblBank','Balance',$m2),@('tblBudget','Month',$mon),@('tblBudget','Amount',$money),@('tblIssues','Amount',$m2)) { $T[$p[0]].ListColumns.Item($p[1]).DataBodyRange.NumberFormat = $p[2] }
    Widths $S['Data_Sales'] @(12,13,11,27,19,12,12,12,13,21,11,11,12,10,12,12); Widths $S['Data_Expenses'] @(12,13,11,25,24,12,19,24,12,11,12); Widths $S['Data_Bank'] @(13,40,24,12,12,13,14,20,24,12,12)
    Widths $S['Data_Budget'] @(26,12,12); Widths $S['Data_Customers'] @(28,11,12,12,12,12,12,12,12); Widths $S['Data_Issues'] @(11,23,13,26,12,32,24,3,3,12,14,19,17,13)

    # ---- P&L
    $w = $S['P&L']; Title $w 'Profit & loss' '=BizName&"  |  "&TEXT(ReportMonth,"mmmm yyyy")&"  |  Dollars, excluding sales tax"'
    F $w 'C4' 'This month'; F $w 'I4' 'Year to date'; $w.Range('C4,I4').Font.Bold = $true
    Head $w 'B5' @('Line','Actual','Budget','Better / (worse)','%','Flag'); Head $w 'I5' @('Actual','Budget','Better / (worse)','%','Flag')
    $costs = @{8='Cost of goods sold';9='Freight & delivery';13='Wages';14='Rent & utilities';15='Vehicles & travel';16='Marketing';17='Software & phones';18='Repairs & maintenance';19='Professional fees';20='Bank charges';21='Uncategorised'}
    F $w 'B7' 'Revenue'; F $w 'B10' 'Gross profit'; F $w 'B11' 'Gross margin'; F $w 'B12' 'Overheads'; F $w 'B22' 'Total overheads'; F $w 'B23' 'Net profit'; F $w 'B24' 'Net margin'
    foreach ($k in $costs.Keys) { F $w "B$k" $costs[$k] }
    F $w 'C7' '=SUMIFS(tblSales[Amount],tblSales[Month],ReportMonth)'; F $w 'I7' '=SUMIFS(tblSales[Amount],tblSales[Month],">="&FYStart,tblSales[Month],"<="&ReportMonth)'
    foreach ($a in 'D7','D8:D9','D13:D21') { F $w $a ('=SUMIFS(tblBudget[Amount],tblBudget[Account],$B' + ($a -replace '^D(\d+).*','$1') + ',tblBudget[Month],ReportMonth)') }
    foreach ($a in 'J7','J8:J9','J13:J21') { F $w $a ('=SUMIFS(tblBudget[Amount],tblBudget[Account],$B' + ($a -replace '^J(\d+).*','$1') + ',tblBudget[Month],">="&FYStart,tblBudget[Month],"<="&ReportMonth)') }
    foreach ($p in '8:9','13:21') { $a, $z = $p -split ':'
        F $w "C${a}:C$z" "=SUMIFS(tblExpenses[Amount],tblExpenses[Account],`$B$a,tblExpenses[Month],ReportMonth)"
        F $w "I${a}:I$z" "=SUMIFS(tblExpenses[Amount],tblExpenses[Account],`$B$a,tblExpenses[Month],`">=`"&FYStart,tblExpenses[Month],`"<=`"&ReportMonth)"
        F $w "E${a}:E$z" "=D$a-C$a"; F $w "K${a}:K$z" "=J$a-I$a"; F $w "O${a}:O$z" "=K$a" }
    foreach ($c in 'C','D','I','J') { F $w "${c}10" "=${c}7-${c}8-${c}9"; F $w "${c}11" "=IF(${c}7=0,0,${c}10/${c}7)"; F $w "${c}22" "=SUM(${c}13:${c}21)"; F $w "${c}23" "=${c}10-${c}22"; F $w "${c}24" "=IF(${c}7=0,0,${c}23/${c}7)" }
    foreach ($k in 7,10,23) { F $w "E$k" "=C$k-D$k"; F $w "K$k" "=I$k-J$k" }; F $w 'E22' '=D22-C22'; F $w 'K22' '=J22-I22'
    foreach ($k in 7,8,9,10,13,14,15,16,17,18,19,20,21,22,23) { F $w "F$k" "=IF(D$k=0,0,E$k/ABS(D$k))"; F $w "L$k" "=IF(J$k=0,0,K$k/ABS(J$k))"
        foreach ($q in @('G','E','D'),@('M','K','J')) { F $w "$($q[0])$k" "=IF(ABS($($q[1])$k)<=VarAmt,`"`",IF(ABS($($q[1])$k)<=VarPct*ABS($($q[2])$k),`"`",IF($($q[1])$k<0,`"▼ Check`",`"▲ Better`")))" } }
    Fmt $w 'C7:E23' $money; Fmt $w 'I7:K23' $money; foreach ($a in 'F7:F23','L7:L23','C11:D11','I11:J11','C24:D24','I24:J24') { Fmt $w $a $pct }
    Rule $w 'B7:G24'; Rule $w 'I7:M24'; foreach ($k in 10,22,23) { Total $w "B${k}:G$k"; Total $w "I${k}:M$k" }; $w.Range('B7:M7,B12').Font.Bold = $true; $w.Range('B11:M11,B24:M24').Font.Italic = $true
    $w.Range('B8:B9,B13:B21').IndentLevel = 1; $w.Range('C5:F5,I5:L5').HorizontalAlignment = -4152
    foreach ($a in 'G7:G23','M7:M23') { $fc = $w.Range($a).FormatConditions.Add(2, 0, "=LEFT($($a.Substring(0,2)),1)=`"▼`""); $fc.Font.Color = $bad; $fc.Font.Bold = $true; $fc = $w.Range($a).FormatConditions.Add(2, 0, "=LEFT($($a.Substring(0,2)),1)=`"▲`""); $fc.Font.Color = $good }
    F $w 'B26' '="A line is flagged when it differs from budget by more than "&TEXT(VarPct,"0%")&" and more than "&TEXT(VarAmt,"$#,##0")&". Change both limits in Settings."'; $w.Range('B26').Font.Color = $grey
    $w.Columns.Item(15).Hidden = $true; $w.Range('G5:G23,M5:M23').IndentLevel = 1; Widths $w @(2,26,12,12,13,9,12,2,12,12,13,9,12)

    # ---- Trend
    $w = $S['Trend']; Title $w 'Monthly trend' '=BizName&"  |  Actuals to "&TEXT(ReportMonth,"mmmm yyyy")'
    Head $w 'B4' @('Line'); F $w 'C4' '=FYStart'; F $w 'D4:N4' '=EDATE(C4,1)'; F $w 'O4' 'Year to date'; $h = $w.Range('C4:O4'); $h.Font.Bold = $true; $h.Font.Color = $white; $h.Interior.Color = $navy; $h.HorizontalAlignment = -4152; Fmt $w 'C4:N4' 'mmm yy'
    $lines = 'Revenue','Cost of goods sold','Freight & delivery','Gross profit','Wages','Rent & utilities','Vehicles & travel','Marketing','Software & phones','Repairs & maintenance','Professional fees','Bank charges','Uncategorised','Total overheads','Net profit'
    $r = 5; foreach ($l in $lines) { F $w "B$r" $l; $r++ }
    F $w 'C5:N5' '=IF(C$4>ReportMonth,"",SUMIFS(tblSales[Amount],tblSales[Month],C$4))'
    foreach ($p in '6:7','9:17') { $a, $z = $p -split ':'; F $w "C${a}:N$z" "=IF(C`$4>ReportMonth,`"`",SUMIFS(tblExpenses[Amount],tblExpenses[Account],`$B$a,tblExpenses[Month],C`$4))" }
    F $w 'C8:N8' '=IF(C$4>ReportMonth,"",C5-C6-C7)'; F $w 'C18:N18' '=IF(C$4>ReportMonth,"",SUM(C9:C17))'; F $w 'C19:N19' '=IF(C$4>ReportMonth,"",C8-C18)'; F $w 'O5:O19' '=SUM(C5:N5)'
    F $w 'B21' 'Budget revenue'; F $w 'B22' 'Budget net profit'; F $w 'B23' 'Freight as % of revenue'; F $w 'B24' 'Bank balance at month end'
    F $w 'C21:N21' '=SUMIFS(tblBudget[Amount],tblBudget[Account],"Revenue",tblBudget[Month],C$4)'; F $w 'C22:N22' '=2*C21-SUMIFS(tblBudget[Amount],tblBudget[Month],C$4)'
    F $w 'C23:N23' '=IF(C$4>ReportMonth,"",IF(C5=0,0,C7/C5))'; F $w 'C24:N24' '=IF(C$4>ReportMonth,"",OpeningBank+SUMIFS(tblBank[Money In],tblBank[Date],"<="&EOMONTH(C$4,0))-SUMIFS(tblBank[Money Out],tblBank[Date],"<="&EOMONTH(C$4,0)))'
    Fmt $w 'C5:O24' $money; Fmt $w 'C23:N23' '0.0%'; Rule $w 'B5:O19'; Rule $w 'B21:N24'; foreach ($k in 8,18,19) { Total $w "B${k}:O$k" }; $w.Range('B5:O5').Font.Bold = $true; foreach ($cell in $w.Range('C8:N8').Cells) { foreach ($k in 4,5) { $cell.Errors.Item($k).Ignore = $true } }; Widths $w (@(2,26) + @(10) * 12 + @(12))

    # ---- Receivables
    $w = $S['Receivables']; Title $w 'Who owes us money' '=BizName&"  |  At "&TEXT(AsOf,"d mmmm yyyy")&"  |  Sorted by overdue amount"'
    Head $w 'B4' @('Customer','Total owed','Not yet due','1-30 days late','31-60','61-90','Over 90','Overdue','% overdue')
    F $w 'A5:A24' '=IFERROR(LARGE(tblCustomers[Sort Key],ROW()-4),0)'
    $n = 0; foreach ($c in 'Customer','Total Owed','Not Due','Late 1-30','Late 31-60','Late 61-90','Over 90') { $col = [string][char](66 + $n); F $w "${col}5:${col}24" "=IF(`$A5>0,INDEX(tblCustomers[$c],MATCH(`$A5,tblCustomers[Sort Key],0)),`"`")"; $n++ }
    F $w 'I5:I24' '=IF($A5>0,C5-D5,"")'; F $w 'J5:J24' '=IF($A5>0,I5/C5,"")'
    F $w 'B25' 'Total'; F $w 'C25:I25' '=SUM(C5:C24)'; F $w 'J25' '=IF(C25=0,0,I25/C25)'
    F $w 'B26' 'Share of total'; F $w 'C26:I26' '=IF($C25=0,0,C25/$C25)'
    F $w 'B28' 'Less: receipts not yet matched to an invoice'; F $w 'C28' '=-(SUMIFS(tblBank[Money In],tblBank[Date],"<="&AsOf)-SUMIFS(tblBank[Money In],tblBank[Check],"Matched"))'; F $w 'B29' 'Net amount to collect'; F $w 'C29' '=C25+C28'
    Fmt $w 'C5:I25' $money; Fmt $w 'C28:C29' $money; Fmt $w 'J5:J25' '0%'; Fmt $w 'C26:I26' '0%'; Rule $w 'B5:J24'; Total $w 'B25:J25'; Total $w 'B29:C29'; $w.Range('C4:J4').HorizontalAlignment = -4152
    F $w 'B30' 'The amounts above may already be partly paid: see the unmatched receipts on the Actions page.'; $w.Range('B30').Font.Color = $grey
    $db = $w.Range('I5:I24').FormatConditions.AddDatabar(); $db.BarColor.Color = C '9DC8F7'; $db.BarFillType = 0; $w.Columns.Item(1).Hidden = $true; Widths $w @(8,42,13,13,14,12,12,12,13,11)

    # ---- Actions
    $w = $S['Actions']; Title $w 'Actions for this month' '=BizName&"  |  At "&TEXT(AsOf,"d mmmm yyyy")&"  |  Largest first"'
    function Listing($row, $n, $title, $table, $key, $heads, $cols, $fmts) {
        Sect $w "B$row" $title; Head $w "B$($row+1)" $heads; $a = $row + 2; $z = $a + $n - 1
        F $w "A${a}:A$z" "=IFERROR(LARGE($table[$key],ROW()-$($a-1)),0)"
        for ($i = 0; $i -lt $cols.Count; $i++) { $c = [string][char](66 + $i); F $w "${c}${a}:${c}$z" "=IF(`$A$a>0,INDEX($table[$($cols[$i])],MATCH(`$A$a,$table[$key],0)),`"`")"; if ($fmts[$i]) { Fmt $w "${c}${a}:${c}$z" $fmts[$i]; $w.Range("${c}$($row+1)").HorizontalAlignment = -4152; $w.Range("${c}${a}:${c}$z").HorizontalAlignment = -4152 } }
        Rule $w "B${a}:F$z" }
    Listing 4 10 '="1. Chase: "&COUNTIFS(tblSales[List Key],">0")&" overdue invoices, "&TEXT(SUMIFS(tblSales[Outstanding],tblSales[List Key],">0"),"$#,##0")&" (top 10 shown)"' 'tblSales' 'List Key' @('Invoice','Customer','Due date','Days late','Amount owed') @('Invoice No','Customer','Due Date','Days Overdue','Outstanding') @($null,$null,$day,'0',$m2)
    Listing 17 4 '="2. Reclaim: "&COUNTIFS(tblExpenses[List Key],">0")&" supplier bills paid more than once or overpaid, "&TEXT(SUM(tblExpenses[Overpaid]),"$#,##0")' 'tblExpenses' 'List Key' @('Bill','Supplier','Bill amount','Paid','Overpaid') @('Bill No','Supplier','Amount','Paid','Overpaid') @($null,$null,$m2,$m2,$m2)
    Listing 24 7 '="3. Match: "&COUNTIFS(tblBank[In Key],">0")&" customer receipts we cannot match to one invoice, "&TEXT(SUMIFS(tblBank[Money In],tblBank[In Key],">0"),"$#,##0")' 'tblBank' 'In Key' @('Why','Bank description','Date','Reference','Amount') @('Check','Description','Date','Reference','Money In') @($null,$null,$day,$null,$m2)
    Listing 34 5 '="4. Find the bill: "&COUNTIFS(tblBank[Out Key],">0")&" payments with no bill, "&TEXT(SUMIFS(tblBank[Money Out],tblBank[Out Key],">0"),"$#,##0")' 'tblBank' 'Out Key' @('Why','Bank description','Date','Reference','Amount') @('Check','Description','Date','Reference','Money Out') @($null,$null,$day,$null,$m2)
    Listing 42 4 '="5. Refund or credit: "&COUNTIFS(tblSales[Overpaid Key],">0")&" invoices overpaid by customers, "&TEXT(-SUMIFS(tblSales[Outstanding],tblSales[Overpaid Key],">0"),"$#,##0")' 'tblSales' 'Overpaid Key' @('Invoice','Customer','Due date','Received','Balance') @('Invoice No','Customer','Due Date','Received','Outstanding') @($null,$null,$day,$m2,$m2)
    $w.Columns.Item(1).Hidden = $true; $w.Range('E25:E31,E35:E40').IndentLevel = 1; Widths $w @(8,24,46,14,20,14)

    # ---- Checks
    $w = $S['Checks']; Title $w 'Can we trust these numbers?' 'Each check works out the same figure in two ways and compares them.'
    Head $w 'B4' @('Check','Figure A','Figure B','Difference','Result')
    $live = 'tblSales[Outstanding],">0"'
    $ck = @(@('Bank: opening balance plus movements = last statement balance','=OpeningBank+SUMIFS(tblBank[Money In],tblBank[Date],"<="&AsOf)-SUMIFS(tblBank[Money Out],tblBank[Date],"<="&AsOf)','=IFERROR(LOOKUP(2,1/(tblBank[Date]<=AsOf),tblBank[Balance]),0)'),
        @('Sales: rows read = rows loaded + rows left out','=SUMIFS(tblImport[Rows Read],tblImport[Source],"Sales")','=ROWS(tblSales[Invoice No])+SUMIFS(tblImport[Repeats Left Out],tblImport[Source],"Sales")+SUMIFS(tblImport[Other Left Out],tblImport[Source],"Sales")'),
        @('Expenses: rows read = rows loaded + rows left out','=SUMIFS(tblImport[Rows Read],tblImport[Source],"Expenses")','=ROWS(tblExpenses[Bill No])+SUMIFS(tblImport[Repeats Left Out],tblImport[Source],"Expenses")+SUMIFS(tblImport[Other Left Out],tblImport[Source],"Expenses")'),
        @('Bank: rows read = rows loaded + rows left out','=SUMIFS(tblImport[Rows Read],tblImport[Source],"Bank")','=ROWS(tblBank[Date])+SUMIFS(tblImport[Repeats Left Out],tblImport[Source],"Bank")+SUMIFS(tblImport[Other Left Out],tblImport[Source],"Bank")'),
        @('Net profit: P&L year to date = sum of the monthly trend',"='P&L'!I23",'=Trend!O19'),
        @('Costs: every loaded cost appears in the P&L','=SUMIFS(tblExpenses[Amount],tblExpenses[Month],">="&FYStart,tblExpenses[Month],"<="&ReportMonth)',"='P&L'!I8+'P&L'!I9+'P&L'!I22"),
        @('Receivables: customer list total = invoice list total','=Receivables!C25',"=SUMIFS(tblSales[Outstanding],$live)"),
        @('Receivables: invoiced less matched receipts = balance owed','=SUMIFS(tblSales[Amount],tblSales[Invoice Date],"<="&AsOf)-SUMIFS(tblBank[Money In],tblBank[Check],"Matched")','=SUM(tblSales[Outstanding])'))
    $r = 5; foreach ($i in $ck) { F $w "B$r" $i[0]; F $w "C$r" $i[1]; F $w "D$r" $i[2]; F $w "E$r" "=ROUND(C$r-D$r,2)"; F $w "F$r" "=IF(E$r=0,`"✔ OK`",`"✖ Check`")"; $r++ }
    F $w 'B13' 'Report month has sales, expenses and bank data'; F $w 'C13' '=(COUNTIFS(tblSales[Month],ReportMonth)>0)+(COUNTIFS(tblExpenses[Month],ReportMonth)>0)+(COUNTIFS(tblBank[Date],">="&ReportMonth,tblBank[Date],"<="&AsOf)>0)'; F $w 'D13' '3'; F $w 'E13' '=C13-D13'; F $w 'F13' '=IF(E13=0,"✔ OK","✖ Check")'
    F $w 'B15' 'Overall'; F $w 'F15' '=IF(COUNTIF(F5:F13,"✔ OK")=ROWS(F5:F13),"✔ All "&ROWS(F5:F13)&" checks passed","✖ "&(ROWS(F5:F13)-COUNTIF(F5:F13,"✔ OK"))&" checks need attention")'; Total $w 'B15:F15'; [void]$wb.Names.Add('ChecksResult', '=Checks!$F$15')
    F $w 'B17' '="Rows left out or needing a decision are listed on the Data_Issues sheet: "&COUNTA(tblIssues[Issue])&" now."'; F $w 'B18' '="Repeated export rows removed: "&SUM(tblImport[Repeats Left Out])&" of "&SUM(tblImport[Rows Read])&" rows read from "&SUM(tblImport[Files Read])&" files."'
    Fmt $w 'C5:E12' '#,##0.00;-#,##0.00;0.00'; foreach ($k in 6,7,8) { Fmt $w "C${k}:E$k" '#,##0' }; Rule $w 'B5:F13'; $w.Range('C4:E4').HorizontalAlignment = -4152
    foreach ($q in @('✖',$bad),@('✔',$good)) { $fc = $w.Range('F5:F15').FormatConditions.Add(2, 0, "=LEFT(F5,1)=`"$($q[0])`""); $fc.Font.Color = $q[1]; $fc.Font.Bold = $true }; $w.Range('F4:F15').IndentLevel = 1; Widths $w @(2,60,16,16,13,30)

    # ---- Summary
    $w = $S['Summary']; Title $w '=BizName&": monthly management report"' '=TEXT(ReportMonth,"mmmm yyyy")&"  |  Dollars, excluding sales tax  |  Data checks: "&ChecksResult'
    Widths $w (@(2) + @(12.5) * 10 + @(2))
    $tiles = @(@('B','C','Revenue',"='P&L'!C7",'$#,##0',"=TEXT(ABS('P&L'!F7),`"0.0%`")&IF('P&L'!E7>=0,`" above`",`" below`")&`" budget`""), @('D','E','Gross margin',"='P&L'!C11",'0.0%',"=`"Budget `"&TEXT('P&L'!D11,`"0.0%`")"),
        @('F','G','Net profit',"='P&L'!C23",'$#,##0;-$#,##0',"=`"Budget `"&TEXT('P&L'!D23,`"`$#,##0`")"), @('H','I','Bank balance','=INDEX(Trend!C24:N24,MATCH(ReportMonth,Trend!C4:N4,0))','$#,##0;-$#,##0','="At "&TEXT(AsOf,"d mmm yyyy")'),
        @('J','K','Overdue from customers','=Receivables!I25','$#,##0','=TEXT(Receivables!J25,"0%")&" of all money owed"'))
    foreach ($t in $tiles) { foreach ($k in 4,5,6) { $w.Range("$($t[0])${k}:$($t[1])$k").HorizontalAlignment = 7 }; F $w "$($t[0])4" $t[2]; F $w "$($t[0])5" $t[3]; Fmt $w "$($t[0])5" $t[4]; F $w "$($t[0])6" $t[5]
        $g = $w.Range("$($t[0])4:$($t[1])6"); $g.Interior.Color = $pale; foreach ($e in 7,8,9,10) { $g.Borders.Item($e).LineStyle = 1; $g.Borders.Item($e).Color = $line }; $w.Range("$($t[0])4,$($t[0])6").Font.Color = $grey; $w.Range("$($t[0])5").Font.Size = 18; $w.Range("$($t[0])5").Font.Bold = $true; $w.Range("$($t[0])5").Font.Color = $navy }
    $w.Rows.Item(4).RowHeight = 20; $w.Rows.Item(5).RowHeight = 30; $w.Rows.Item(6).RowHeight = 20
    Sect $w 'B8' 'What needs attention'
    $msg = @("=`"1.  Net profit was `"&TEXT('P&L'!C23,`"`$#,##0`")&`" against a budget of `"&TEXT('P&L'!D23,`"`$#,##0`")&`". Year to date it is `"&TEXT(ABS('P&L'!K23),`"`$#,##0`")&IF('P&L'!K23>=0,`" ahead of`",`" behind`")&`" budget.`"",
        "=IF(MIN('P&L'!O8:O21)<0,`"2.  Biggest overspend this year: `"&INDEX('P&L'!B8:B21,MATCH(MIN('P&L'!O8:O21),'P&L'!O8:O21,0))&`", `"&TEXT(-MIN('P&L'!O8:O21),`"`$#,##0`")&`" over budget (`"&TEXT(-INDEX('P&L'!L8:L21,MATCH(MIN('P&L'!O8:O21),'P&L'!O8:O21,0)),`"0%`")&`").`",`"2.  No cost line is over budget this year.`")",
        '=IF(Receivables!I25>0,"3.  "&Receivables!B5&" owes "&TEXT(Receivables!I5,"$#,##0")&" of the "&TEXT(Receivables!I25,"$#,##0")&" overdue ("&TEXT(Receivables!I5/Receivables!I25,"0%")&"). Chase this first.","3.  Nothing is overdue.")',
        '="4.  Supplier bills overpaid: "&COUNTIFS(tblExpenses[List Key],">0")&", worth "&TEXT(SUM(tblExpenses[Overpaid]),"$#,##0")&". Ask for refunds or credits."',
        '="5.  Customer receipts not matched to one invoice: "&COUNTIFS(tblBank[In Key],">0")&", worth "&TEXT(-Receivables!C28,"$#,##0")&". Some overdue invoices may already be paid."')
    $r = 9; foreach ($m in $msg) { F $w "B$r" $m; $w.Rows.Item($r).RowHeight = 17; $r++ }
    function Chart($cell, $wd, $ht, $title) { $p = $w.Range($cell); $c = $w.ChartObjects().Add($p.Left, $p.Top, $wd, $ht).Chart; while ($c.SeriesCollection().Count -gt 0) { [void]$c.SeriesCollection(1).Delete() }; $script:ttl = $title; return $c }
    function Finish($c, $legend) { $c.HasTitle = $true; $c.ChartTitle.Text = $script:ttl; $c.ChartTitle.Font.Size = 11; $c.ChartTitle.Font.Bold = $true; $c.ChartTitle.Font.Color = $ink; $c.HasLegend = $legend; if ($legend) { $c.Legend.Position = -4160; $c.Legend.Font.Color = $grey }
        $v = $c.Axes(2); $v.MajorGridlines.Format.Line.ForeColor.RGB = C 'E7E7E7'; $v.Format.Line.Visible = 0; $v.TickLabels.Font.Color = $grey; $h = $c.Axes(1); $h.TickLabels.Font.Color = $grey; $h.TickLabelPosition = -4134; $h.Format.Line.ForeColor.RGB = C 'C2C2C2'; $c.ChartArea.Format.Line.ForeColor.RGB = $line; $c.ChartGroups(1).GapWidth = 70 }
    $wide = $w.Range('B1:F1').Width - 6
    foreach ($q in @('B15','Revenue against budget ($000)',5,21),@('G15','Net profit against budget ($000)',19,22)) {
        $c = Chart $q[0] $wide 205 $q[1]; $a = $c.SeriesCollection().NewSeries(); $a.ChartType = 51; $a.Name = 'Actual'; $a.Values = $S['Trend'].Range("C$($q[2]):N$($q[2])"); $a.XValues = $S['Trend'].Range('C4:N4'); $a.Format.Fill.ForeColor.RGB = $blue
        $b = $c.SeriesCollection().NewSeries(); $b.ChartType = 4; $b.Name = 'Budget'; $b.Values = $S['Trend'].Range("C$($q[3]):N$($q[3])"); $b.XValues = $S['Trend'].Range('C4:N4'); $b.Format.Line.ForeColor.RGB = $grey; $b.Format.Line.Weight = 2
        Finish $c $true; $c.Axes(1).CategoryType = 2; $c.Axes(1).TickLabels.NumberFormat = 'mmm'; $c.Axes(2).TickLabels.NumberFormat = '#,##0,' }
    foreach ($q in @('B32','Money owed by age ($000)','D4:H4','D25:H25'),@('G32','Freight as a share of revenue','C4:N4','C23:N23')) {
        $src = if ($q[0] -eq 'B32') { $S['Receivables'] } else { $S['Trend'] }; $c = Chart $q[0] $wide 190 $q[1]; $a = $c.SeriesCollection().NewSeries(); $a.ChartType = 51; $a.Name = $q[1]; $a.Values = $src.Range($q[3]); $a.XValues = $src.Range($q[2]); $a.Format.Fill.ForeColor.RGB = $blue; Finish $c $false
        if ($q[0] -eq 'B32') { $c.Axes(2).TickLabels.NumberFormat = '#,##0,'; $a.HasDataLabels = $true; $a.DataLabels().NumberFormat = '#,##0,'; $a.DataLabels().Font.Color = $ink } else { $c.Axes(1).CategoryType = 2; $c.Axes(1).TickLabels.NumberFormat = 'mmm'; $c.Axes(2).TickLabels.NumberFormat = '0%'; $c.Axes(2).MinimumScale = 0 } }

    # ---- Start
    $w = $S['Start']; Title $w 'Monthly management reporting pack' 'Portfolio sample. Brightleaf Supplies and all of its data are fictional.'
    $txt = @('#Each month','1.  Save the new sales, expenses and bank CSV files into the matching sub-folders of your source folder.','2.  Open this workbook. If Excel shows a yellow bar, choose Enable Content.','3.  In Settings, pick the report month.','4.  Choose Data > Refresh All.','5.  Read Checks first, then Summary, then work through Actions.','',
        '#First time only','Put the source_data folder on your computer and type its location in Settings > Source folder. If Excel asks about privacy levels, set the folder and the workbook to Organizational.','','#What each sheet is for','Summary: one page for the owner, with the five points that matter.','P&L: this month and year to date against budget.','Trend: every line, month by month.','Receivables: who owes money and how late it is.','Actions: invoices to chase, bills paid twice, payments to match.','Checks: nine controls that show whether the figures can be relied on.','Data_Issues: rows that need a decision from you.','Data_ sheets: the cleaned data. Do not type in them; a refresh replaces their contents.','',
        '#Rules used','Dates such as 05/11/2026 are read day first.','If an invoice number appears twice, the first one is kept. A different amount is reported on Data_Issues.','Costs with no usable category stay in the P&L as Uncategorised, so profit is never overstated.','A bank line is matched only when it contains one invoice or bill number. Nothing is guessed from the amount.','Sales and costs count in the month of the invoice or bill, not when cash moves.','Balances owed from before the first month are not included.')
    $r = 4; foreach ($t in $txt) { if ($t.StartsWith('#')) { Sect $w "B$r" $t.Substring(1) } elseif ($t) { F $w "B$r" $t }; $r++ }; Widths $w @(2,120)

    # ---- finish
    $setup = 'Summary','P&L','Trend','Receivables','Actions','Checks'
    foreach ($n in $names) { $w = $S[$n]; $w.Activate(); $x.ActiveWindow.DisplayGridlines = $false; $x.ActiveWindow.Zoom = 100
        if ($n -like 'Data_*') { $x.ActiveWindow.SplitRow = 1; $x.ActiveWindow.FreezePanes = $true; $w.Tab.Color = C 'C2C2C2' } elseif ($n -in 'Settings','Start') { $w.Tab.Color = C 'F2A600' } else { $w.Tab.Color = $navy }
        if ($n -in $setup) { $p = $w.PageSetup; $p.Orientation = $(if ($n -eq 'Actions') { 1 } else { 2 }); $p.Zoom = $false; $p.FitToPagesWide = 1; $p.FitToPagesTall = 1; $p.CenterHorizontally = $true; $p.CenterFooter = 'Fictional data. Page &P' }
        [void]$w.Range('A1').Select() }
    F $S['Settings'] 'C7' $ShownFolder
    $S['Summary'].Activate(); $x.CalculateFull()
    foreach ($p in 'Author','Last Author','Company','Manager') { try { [void][System.__ComObject].InvokeMember('Value', 'SetProperty', $null, [System.__ComObject].InvokeMember('Item', 'GetProperty', $null, $wb.BuiltinDocumentProperties, @($p)), @('')) } catch {} }
    $wb.RemovePersonalInformation = $true
    $wb.SaveAs($Out, 51); "Saved $Out"; "Checks: $($S['Checks'].Range('F15').Text)"
} catch { "BUILD FAILED line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; $script:failed = $true }
finally { try { $wb.Close($false) } catch {}; $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x); [GC]::Collect() }
if ($failed) { exit 1 }
