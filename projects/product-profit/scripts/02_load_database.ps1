# Loads the CSV exports and builds the database. Re-run it whenever new files arrive.
# Usage: .\02_load_database.ps1 -Source <folder with the CSV files> [-Server localhost\SQLEXPRESS]
param([Parameter(Mandatory)][string]$Source, [string]$Server = 'localhost\SQLEXPRESS')
$ErrorActionPreference = 'Stop'; $sql = Join-Path (Split-Path $PSScriptRoot) 'sql'
function Invoke-SqlFile($name) { sqlcmd -S $Server -E -C -b -I -W -i (Join-Path $sql $name); if ($LASTEXITCODE) { throw "$name failed" } }
Add-Type -AssemblyName Microsoft.VisualBasic
Invoke-SqlFile '01_create_database.sql'
$map = [ordered]@{ 'order_lines_*.csv' = 'OrderLines'; 'order_charges*.csv' = 'OrderCharges'; 'refunds*.csv' = 'Refunds'; 'ad_spend*.csv' = 'AdSpend'; 'products*.csv' = 'Products'; 'product_costs*.csv' = 'ProductCosts' }
$copy = New-Object Data.SqlClient.SqlBulkCopy "Server=$Server;Database=ProductProfitDemo;Integrated Security=true;TrustServerCertificate=true"
try {
    foreach ($m in $map.GetEnumerator()) {
        $files = @(Get-ChildItem $Source -Filter $m.Key | Sort-Object Name); if (-not $files) { throw "No file matches $($m.Key) in $Source" }
        foreach ($f in $files) {
            $p = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser $f.FullName; $p.SetDelimiters(','); $p.TrimWhiteSpace = $false
            $head = $p.ReadFields(); $t = New-Object Data.DataTable; [void]$t.Columns.Add('SourceFile'); foreach ($h in $head) { [void]$t.Columns.Add(($h -replace ' ', '')) }
            while (-not $p.EndOfData) { [void]$t.Rows.Add([object[]](@($f.Name) + $p.ReadFields())) }; $p.Close()
            $copy.ColumnMappings.Clear(); foreach ($c in $t.Columns) { [void]$copy.ColumnMappings.Add($c.ColumnName, $c.ColumnName) }
            $copy.DestinationTableName = "stg.$($m.Value)"; $copy.WriteToServer($t); "{0,-24} {1,6} rows" -f $f.Name, $t.Rows.Count
        }
    }
} finally { $copy.Close() }
Invoke-SqlFile '02_clean_and_build.sql'; Invoke-SqlFile '03_report_views.sql'; Invoke-SqlFile '04_checks.sql'
