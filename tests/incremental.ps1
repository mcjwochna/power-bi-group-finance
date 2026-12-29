# Simulates incremental refresh of the order lines in Power BI Desktop: a full load, then the first load by the refresh
# policy as of October 2026, then the refresh of November. Compares the totals of every month with the full load.
# It loads the data and creates partitions in the open model. Use a copy of the project, open it, do not select Refresh,
# and close Power BI Desktop without saving.
# Usage: incremental.ps1 -Port <port> [-Runs 3]
param([int]$Port, [int]$Runs = 3)
$ErrorActionPreference = 'Stop'
$bin = 'C:\Program Files\DAX Studio\bin'
foreach ($name in 'Core', 'Tabular.Json', 'Tabular', 'AdomdClient') { [Reflection.Assembly]::LoadFrom("$bin\Microsoft.AnalysisServices.$name.dll") | Out-Null }
$server = New-Object Microsoft.AnalysisServices.Tabular.Server
$server.Connect("localhost:$Port")
$model = $server.Databases[0].Model
$sales = $model.Tables['Sales']
if ($sales.Partitions.Count -gt 1) { throw 'The model already has partitions. Open a fresh copy of the project.' }

function Measure-Seconds([scriptblock]$action) {
    $watch = [Diagnostics.Stopwatch]::StartNew(); & $action | Out-Null; [math]::Round($watch.Elapsed.TotalSeconds, 1)
}
function Get-Median($values) { ($values | Sort-Object)[[math]::Floor($values.Count / 2)] }
function Read-Dax($text) {
    $connection = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection "Data Source=localhost:$Port"
    $connection.Open(); $command = $connection.CreateCommand(); $command.CommandText = $text
    $reader = $command.ExecuteReader()
    while ($reader.Read()) { (0..($reader.FieldCount - 1) | ForEach-Object { [Convert]::ToString($reader.GetValue($_), [cultureinfo]::InvariantCulture) }) -join '|' }
    $connection.Close()
}
# Rows and rounded amounts of every month and company, straight from the order lines.
$totals = @"
EVALUATE
SUMMARIZECOLUMNS(
    'Calendar'[Month], Sales[Company Code], "Rows", COUNTROWS( Sales ),
    "Gross", ROUND( SUM( Sales[Gross Amount] ), 2 ), "Discount", ROUND( SUM( Sales[Discount Amount] ), 2 ),
    "Return", ROUND( SUM( Sales[Return Amount] ), 2 ), "Cost", ROUND( SUM( Sales[Product Cost] ), 2 )
)
ORDER BY 'Calendar'[Month], Sales[Company Code]
"@
$rowCount = 'EVALUATE ROW( "Rows", COUNTROWS( Sales ) )'

# 1. Full load: one partition, every file. With the policy, a full refresh of the table would be incremental too
$fullLoad = [Microsoft.AnalysisServices.Tabular.RefreshType]::Full
$withoutPolicy = [Microsoft.AnalysisServices.Tabular.RefreshPolicyBehavior]::Ignore
$model.RequestRefresh($fullLoad, $withoutPolicy); $model.SaveChanges() | Out-Null
$full = foreach ($run in 1..$Runs) { Measure-Seconds { $sales.RequestRefresh($fullLoad, $withoutPolicy); $model.SaveChanges() } }
$expected = Read-Dax $totals
"Full load:            {0} s (runs: {1}), {2} rows" -f (Get-Median $full), ($full -join ', '), (Read-Dax $rowCount)

# 2. First load by the policy, before the November file arrives
$first = Measure-Seconds { $sales.ApplyRefreshPolicy([datetime]'2026-10-31', $true); $model.SaveChanges() }
"First load by policy: {0} s, {1} partitions, {2} rows" -f $first, $sales.Partitions.Count, (Read-Dax $rowCount)

# 3. November arrives: only November and the three months before it are loaded again
$before = @{}; $sales.Partitions | ForEach-Object { $before[$_.Name] = $_.RefreshedTime }
$incremental = foreach ($run in 1..$Runs) { Measure-Seconds { $sales.ApplyRefreshPolicy([datetime]'2026-11-30', $true); $model.SaveChanges() } }
$loaded = $sales.Partitions | Where-Object { $before[$_.Name] -ne $_.RefreshedTime }
"Incremental refresh:  {0} s (runs: {1}), {2} rows" -f (Get-Median $incremental), ($incremental -join ', '), (Read-Dax $rowCount)
$from = ($loaded | ForEach-Object { $_.Source.Start } | Measure-Object -Minimum).Minimum
$rowsLoaded = Read-Dax "EVALUATE ROW( ""Rows"", COUNTROWS( FILTER( Sales, Sales[Order Date] >= DATE( $($from.Year), $($from.Month), $($from.Day) ) ) ) )"
"Partitions:           {0}, loaded again: {1} (from {2:yyyy-MM}), {3} rows" -f $sales.Partitions.Count, @($loaded).Count, $from, $rowsLoaded

$actual = Read-Dax $totals
$differences = @(Compare-Object $expected $actual).Count
"Compared with the full load: {0} rows of totals by month and company, {1} differences" -f @($expected).Count, $differences
$server.Disconnect()
