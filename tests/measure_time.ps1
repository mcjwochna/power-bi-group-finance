# Times the income statement matrix with an empty cache: first version against the current measure.
# Open the report in Power BI Desktop first. Usage: measure_time.ps1 -Port <port> [-Runs 3] [-Measures 'First | Actual','Actual']
param([int]$Port, [int]$Runs = 3, [string[]]$Measures = @('Actual', 'First | Actual'))
$ErrorActionPreference = 'Stop'
$dll = Get-ChildItem 'C:\Program Files\DAX Studio\bin' -Filter 'Microsoft.AnalysisServices.AdomdClient.dll' -Recurse | Select-Object -First 1
[Reflection.Assembly]::LoadFrom($dll.FullName) | Out-Null
$connection = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection "Data Source=localhost:$Port"
$connection.Open()
$database = $connection.GetSchemaDataSet('DBSCHEMA_CATALOGS', $null).Tables[0].Rows[0].CATALOG_NAME

function Invoke-Dax($text) {
    $command = $connection.CreateCommand(); $command.CommandText = $text; $command.CommandTimeout = 600
    $reader = $command.ExecuteReader(); $rows = 0; $last = $null
    while ($reader.Read()) { $rows++; $last = $reader.GetValue(0) }
    $reader.Close(); [pscustomobject]@{ Rows = $rows; Last = $last }
}
function Clear-Cache {
    $command = $connection.CreateCommand()
    $command.CommandText = "<ClearCache xmlns=`"http://schemas.microsoft.com/analysisservices/2003/engine`"><Object><DatabaseID>$database</DatabaseID></Object></ClearCache>"
    $command.ExecuteNonQuery() | Out-Null
}
foreach ($measure in $Measures) {
    # The query of the matrix on the page Income statement: sections, lines and months of 2026 in EUR, with totals.
    $query = @"
EVALUATE
SUMMARIZECOLUMNS(
    ROLLUPADDISSUBTOTAL( 'Income Statement'[Section Order], "All sections", 'Income Statement'[Line Order], "All lines" ),
    ROLLUPADDISSUBTOTAL( 'Calendar'[Month Number], "All months" ),
    TREATAS( { 2026 }, 'Calendar'[Year] ),
    TREATAS( { "EUR" }, 'Reporting Currency'[Currency] ),
    "Value", [$measure]
)
"@
    $times = foreach ($run in 1..$Runs) {
        Clear-Cache; Invoke-Dax 'EVALUATE ROW( "x", 1 )' | Out-Null
        $watch = [Diagnostics.Stopwatch]::StartNew(); $result = Invoke-Dax $query; $watch.Stop()
        [math]::Round($watch.Elapsed.TotalSeconds, 2)
    }
    $median = ($times | Sort-Object)[[math]::Floor($Runs / 2)]
    "{0,-16} median {1,6} s   runs: {2}   rows: {3}" -f $measure, $median, ($times -join ', '), $result.Rows
}
$connection.Close()
