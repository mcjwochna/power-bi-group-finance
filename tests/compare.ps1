# Compares every value of the statement for one reporting currency: first version against the current measure,
# all years, companies, lines and months. Prints only the result. Also saves the EUR totals for check_totals.py.
# Usage: compare.ps1 -Port <port> -Currency EUR
param([int]$Port, [string]$Currency = 'EUR')
$ErrorActionPreference = 'Stop'
[Reflection.Assembly]::LoadFrom((Get-ChildItem 'C:\Program Files\DAX Studio\bin' -Filter 'Microsoft.AnalysisServices.AdomdClient.dll' -Recurse | Select-Object -First 1).FullName) | Out-Null
$connection = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection "Data Source=localhost:$Port"
$connection.Open()
function Read-Dax($text) {
    $command = $connection.CreateCommand(); $command.CommandText = $text; $command.CommandTimeout = 600
    $reader = $command.ExecuteReader()
    while ($reader.Read()) { , @(0..($reader.FieldCount - 1) | ForEach-Object { $reader.GetValue($_) }) }
    $reader.Close()
}
$result = Read-Dax @"
EVALUATE
VAR _cells =
    SUMMARIZECOLUMNS(
        'Calendar'[Month], Company[Company], 'Income Statement'[Section], 'Income Statement'[Line],
        TREATAS( { "$Currency" }, 'Reporting Currency'[Currency] ),
        "@new", [Actual], "@old", [First | Actual]
    )
RETURN
    ROW(
        "Cells", COUNTROWS( _cells ),
        "Differences", COUNTROWS( FILTER( _cells, ABS( [@new] - [@old] ) > 0.005 || ISBLANK( [@new] ) <> ISBLANK( [@old] ) ) ) + 0,
        "Largest", MAXX( _cells, ABS( [@new] - [@old] ) )
    )
"@
"{0}: {1} cells, {2} differences, largest {3:E1}" -f $Currency, $result[0], $result[1], $result[2]
if ($Currency -eq 'EUR') {
    $rows = Read-Dax @"
EVALUATE
SUMMARIZECOLUMNS( 'Calendar'[Month], Company[Company Code], 'Income Statement'[Line],
    TREATAS( { "EUR" }, 'Reporting Currency'[Currency] ), TREATAS( { "Detail" }, 'Income Statement'[Kind] ), "EUR", [Actual] )
"@
    $rows | ForEach-Object { '{0:yyyy-MM},{1},{2},{3}' -f $_[0], $_[1], $_[2], ([double]$_[3]).ToString('F4', [cultureinfo]::InvariantCulture) } |
        Set-Content (Join-Path $PSScriptRoot 'model_totals.csv') -Encoding ascii
}
$connection.Close()
