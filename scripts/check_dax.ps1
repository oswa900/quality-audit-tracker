# Compares the DAX measures with the values calculated by Python.
#
# Before running it:
#   1. Run "python -m audit_tracker report" with the same cutoff date.
#   2. Open powerbi\QualityAudit.pbip in Power BI Desktop and refresh the data.
#
# It only runs DAX queries in the open model. It does not change the report.
# Exit codes: 0 = all values match, 1 = there is a difference or an error.
param(
    [string]$PowerBIBin = 'C:\Program Files\Microsoft Power BI Desktop\bin',
    [int]$Port = 0
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$expectedPath = Join-Path $root 'data\output\expected_kpis.json'

# Python name -> DAX measure
$measures = [ordered]@{
    total_findings        = 'Total Findings'
    pending               = 'Pending Findings'
    closed                = 'Closed Findings'
    overdue               = 'Overdue Findings'
    due_soon              = 'Due Soon Findings'
    overdue_rate          = 'Overdue Rate'
    due_findings          = 'Due Findings'
    on_time_rate          = 'On-Time Rate'
    median_days_to_close  = 'Median Days to Close'
    average_days_to_close = 'Average Days to Close'
    returned              = 'Returned Findings'
    weekly_backlog        = 'Weekly Backlog'
}
# Python filter -> dimension column
$filterColumns = @{
    area_code     = 'DimArea[area_code]'
    category_code = 'DimCategory[category_code]'
    owner_code    = 'DimOwner[owner_code]'
    priority      = 'DimPriority[priority]'
}

function Find-ModelPort {
    # While a file is open, Power BI runs a local Analysis Services process.
    # Find the port where that process is listening.
    $processes = @(Get-Process msmdsrv -ErrorAction SilentlyContinue)
    $ports = @($processes | ForEach-Object {
        Get-NetTCPConnection -OwningProcess $_.Id -State Listen -ErrorAction SilentlyContinue
    } | Select-Object -ExpandProperty LocalPort -Unique)
    if ($ports.Count -eq 0) { throw 'Open QualityAudit.pbip in Power BI Desktop first.' }
    if ($ports.Count -gt 1) {
        throw "More than one model is open (ports: $($ports -join ', ')). Close the others or use -Port."
    }
    return $ports[0]
}

function Invoke-Dax($connection, [string]$query) {
    $command = $connection.CreateCommand()
    $command.CommandText = $query
    $reader = $command.ExecuteReader()
    try {
        $row = [ordered]@{}
        if ($reader.Read()) {
            for ($i = 0; $i -lt $reader.FieldCount; $i++) {
                $value = if ($reader.IsDBNull($i)) { $null } else { $reader.GetValue($i) }
                $row[$reader.GetName($i).Trim('[', ']')] = $value
            }
        }
        return $row
    }
    finally { $reader.Close() }
}

$connection = $null
try {
    if (-not (Test-Path -LiteralPath $expectedPath)) {
        throw 'Run "python -m audit_tracker report" first.'
    }
    $expected = Get-Content -LiteralPath $expectedPath -Raw -Encoding UTF8 | ConvertFrom-Json
    [void][Reflection.Assembly]::LoadFrom(
        (Join-Path $PowerBIBin 'Microsoft.PowerBI.AdomdClient.dll'))
    if ($Port -eq 0) { $Port = Find-ModelPort }

    $connection = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection(
        "Data Source=localhost:$Port")
    $connection.Open()

    # First, make sure that both sides use the same cutoff date.
    $info = Invoke-Dax $connection 'EVALUATE ROW("as_of", FORMAT(MAX(KPIs[as_of]), "yyyy-mm-dd"))'
    if ($info['as_of'] -ne $expected.as_of) {
        throw "The cutoff dates are different. Power BI: '$($info['as_of'])'. " +
            "Python: '$($expected.as_of)'. Refresh the data in Power BI."
    }

    $checks = 0
    $differences = 0
    foreach ($case in $expected.cases) {
        $filters = @($case.filters.PSObject.Properties | ForEach-Object {
            # In DAX, two double quotes inside a text value mean one quote.
            $value = ([string]$_.Value).Replace('"', '""')
            "TREATAS({`"$value`"}, $($filterColumns[$_.Name]))"
        })
        $columns = @($measures.GetEnumerator() | ForEach-Object {
            "`"$($_.Key)`", [$($_.Value)]"
        })
        $row = 'ROW(' + ($columns -join ', ') + ')'
        if ($filters.Count) { $row = "CALCULATETABLE($row, $($filters -join ', '))" }
        $actual = Invoke-Dax $connection "EVALUATE $row"

        $label = @($case.filters.PSObject.Properties | ForEach-Object {
            "$($_.Name)=$($_.Value)"
        }) -join ', '
        if (-not $label) { $label = 'no filters' }
        $caseDifferences = 0
        foreach ($name in $measures.Keys) {
            $checks++
            $want = $case.expected.$name
            $got = $actual[$name]
            # Blank must match blank. A blank value is not the same as zero.
            $same = if ($null -eq $want -or $null -eq $got) {
                ($null -eq $want) -and ($null -eq $got)
            }
            else { [Math]::Abs([double]$want - [double]$got) -lt 0.000001 }
            if (-not $same) {
                $caseDifferences++
                $wantText = if ($null -eq $want) { 'blank' } else { $want }
                $gotText = if ($null -eq $got) { 'blank' } else { $got }
                Write-Output "DIFFERENT [$label] $($measures[$name]): Python=$wantText DAX=$gotText"
            }
        }
        if ($caseDifferences -eq 0) { Write-Output "OK [$label]" }
        $differences += $caseDifferences
    }
    Write-Output "Checked $checks values on $($expected.as_of). Differences: $differences"
    if ($differences -gt 0) { exit 1 }
    exit 0
}
catch {
    Write-Output "Error: $($_.Exception.Message)"
    exit 1
}
finally {
    if ($null -ne $connection) { $connection.Dispose() }
}
