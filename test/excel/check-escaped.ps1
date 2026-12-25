param(
    [Parameter(Mandatory = $true)][string]$Manifest
)

$ErrorActionPreference = 'Stop'
$logPattern = Join-Path $env:TEMP 'error*.xml'
$Manifest = (Resolve-Path $Manifest).Path
$folder = Split-Path $Manifest
$fixtures = Get-Content -Raw -Encoding UTF8 $Manifest | ConvertFrom-Json
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$missing = [Type]::Missing
$failures = 0

function Format-Text($text) {
    (([string]$text).ToCharArray() | ForEach-Object { if ([int]$_ -ge 32 -and [int]$_ -lt 127) { [string]$_ } else { '{' + ([int]$_).ToString('X4') + '}' } }) -join ''
}

function Get-Actual($sheet, $check, $charts, $pictures) {
    switch ($check.kind) {
        'value' { [string]$sheet.Range($check.address).Value2 }
        'formula' { $sheet.Range($check.address).Formula }
        'sheetName' { $sheet.Name }
        'numberFormat' { $sheet.Range($check.address).NumberFormat }
        'list' { $sheet.Range($check.address).Validation.Formula1 }
        'rule' { $sheet.Range($check.address).FormatConditions.Item(1).Formula1 }
        'point' { $sheet.Range($check.address).FormatConditions.Item(1).ColorScaleCriteria.Item(1).Value }
        'series' { $charts[$check.index].Chart.SeriesCollection(1).Name }
        'title' { $charts[$check.index].Chart.ChartTitle.Text }
        'axis' { $charts[$check.index].Chart.Axes(1).AxisTitle.Text }
        'format' { $charts[$check.index].Chart.Axes(2).TickLabels.NumberFormat }
        'alt' { $pictures[$check.index].AlternativeText }
    }
}

try {
    foreach ($fixture in $fixtures) {
        $file = Join-Path $folder $fixture.file
        $before = @(Get-ChildItem $logPattern -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        $problems = @()
        $checks = @($fixture.checks)
        $book = $null
        try {
            if ($fixture.password) { $book = $excel.Workbooks.Open($file, 0, $true, $missing, $fixture.password) }
            else { $book = $excel.Workbooks.Open($file, 0, $true) }
        } catch {
            $problems += "Open failed: $($_.Exception.Message)"
        }
        if ($null -ne $book) {
            $objects = @{}
            foreach ($check in $checks) {
                try {
                    $sheet = $book.Worksheets.Item([int]$check.sheet)
                    if ($null -ne $check.index -and -not $objects.ContainsKey($check.sheet)) {
                        $charts = @(); $pictures = @()
                        foreach ($shape in $sheet.Shapes) { if ($shape.HasChart) { $charts += $shape } else { $pictures += $shape } }
                        $objects[$check.sheet] = @($charts, $pictures)
                    }
                    $pair = $objects[$check.sheet]
                    $actual = [string](Get-Actual $sheet $check $(if ($pair) { $pair[0] }) $(if ($pair) { $pair[1] }))
                    if ($actual -cne $check.text) {
                        $problems += "sheet $($check.sheet) $($check.kind) $($check.address)$($check.index) is '$(Format-Text $actual)', expected '$(Format-Text $check.text)'"
                    }
                } catch {
                    $problems += "Check $($check.kind) $($check.address)$($check.index) failed: $($_.Exception.Message)"
                }
            }
            $book.Close($false)
        }
        $after = @(Get-ChildItem $logPattern -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        $repairs = @($after | Where-Object { $before -notcontains $_ })
        if ($repairs.Count -gt 0) { $problems += "repair logs: $($repairs -join ', ')" }
        if ($problems.Count -eq 0) { "OK     $($fixture.file) ($($checks.Count) texts)" }
        else { "FAIL   $($fixture.file) ($($problems.Count) of $($checks.Count))"; $failures++; $problems | Select-Object -First 20 | ForEach-Object { "  $_" } }
    }
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
"$($fixtures.Count) files, $failures with problems"
if ($failures -gt 0) { exit 1 }
