param(
    [Parameter(Mandatory = $true)][string]$Manifest
)

$ErrorActionPreference = 'Stop'
$logPattern = Join-Path $env:TEMP 'error*.xml'
$fixtures = Get-Content -Raw -Encoding UTF8 $Manifest | ConvertFrom-Json
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$missing = [Type]::Missing
$failures = 0
try {
    foreach ($fixture in $fixtures) {
        $name = [IO.Path]::GetFileName($fixture.file)
        $before = @(Get-ChildItem $logPattern -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        $problems = @()
        # Excel asks in a window when no password is given, so each Open gives one.
        try {
            $book = $excel.Workbooks.Open($fixture.file, 0, $true, $missing, 'a wrong password')
            $problems += 'opened with a wrong password'
            $book.Close($false)
        } catch { }
        try {
            $book = $excel.Workbooks.Open($fixture.file, 0, $true, $missing, $fixture.password)
            $sheet = $book.Worksheets.Item(1)
            if (-not $book.HasPassword) { $problems += 'the workbook has no password' }
            foreach ($cell in @($fixture.cells)) {
                $value = $sheet.Range($cell.cell).Value2
                if ($value -ne $cell.value) { $problems += "$($cell.cell) is '$value', expected '$($cell.value)'" }
            }
            $pictures = @($sheet.Shapes | Where-Object { $_.Type -eq 13 }).Count
            if ($pictures -ne $fixture.pictures) { $problems += "$pictures pictures, expected $($fixture.pictures)" }
            if ($sheet.ChartObjects().Count -ne $fixture.charts) { $problems += "$($sheet.ChartObjects().Count) charts, expected $($fixture.charts)" }
            $book.Close($false)
        } catch {
            $problems += "Open or read failed: $($_.Exception.Message)"
        }
        $after = @(Get-ChildItem $logPattern -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        $repairs = @($after | Where-Object { $before -notcontains $_ })
        if ($repairs.Count -gt 0) { $problems += "repair logs: $($repairs -join ', ')" }
        if ($problems.Count -eq 0) { "OK     $name" } else { "FAIL   $name"; $failures++; $problems | ForEach-Object { "  $_" } }
    }
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
if ($failures -gt 0) { exit 1 }
