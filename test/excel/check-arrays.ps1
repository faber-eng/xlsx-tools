param(
    [Parameter(Mandatory = $true)][string]$Manifest
)

$ErrorActionPreference = 'Stop'
$logPattern = Join-Path $env:TEMP 'error*.xml'
$fixtures = Get-Content -Raw $Manifest | ConvertFrom-Json
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$failures = 0
try {
    foreach ($fixture in $fixtures) {
        $name = [IO.Path]::GetFileNameWithoutExtension($fixture.file)
        $before = @(Get-ChildItem $logPattern -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        $problems = @()
        $detail = ''
        try {
            $book = $excel.Workbooks.Open($fixture.file, 0, $true)
            $sheet = $book.Worksheets.Item(1)
            foreach ($array in @($fixture.arrays)) {
                $range = $sheet.Range($array.cell)
                if (-not $range.HasArray) { $problems += "$($array.cell) is not an array" }
                elseif ($range.CurrentArray.Address() -ne $array.address) { $problems += "$($array.cell) array is $($range.CurrentArray.Address()), expected $($array.address)" }
            }
            $detail = "  C1=$($sheet.Range('C1').Value2) C2=$($sheet.Range('C2').Value2) C3=$($sheet.Range('C3').Value2) E1=$($sheet.Range('E1').Value2)"
            $book.Close($false)
        } catch {
            $problems += "Open or read failed: $($_.Exception.Message)"
        }
        $after = @(Get-ChildItem $logPattern -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        $repairs = @($after | Where-Object { $before -notcontains $_ })
        if ($fixture.valid) {
            if ($repairs.Count -gt 0) { $problems += "repair logs: $($repairs -join ', ')" }
            if ($problems.Count -eq 0) { "OK     $name" } else { "FAIL   $name"; $failures++; $problems | ForEach-Object { "  $_" } }
        } else {
            if ($repairs.Count -gt 0 -or $problems.Count -gt 0) { "REPAIR $name (as expected)"; $problems | ForEach-Object { "  $_" } } else { "OPENED $name without a repair"; }
        }
        $detail
    }
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
if ($failures -gt 0) { exit 1 }
