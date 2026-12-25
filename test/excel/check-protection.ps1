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

function Test-Write($sheet, $address) {
    try { $sheet.Range($address).Value2 = 'typed'; return $true } catch { return $false }
}

try {
    foreach ($fixture in $fixtures) {
        $name = [IO.Path]::GetFileName($fixture.file)
        $before = @(Get-ChildItem $logPattern -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        $problems = @()
        $notes = @()
        try {
            if ($fixture.openPassword) { $book = $excel.Workbooks.Open($fixture.file, 0, $true, $missing, $fixture.openPassword) }
            else { $book = $excel.Workbooks.Open($fixture.file, 0, $true) }
            $sheet = $book.Worksheets.Item(1)
            foreach ($property in $fixture.properties.PSObject.Properties) {
                if ($property.Name -like 'Allow*') { $actual = $sheet.Protection.($property.Name) }
                else { $actual = $sheet.($property.Name) }
                if ($actual -ne $property.Value) { $problems += "$($property.Name) is '$actual', expected '$($property.Value)'" }
            }
            foreach ($address in @($fixture.locked)) {
                if (-not $sheet.Range($address).Locked) { $problems += "$address is not locked" }
                if (Test-Write $sheet $address) { $problems += "the locked cell $address took a value" }
            }
            foreach ($address in @($fixture.unlocked)) {
                if ($sheet.Range($address).MergeArea.Locked -ne $false) { $problems += "$address is locked" }
                if (-not (Test-Write $sheet $address)) { $problems += "the unlocked cell $address refused a value" }
            }
            if ($null -ne $fixture.sort) {
                $sorted = $true
                try { [void]$sheet.Range('A1:B3').Sort($sheet.Range('A1'), 1) } catch { $sorted = $false }
                $notes += "sort worked: $sorted"
                if ($sorted -ne $fixture.sort) { $problems += "sort worked: $sorted, expected $($fixture.sort)" }
            }
            if ($fixture.password) {
                $refused = $false
                try { $sheet.Unprotect('a wrong password') } catch { $refused = $true }
                if (-not $refused -or -not $sheet.ProtectContents) { $problems += 'a wrong password removed the protection' }
                try { $sheet.Unprotect($fixture.password) } catch { $problems += "Unprotect failed: $($_.Exception.Message)" }
            } else {
                $sheet.Unprotect()
            }
            if ($sheet.ProtectContents) { $problems += 'the sheet is still protected' }
            $book.Close($false)
        } catch {
            $problems += "Open or check failed: $($_.Exception.Message)"
        }
        $after = @(Get-ChildItem $logPattern -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        $repairs = @($after | Where-Object { $before -notcontains $_ })
        if ($repairs.Count -gt 0) { $problems += "repair logs: $($repairs -join ', ')" }
        $note = if ($notes.Count -gt 0) { " ($($notes -join '; '))" } else { '' }
        if ($problems.Count -eq 0) { "OK     $name$note" } else { "FAIL   $name$note"; $failures++; $problems | ForEach-Object { "  $_" } }
    }
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
"$($fixtures.Count) files, $failures with problems"
if ($failures -gt 0) { exit 1 }
