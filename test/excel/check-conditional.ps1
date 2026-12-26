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

$types = @{ cellValue = 1; colorScale = 3; dataBar = 4 }
$operators = @{ between = 1; notBetween = 2; equal = 3; notEqual = 4; greaterThan = 5; lessThan = 6; greaterThanOrEqual = 7; lessThanOrEqual = 8 }
$pointTypes = @{ num = 0; min = 1; max = 2; percent = 3; formula = 4; percentile = 5 }

function ConvertTo-Hex($color) {
    $value = [int]$color
    '#{0:X2}{1:X2}{2:X2}' -f ($value -band 0xFF), (($value -shr 8) -band 0xFF), (($value -shr 16) -band 0xFF)
}

function Test-Rule($condition, $rule, $label) {
    $found = @()
    if ($condition.Type -ne $types[$rule.type]) { return "$label has the type $($condition.Type), expected $($types[$rule.type])" }
    $address = $condition.AppliesTo.Address($false, $false)
    if ($address -ne $rule.range) { $found += "$label applies to $address, expected $($rule.range)" }
    if ($rule.type -eq 'cellValue') {
        if ($condition.Operator -ne $operators[$rule.operator]) { $found += "$label has the operator $($condition.Operator), expected $($rule.operator)" }
        foreach ($formula in 'formula1', 'formula2') {
            if ($null -eq $rule.$formula) { continue }
            $actual = $condition.($formula.Replace('f', 'F'))
            if ($actual -cne $rule.$formula) { $found += "$label $formula is '$actual', expected '$($rule.$formula)'" }
        }
        if ($condition.StopIfTrue -ne [bool]$rule.stopIfTrue) { $found += "$label StopIfTrue is $($condition.StopIfTrue)" }
    } elseif ($rule.type -eq 'colorScale') {
        $count = $condition.ColorScaleCriteria.Count
        if ($count -ne @($rule.points).Count) { return $found + "$label has $count points" }
        for ($index = 1; $index -le $count; $index++) {
            $point = @($rule.points)[$index - 1]
            $criterion = $condition.ColorScaleCriteria.Item($index)
            if ($criterion.Type -ne $pointTypes[$point.type]) { $found += "$label point $index has the type $($criterion.Type), expected $($point.type)" }
            if ($null -ne $point.value -and "$($criterion.Value)" -ne $point.value) { $found += "$label point $index has the value '$($criterion.Value)', expected '$($point.value)'" }
            $color = ConvertTo-Hex $criterion.FormatColor.Color
            if ($color -ne $point.color) { $found += "$label point $index has the color $color, expected $($point.color)" }
        }
    } else {
        $color = ConvertTo-Hex $condition.BarColor.Color
        if ($color -ne $rule.color) { $found += "$label has the bar color $color, expected $($rule.color)" }
    }
    $found
}

function Test-Cell($sheet, $cell) {
    $found = @()
    $format = $sheet.Range($cell.address).DisplayFormat
    if ($null -ne $cell.fill) {
        $actual = if ($format.Interior.ColorIndex -eq -4142) { 'none' } else { ConvertTo-Hex $format.Interior.Color }
        if ($actual -ne $cell.fill) { $found += "$($cell.address) fill is $actual, expected $($cell.fill)" }
    }
    if ($null -ne $cell.font) {
        $actual = ConvertTo-Hex $format.Font.Color
        if ($actual -ne $cell.font) { $found += "$($cell.address) font is $actual, expected $($cell.font)" }
    }
    $flags = @{ bold = $format.Font.Bold; italic = $format.Font.Italic; underline = ($format.Font.Underline -ne -4142); strike = $format.Font.Strikethrough }
    foreach ($flag in 'bold', 'italic', 'underline', 'strike') {
        if ($null -ne $cell.$flag -and [bool]$flags[$flag] -ne $cell.$flag) { $found += "$($cell.address) $flag is $($flags[$flag]), expected $($cell.$flag)" }
    }
    $found
}

try {
    foreach ($fixture in $fixtures) {
        $file = Join-Path $folder $fixture.file
        $before = @(Get-ChildItem $logPattern -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        $problems = @()
        $checked = 0
        $book = $null
        try {
            if ($fixture.password) { $book = $excel.Workbooks.Open($file, 0, $true, $missing, $fixture.password) }
            else { $book = $excel.Workbooks.Open($file, 0, $true) }
        } catch {
            if (-not $fixture.excelRefuses) { $problems += "Open failed: $($_.Exception.Message)" }
        }
        if ($null -ne $book) {
            try {
                if ($fixture.excelRefuses) { $problems += 'Excel opened a file that it was expected to refuse' }
                foreach ($expected in @($fixture.sheets)) {
                    $sheet = $book.Worksheets.Item($expected.name)
                    $conditions = $sheet.Cells.FormatConditions
                    $rules = @($expected.rules)
                    if ($conditions.Count -ne $rules.Count) { $problems += "$($expected.name) has $($conditions.Count) rules, expected $($rules.Count)" }
                    else {
                        $previous = 0
                        for ($index = 1; $index -le $rules.Count; $index++) {
                            $condition = $conditions.Item($index)
                            if ($condition.Priority -le $previous) { $problems += "$($expected.name) rule $index has the priority $($condition.Priority), after $previous" }
                            $previous = $condition.Priority
                            $problems += @(Test-Rule $condition $rules[$index - 1] "$($expected.name) rule $index")
                        }
                    }
                    foreach ($cell in @($expected.cells)) { $problems += @(Test-Cell $sheet $cell); $checked++ }
                }
            } catch {
                $problems += "Check failed: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"
            }
            $book.Close($false)
        }
        $after = @(Get-ChildItem $logPattern -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        $repairs = @($after | Where-Object { $before -notcontains $_ })
        if ($repairs.Count -gt 0 -and -not $fixture.excelRefuses) { $problems += "repair logs: $($repairs -join ', ')" }
        $rules = 0
        foreach ($expected in @($fixture.sheets)) { $rules += @($expected.rules).Count }
        $note = if ($fixture.excelRefuses) { 'refused as expected' } else { "$rules rules, $checked cells" }
        if ($problems.Count -eq 0) { "OK     $($fixture.file) ($note)" } else { "FAIL   $($fixture.file)"; $failures++; $problems | ForEach-Object { "  $_" } }
    }
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
"$($fixtures.Count) files, $failures with problems"
if ($failures -gt 0) { exit 1 }
