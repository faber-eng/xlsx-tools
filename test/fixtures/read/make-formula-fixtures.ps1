# Builds formulas.xlsx, formulas.xml (SpreadsheetML 2003) and formulas.json (Excel's own Formula and Value2) for the formula parity test. It needs Excel (COM). CI does not run it: the files are committed.
# Usage: powershell -File make-formula-fixtures.ps1

$ErrorActionPreference = 'Stop'
$directory = Join-Path $PSScriptRoot 'formulas'
New-Item -ItemType Directory -Force $directory | Out-Null
$xlXMLSpreadsheet = 46
$xlOpenXMLWorkbook = 51
$xlDescending = 2
$xlYes = 1
$missing = [System.Reflection.Missing]::Value
$errorNames = @{
    -2146826281 = '#DIV/0!'; -2146826246 = '#N/A'; -2146826259 = '#NAME?'; -2146826288 = '#NULL!'
    -2146826252 = '#NUM!'; -2146826265 = '#REF!'; -2146826273 = '#VALUE!'
}

function Set-Property($workbook, $name) {
    $properties = $workbook.BuiltinDocumentProperties
    $property = [System.__ComObject].InvokeMember('Item', 'GetProperty', $null, $properties, @($name))
    [void][System.__ComObject].InvokeMember('Value', 'SetProperty', $null, $property, @('xlsx-tools'))
}

function Add-Sheet($workbook, $name) {
    $sheet = $workbook.Worksheets.Add($missing, $workbook.Worksheets.Item($workbook.Worksheets.Count))
    $sheet.Name = $name
    return $sheet
}

function Fill-Calc($sheet) {
    for ($row = 1; $row -le 10; $row++) { $sheet.Cells.Item($row, 1).Value2 = [double]$row }
    $sheet.Range('B1:B10').Formula = '=A1*2'
    $sheet.Range('C1:E5').Formula = '=$A1+B$1'
    $sheet.Range('F1').Formula = '=SUM($A$1:$A$10)'
    $sheet.Range('F2').Formula = '=SUM(A:A)'
    $sheet.Range('F3').Formula = '=SUM($A:$A)/COUNT(A1:A10)'
    $sheet.Range('F4').Formula = '=SUM(20:20)'
    $sheet.Range('G1').Formula = "='Other Sheet'!A1+1"
    $sheet.Range('G2').Formula = "=SUM('Other Sheet'!A1:B3)"
    $sheet.Range('G3').Formula = "='Q1 ''24'!A1*2"
    $sheet.Range('G4:G6').Formula = "='Other Sheet'!A1"
    $sheet.Range('G7').Formula = "=SUM('Other Sheet'!1:1)"
    $sheet.Range('G8').Formula = "=SUM('Other Sheet'!A:A)"
    $sheet.Range('G9').Formula = "=SUM('Calc:Q1 ''24'!A1)"
    $sheet.Range('H1').Formula = '="A1"'
    $sheet.Range('H2').Formula = '="SUM(B1)"&A1'
    $sheet.Range('H3').Formula = '=INDIRECT("A"&1)'
    $sheet.Range('H4').Formula = '=A1&" B2 $C$3 R1C1 Sheet1!A1"'
    $sheet.Range('H5').Formula = '=IF(A1>0,"R1C1","x")'
    $sheet.Range('H6').Formula = '=LEN("""A1""")'
    $sheet.Range('I1').Formula = '=#REF!+1'
    $sheet.Range('I2').Formula = '=1/0'
    $sheet.Range('I3').Formula = '=NA()'
    $sheet.Range('I4').Formula = '=SQRT(-1)'
    $sheet.Range('I5').Formula = '=VALUE("x")'
    $sheet.Range('I6').Formula = '=NoSuchName+1'
    $sheet.Range('I7').Formula = '=Temp!A1+1'
    $sheet.Range('I8').Formula = '=SUM(Temp!A1:B2)'
    $sheet.Range('J1').Formula = '=TRUE'
    $sheet.Range('J2').Formula = '=A1>5'
    $sheet.Range('J3').Formula = '=DATE(2024,1,31)'
    $sheet.Range('J4').Formula = '=""'
    $sheet.Range('J5').Formula = '=-A1%+2^3'
    $sheet.Range('J6').Formula = '=RATE_NAME*2'
    $sheet.Range('J7').Formula = '=SUM(A1:A3 A2:A4)'
    $sheet.Range('J8').Formula = '=SUM((A1,A3,A5))'
    $sheet.Range('K1').Formula = '=IFNA(NA(),0)'
    $sheet.Range('K2').Formula = '=DAYS(J3,A1)'
    $sheet.Range('K3').Formula = '=STDEV.S(A1:A10)'
    $sheet.Range('K4').Formula = '=NUMBERVALUE("1.5",".")+CEILING.MATH(A1)'
    $sheet.Range('K5').Formula = '=IFERROR(1/0,0)'
    $sheet.Range('L1:L3').FormulaArray = '=A1:A3*2'
    $sheet.Range('M1').FormulaArray = '=SUM(A1:A3*B1:B3)'
    $sheet.Range('N1:O2').FormulaArray = '=MMULT(A1:B2,A1:B2)'
}

function Fill-Other($sheet) {
    for ($row = 1; $row -le 3; $row++) {
        $sheet.Cells.Item($row, 1).Value2 = [double]$row
        $sheet.Cells.Item($row, 2).Value2 = [double]($row * 10)
    }
    $sheet.Range('D1').Formula = '=Calc!A1+Calc!B1'
    $sheet.Range('D2:D5').Formula = '=Calc!A1*A1'
    $sheet.Range('E1').Formula = '=SUM(Calc!A1:A10)'
    $sheet.Range('E2').Formula = '=SUM(Calc!$A$1:$A$10)'
    $sheet.Range('E3').Formula = "='Q1 ''24'!A1"
    $sheet.Range('E4').Formula = '=Calc!A1&"!"'
    $sheet.Range('E5').Formula = '=SUM(Calc!1:2)'
}

function Fill-Quarter($sheet) {
    $sheet.Range('A1').Value2 = 5
    $sheet.Range('B1:B4').Formula = '=A1+1'
}

function Fill-Sorted($sheet) {
    $sheet.Range('A1').Value2 = 'key'
    $keys = 7, 3, 9, 1, 5, 8, 2, 6, 4, 10, 12, 11
    for ($i = 0; $i -lt $keys.Length; $i++) { $sheet.Cells.Item($i + 2, 1).Value2 = [double]$keys[$i] }
    $sheet.Range('B2:B13').Formula = '=A2*2'
    $sheet.Range('C2:C13').Formula = '=B2+A2'
    $sheet.Range('D2:D13').Formula = '=Calc!B2+A2'
    $sheet.Range('E2:E13').Formula = '=$A2+C$2'
    [void]$sheet.Range('A1:E13').Sort($sheet.Range('A1'), $xlDescending, $missing, $missing, 1, $missing, 1, $xlYes)
}

function Fill-Moved($sheet) {
    for ($row = 1; $row -le 12; $row++) { $sheet.Cells.Item($row, 1).Value2 = [double]$row }
    $sheet.Range('B1:B12').Formula = '=A1+1'
    $sheet.Range('C1:C12').Formula = '=B1*2'
    [void]$sheet.Rows.Item(9).Cut()
    [void]$sheet.Rows.Item(3).Insert()
    $sheet.Range('D1:D12').Formula = '=A1&"-"&B1'
    $sheet.Range('E5').Cut($sheet.Range('E1'))
    [void]$sheet.Range('E1:E12').FillDown()
    $sheet.Range('F1:F12').Formula = '=C1+1'
    $sheet.Range('F6').Copy($sheet.Range('F2'))
    [void]$sheet.Range('A1:F12').Sort($sheet.Range('B1'), $xlDescending, $missing, $missing, 1, $missing, 1, 2)
}

function Fill-Split($sheet) {
    for ($row = 1; $row -le 12; $row++) { $sheet.Cells.Item($row, 1).Value2 = [double]$row }
    $sheet.Range('B1:B12').Formula = '=A1+1'
    $sheet.Range('C1:C12').Formula = '=B1*2'
    $sheet.Range('D1:E6').Formula = '=$A1+C1'
    [void]$sheet.Rows.Item(6).Insert()
    $sheet.Range('B6').Formula = '=A6+100'
    [void]$sheet.Rows.Item(4).Delete()
    [void]$sheet.Range('B8:C10').Cut($sheet.Range('G2'))
    [void]$sheet.Range('D2:E3').Copy($sheet.Range('D9'))
    $sheet.Range('H1:H12').Formula = '=B1&C1'
    $sheet.Range('H3').Formula = '=A3'
}

function Fill-Table($workbook, $sheet) {
    $sheet.Range('A1').Value2 = 'Item'
    $sheet.Range('B1').Value2 = 'Qty'
    $sheet.Range('C1').Value2 = 'Price'
    $sheet.Range('D1').Value2 = 'Total'
    $names = 'a', 'b', 'c', 'd'
    for ($i = 0; $i -lt 4; $i++) {
        $sheet.Cells.Item($i + 2, 1).Value2 = $names[$i]
        $sheet.Cells.Item($i + 2, 2).Value2 = [double]($i + 1)
        $sheet.Cells.Item($i + 2, 3).Value2 = [double](($i + 1) * 2.5)
    }
    $table = $sheet.ListObjects.Add(1, $sheet.Range('A1:D5'), $null, $xlYes)
    $table.Name = 'Sales'
    $sheet.Range('D2:D5').Formula = '=Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]'
    $sheet.Range('F1').Formula = '=SUM(Sales[Total])'
    $sheet.Range('F2').Formula = '=SUM(Sales[Qty])*2'
}

function Fill-DataTable($sheet) {
    $sheet.Range('A1').Value2 = 2
    $sheet.Range('A2').Value2 = 3
    $sheet.Range('A3').Formula = '=A1*A2'
    $sheet.Range('C1').Formula = '=A3'
    $sheet.Range('B2').Value2 = 1
    $sheet.Range('B3').Value2 = 2
    $sheet.Range('B4').Value2 = 3
    [void]$sheet.Range('B1:C4').Table($missing, $sheet.Range('A1'))
}

function Convert-Value($cell) {
    $value = $cell.Value2
    if ($null -eq $value) { return $null }
    if ($value -is [int] -and $errorNames.ContainsKey($value)) { return $errorNames[$value] }
    return $value
}

function Export-Sheet($sheet) {
    $cells = New-Object System.Collections.ArrayList
    $used = $sheet.UsedRange
    $firstRow = $used.Row
    $firstColumn = $used.Column
    for ($row = $firstRow; $row -lt $firstRow + $used.Rows.Count; $row++) {
        for ($column = $firstColumn; $column -lt $firstColumn + $used.Columns.Count; $column++) {
            $cell = $sheet.Cells.Item($row, $column)
            $isDataTable = (-not $cell.HasFormula) -and ([string]$cell.Formula -like '=TABLE(*')
            if (-not $cell.HasFormula -and -not $isDataTable) { continue }
            $address = $cell.Address($false, $false)
            $array = $null
            $kind = 'formula'
            if ($cell.HasArray) {
                $current = $cell.CurrentArray
                if ($current.Cells.Item(1, 1).Address($false, $false) -ne $address) { continue }
                $array = $current.Address($false, $false)
            }
            $text = $cell.Formula
            if ($isDataTable) { $kind = 'dataTable' }
            [void]$cells.Add([ordered]@{
                address = $address
                kind = $kind
                formula = $text
                formulaR1C1 = $cell.FormulaR1C1
                array = $array
                value = Convert-Value $cell
            })
        }
    }
    return , $cells
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $workbook = $excel.Workbooks.Add()
    while ($workbook.Worksheets.Count -gt 1) { $workbook.Worksheets.Item($workbook.Worksheets.Count).Delete() }
    $calc = $workbook.Worksheets.Item(1)
    $calc.Name = 'Calc'
    $other = Add-Sheet $workbook 'Other Sheet'
    $quarter = Add-Sheet $workbook "Q1 '24"
    $sorted = Add-Sheet $workbook 'Sorted'
    $table = Add-Sheet $workbook 'Tbl'
    $moved = Add-Sheet $workbook 'Moved'
    $split = Add-Sheet $workbook 'Split'
    $dataTable = Add-Sheet $workbook 'DataTable'
    $temporary = Add-Sheet $workbook 'Temp'
    $temporary.Range('A1').Value2 = 1
    [void]$workbook.Names.Add('RATE_NAME', '=Calc!$A$1')

    Fill-Other $other
    Fill-Quarter $quarter
    Fill-Calc $calc
    Fill-Sorted $sorted
    Fill-Table $workbook $table
    Fill-Moved $moved
    Fill-Split $split
    Fill-DataTable $dataTable
    $temporary.Delete()
    $excel.Calculate()

    $golden = [ordered]@{}
    foreach ($sheet in $workbook.Worksheets) { $golden[$sheet.Name] = Export-Sheet $sheet }
    $json = $golden | ConvertTo-Json -Depth 6
    [System.IO.File]::WriteAllText((Join-Path $directory 'formulas.json'), $json, (New-Object System.Text.UTF8Encoding($false)))

    Set-Property $workbook 'Author'
    Set-Property $workbook 'Last Author'
    $workbook.SaveAs((Join-Path $directory 'formulas.xlsx'), $xlOpenXMLWorkbook)
    $workbook.SaveAs((Join-Path $directory 'formulas.xml'), $xlXMLSpreadsheet)
    $workbook.Close($false)
} finally {
    $excel.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
