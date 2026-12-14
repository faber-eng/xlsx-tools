# Builds the Excel fixtures for the HTML, SpreadsheetML and tab-separated text reader tests. It needs Excel (COM). CI does not run it: the files are committed.
# Usage: powershell -File make-text-fixtures.ps1

$ErrorActionPreference = 'Stop'
$directory = Join-Path $PSScriptRoot 'text'
New-Item -ItemType Directory -Force $directory | Out-Null
$xlXMLSpreadsheet = 46
$xlHtml = 44
$xlUnicodeText = 42
$xlText = 20
$xlOpenXMLWorkbook = 51

function Set-Property($workbook, $name) {
    $properties = $workbook.BuiltinDocumentProperties
    $property = [System.__ComObject].InvokeMember('Item', 'GetProperty', $null, $properties, @($name))
    [void][System.__ComObject].InvokeMember('Value', 'SetProperty', $null, $property, @('xlsx-tools'))
}

function Set-Authors($workbook) {
    Set-Property $workbook 'Author'
    Set-Property $workbook 'Last Author'
}

function Save-Both($workbook, $name) {
    Set-Authors $workbook
    $workbook.SaveAs((Join-Path $directory "$name.xml"), $xlXMLSpreadsheet)
    $workbook.SaveAs((Join-Path $directory "$name.xlsx"), $xlOpenXMLWorkbook)
}

function Fill-Data($workbook) {
    $data = $workbook.Worksheets.Item(1)
    $data.Name = 'Data'
    $data.Range('A1').Value2 = 'text'
    $data.Range('B1').Value2 = "CJK " + [string]::new([char[]](0x65E5, 0x672C, 0x8A9E))
    $data.Range('C1').Value2 = "smile " + [char]::ConvertFromUtf32(0x1F600)
    $data.Range('D1').Value2 = 'a & b < c > d'
    $data.Range('E1').Value2 = "caf" + [char]0xE9
    $data.Range('F1').Value2 = "line one" + [char]10 + "line two"
    $numbers = 1, -7, 123.45, -0.5, 1E-10, 1E15, 1234567, 0.1, 65535.5, -123456789
    for ($i = 0; $i -lt $numbers.Length; $i++) { $data.Cells.Item(2, $i + 1).Value2 = [double]$numbers[$i] }
    $data.Range('A3').Value2 = 44270
    $data.Range('A3').NumberFormat = 'm/d/yyyy'
    $data.Range('B3').Value2 = 44270.75
    $data.Range('B3').NumberFormat = 'm/d/yy h:mm'
    $data.Range('C3').Value2 = 44270.5625
    $data.Range('C3').NumberFormat = 'dd/mm/yyyy hh:mm'
    $data.Range('D3').Value2 = 0.5
    $data.Range('D3').NumberFormat = 'hh:mm'
    $data.Range('E3').Value2 = 1.5
    $data.Range('E3').NumberFormat = '[h]:mm'
    $data.Range('F3').Value2 = 44270
    $data.Range('F3').NumberFormat = '0.00'
    $data.Range('A4').Value2 = $true
    $data.Range('B4').Value2 = $false
    $data.Range('C4').Formula = '=1/0'
    $data.Range('D4').Formula = '=NA()'
    $data.Range('A5').Formula = '=1+2'
    $data.Range('B5').Formula = '="ab"&"c"'
    $data.Range('C5').Formula = '=""'
    $data.Range('D5').Formula = '=TRUE'
    $data.Range('E5').Formula = '=1/0'
    $data.Range('F5').Formula = '=A1&"x"'
    $data.Range('D8').Value2 = 'after a gap'
    $data.Range('A9').Value2 = 'bold normal'
    $data.Range('A9').Characters(1, 4).Font.Bold = $true
    $data.Range('A10').Value2 = 'merged'
    $data.Range('A10:C10').Merge()
    $data.Range('E10').Value2 = 'after merge'
    $data.Range('A11').Value2 = 'commented'
    [void]$data.Range('A11').AddComment('the comment text')
    $data.Range('A12').Value2 = ('0123456789' * 2000)

    $many = $workbook.Worksheets.Add([Type]::Missing, $workbook.Worksheets.Item($workbook.Worksheets.Count))
    $many.Name = 'Many'
    for ($i = 1; $i -le 3000; $i++) {
        $many.Cells.Item($i, 1).Value2 = "item $i"
        $many.Cells.Item($i, 2).Value2 = [double](($i - 1) * 3)
        $many.Cells.Item($i, 3).Value2 = "group " + ($i % 17)
    }

    $hidden = $workbook.Worksheets.Add([Type]::Missing, $workbook.Worksheets.Item($workbook.Worksheets.Count))
    $hidden.Name = 'Hidden'
    $hidden.Range('A1').Value2 = 'hidden sheet'
    $hidden.Visible = 0
    $veryHidden = $workbook.Worksheets.Add([Type]::Missing, $workbook.Worksheets.Item($workbook.Worksheets.Count))
    $veryHidden.Name = 'VeryHidden'
    $veryHidden.Range('A1').Value2 = 'very hidden sheet'
    $veryHidden.Visible = 2
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $workbook = $excel.Workbooks.Add()
    Fill-Data $workbook
    Save-Both $workbook 'excel-2003'
    $workbook.Worksheets.Item('Hidden').Visible = -1
    $workbook.Worksheets.Item('VeryHidden').Visible = -1
    $workbook.Worksheets.Item('Many').Delete()
    $workbook.Worksheets.Item('Hidden').Delete()
    $workbook.Worksheets.Item('VeryHidden').Delete()
    $workbook.Worksheets.Item('Data').Range('A12').ClearContents()
    Set-Authors $workbook
    $workbook.SaveAs((Join-Path $directory 'excel-unicode.txt'), $xlUnicodeText)
    $workbook.SaveAs((Join-Path $directory 'excel-tab.txt'), $xlText)
    $workbook.Close($false)

    $workbook = $excel.Workbooks.Add()
    $workbook.Date1904 = $true
    $sheet = $workbook.Worksheets.Item(1)
    $sheet.Name = 'Data'
    $sheet.Range('A1').Value2 = 1000
    $sheet.Range('A1').NumberFormat = 'm/d/yyyy'
    $sheet.Range('A2').Value2 = 1000.25
    $sheet.Range('A2').NumberFormat = 'm/d/yy h:mm'
    $sheet.Range('A3').Value2 = 5
    Save-Both $workbook 'excel-2003-1904'
    $workbook.Close($false)

    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Worksheets.Item(1)
    $sheet.Name = 'Data'
    $sheet.Range('A1').Value2 = 'Name'
    $sheet.Range('B1').Value2 = 'Amount'
    $sheet.Range('C1').Value2 = 'Date'
    $sheet.Range('A2').Value2 = 'caf' + [char]0xE9
    $sheet.Range('B2').Value2 = 1234.5
    $sheet.Range('B2').NumberFormat = '#,##0.00'
    $sheet.Range('C2').Value2 = 44270
    $sheet.Range('C2').NumberFormat = 'dd/mm/yyyy'
    $sheet.Range('A3').Value2 = 'line' + [char]10 + 'break'
    Set-Authors $workbook
    $web = Join-Path $directory 'excel-web'
    New-Item -ItemType Directory -Force $web | Out-Null
    $workbook.SaveAs((Join-Path $web 'excel-web.htm'), $xlHtml)
    $workbook.Close($false)
} finally {
    $excel.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
