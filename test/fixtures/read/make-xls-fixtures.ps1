# Builds the Excel fixtures for the .xls reader tests. It needs Excel (COM). CI does not run it: the files are committed.
# Usage: powershell -File make-xls-fixtures.ps1
# The files must hold no name of a person and no path of a user, so Excel saves them in a neutral folder first.

$ErrorActionPreference = 'Stop'
$directory = $PSScriptRoot
$neutral = Join-Path $env:PUBLIC 'xlsx-tools-fixtures'
$xlExcel8 = 56
$xlOpenXMLWorkbook = 51

function Save-File($workbook, $name, $format, $password) {
    $workbook.RemoveDocumentInformation(99)
    $saved = Join-Path $neutral $name
    if ($password) { $workbook.SaveAs($saved, $format, $password) } else { $workbook.SaveAs($saved, $format) }
}

function Save-Both($workbook, $name) {
    Save-File $workbook "$name.xls" $xlExcel8
    Save-File $workbook "$name.xlsx" $xlOpenXMLWorkbook
}

function Fill-Data($workbook) {
    $data = $workbook.Worksheets.Item(1)
    $data.Name = 'Data'
    $data.Range('A1').Value2 = 'text'
    $data.Range('B1').Value2 = "CJK " + [string]::new([char[]](0x65E5, 0x672C, 0x8A9E))
    $data.Range('C1').Value2 = "smile " + [char]::ConvertFromUtf32(0x1F600)
    $data.Range('D1').Value2 = 'text'
    $data.Range('E1').Value2 = "caf" + [char]0xE9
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
    $data.Rows.Item(6).Interior.Color = 255
    $data.Cells.Item(7, 256).Value2 = 'last column'
    $data.Range('A8').Value2 = ('0123456789' * 2000)
    $data.Range('A9').Value2 = 'bold normal'
    $data.Range('A9').Characters(1, 4).Font.Bold = $true
    $data.Range('A10').Value2 = 'merged'
    $data.Range('A10:C10').Merge()
    $data.Cells.Item(65536, 1).Value2 = 'last row'
    $chart = $data.ChartObjects().Add(300, 20, 250, 150)
    $chart.Chart.SetSourceData($data.Range('A2:D2'))

    $many = $workbook.Worksheets.Add([Type]::Missing, $workbook.Worksheets.Item($workbook.Worksheets.Count))
    $many.Name = 'Many'
    for ($i = 1; $i -le 5000; $i++) {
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
    $chartSheet = $workbook.Charts.Add([Type]::Missing, $workbook.Sheets.Item($workbook.Sheets.Count))
    $chartSheet.Name = 'ChartSheet'
    $chartSheet.SetSourceData($data.Range('A2:D2'))
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$userName = $excel.UserName
New-Item -ItemType Directory -Path $neutral | Out-Null
try {
    $excel.UserName = 'fixture'
    $workbook = $excel.Workbooks.Add()
    Fill-Data $workbook
    Save-Both $workbook 'excel'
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
    Save-Both $workbook 'excel-1904'
    $workbook.Close($false)

    $workbook = $excel.Workbooks.Add()
    $workbook.Worksheets.Item(1).Range('A1').Value2 = 'secret'
    Save-File $workbook 'excel-password.xls' $xlExcel8 'secret'
    Save-File $workbook 'excel-password.xlsx' $xlOpenXMLWorkbook 'secret'
    $workbook.Close($false)
    Copy-Item -Path (Join-Path $neutral '*') -Destination $directory -Force
} finally {
    $excel.UserName = $userName
    $excel.Quit()
    Remove-Item -Recurse -Force $neutral
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
