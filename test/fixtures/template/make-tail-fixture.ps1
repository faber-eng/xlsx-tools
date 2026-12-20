# Builds tail.xlsx: a template with a conditional format and a row break below the area and no merged cells. It needs Excel (COM). CI does not run it: the file is committed.
# Usage: powershell -File make-tail-fixture.ps1

$ErrorActionPreference = 'Stop'
$directory = $PSScriptRoot
$xlOpenXMLWorkbook = 51
$xlExpression = 2

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $book = $excel.Workbooks.Add()
    $sheet = $book.Worksheets.Item(1)
    $sheet.Name = 'Data'
    $sheet.Range('A4').Value2 = 'Item'
    $sheet.Range('B4').Value2 = 'Note'
    $sheet.Range('A4:B4').Font.Bold = $true
    $sheet.Range('A5').Value2 = '{{item}}'
    $sheet.Range('B5').Value2 = '{{note}}'
    $sheet.Range('A9').Value2 = 5
    $rule = $sheet.Range('A9').FormatConditions.Add($xlExpression, 0, '=$A$9>0')
    $rule.Interior.Color = 65535
    $sheet.HPageBreaks.Add($sheet.Range('A9')) | Out-Null
    $book.SaveAs((Join-Path $directory 'tail.xlsx'), $xlOpenXMLWorkbook)
    $book.Close($false)
} finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
