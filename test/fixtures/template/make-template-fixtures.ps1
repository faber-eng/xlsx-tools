# Builds the Excel-saved templates of the template tests: basic, table, chart, cfdv and names. It needs Excel (COM). CI does not run it: the files are committed.
# Usage: powershell -File make-template-fixtures.ps1

$ErrorActionPreference = 'Stop'
$directory = $PSScriptRoot
$xlOpenXMLWorkbook = 51
$missing = [System.Reflection.Missing]::Value

function New-SalesSheet($book) {
    $sheet = $book.Worksheets.Item(1)
    $sheet.Name = 'Sales Data'
    $sheet.Range('A1').Value2 = 'Sales report'
    $sheet.Range('A1').Font.Bold = $true
    $sheet.Range('A2').Value2 = 'Grand total'
    $sheet.Range('D2').Value2 = '{{customer}}'
    $sheet.Range('A4').Value2 = 'Date'
    $sheet.Range('B4').Value2 = 'Item'
    $sheet.Range('C4').Value2 = 'Qty'
    $sheet.Range('D4').Value2 = 'Price'
    $sheet.Range('E4').Value2 = 'Amount'
    $sheet.Range('A4:E4').Font.Bold = $true
    $sheet.Range('A5').NumberFormat = 'yyyy-mm-dd'
    $sheet.Range('D5').NumberFormat = '#,##0.00'
    $sheet.Range('A5:E5').Borders.LineStyle = 1
    return $sheet
}

function Add-Markers($sheet) {
    $sheet.Range('A5').Value2 = '{{date}}'
    $sheet.Range('B5').Value2 = '{{item}}'
    $sheet.Range('C5').Value2 = '{{qty}}'
    $sheet.Range('D5').Value2 = '{{price}}'
}

function Add-Summary($book, $sheet) {
    $summary = $book.Worksheets.Add($missing, $sheet)
    $summary.Name = 'Summary'
    return $summary
}

function Save-Template($book, $name) {
    $book.SaveAs((Join-Path $directory $name), $xlOpenXMLWorkbook)
    $book.Close($false)
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $book = $excel.Workbooks.Add()
    $sheet = New-SalesSheet $book
    Add-Markers $sheet
    $sheet.Range('B2').Formula = '=SUM(E5:E5)'
    $sheet.Range('E5').Formula = '=IFERROR(C5*D5,0)'
    $sheet.Range('A6').Value2 = 'Total'
    $sheet.Range('C6').Formula = '=IFERROR(SUM(C5:C5),0)'
    $sheet.Range('E6').Formula = '=SUM(E5:E5)'
    $sheet.Range('F6').Formula = '=E6*2'
    $sheet.Range('A8').Value2 = 'Note below'
    $sheet.Range('B8').Formula = '=E6+1'
    $null = $sheet.Range('C5').FormatConditions.Add(1, 5, '=10')
    $book.Names.Add('GrandTotal', "='Sales Data'!`$E`$6") | Out-Null
    $summary = Add-Summary $book $sheet
    $summary.Range('A1').Formula = "='Sales Data'!E6"
    $summary.Range('A2').Formula = "=SUM('Sales Data'!E:E)"
    $summary.Range('A3').Formula = '=GrandTotal'
    $chartObject = $sheet.ChartObjects().Add(400, 150, 300, 200)
    $chartObject.Chart.ChartType = 51
    $chartObject.Chart.SetSourceData($sheet.Range('C4:C5'))
    Save-Template $book 'basic.xlsx'

    $book = $excel.Workbooks.Add()
    $sheet = New-SalesSheet $book
    $table = $sheet.ListObjects.Add(1, $sheet.Range('A4:E5'), $missing, 1)
    $table.Name = 'Sales'
    $table.ShowTotals = $true
    $table.ListColumns.Item(5).DataBodyRange.Formula = '=[@Qty]*[@Price]'
    $table.ListColumns.Item(3).TotalsCalculation = 1
    $table.ListColumns.Item(5).TotalsCalculation = 1
    $sheet.Range('B2').Formula = '=SUM(Sales[Amount])'
    $sheet.Range('A9').Value2 = 'Note below'
    $sheet.Range('B9').Formula = '=Sales[[#Totals],[Amount]]+1'
    $summary = Add-Summary $book $sheet
    $summary.Range('A1').Formula = '=SUM(Sales[Amount])'
    $summary.Range('A2').Formula = "=SUM('Sales Data'!E:E)"
    $summary.Range('A3').Formula = '=ROWS(Sales[Amount])'
    Save-Template $book 'table.xlsx'

    $book = $excel.Workbooks.Add()
    $sheet = New-SalesSheet $book
    Add-Markers $sheet
    $sheet.Range('E5').Formula = '=C5*D5'
    $sheet.Range('A6').Value2 = 'Total'
    $sheet.Range('E6').Formula = '=SUM(E5:E5)'
    $chartObject = $sheet.ChartObjects().Add(400, 150, 300, 200)
    $chartObject.Chart.ChartType = 51
    $chartObject.Chart.SetSourceData($sheet.Range('C4:C5'))
    $pairObject = $sheet.ChartObjects().Add(400, 400, 300, 200)
    $pairObject.Chart.ChartType = 51
    $series = $pairObject.Chart.SeriesCollection().NewSeries()
    $series.Name = 'Amount'
    $series.Values = $sheet.Range('E5')
    $series.XValues = $sheet.Range('B5')
    $summary = Add-Summary $book $sheet
    $summary.Range('A1').Value2 = 'Quantity'
    $summary.Range('B1').Formula = "=SUM('Sales Data'!C5:C5)"
    $summary.Range('A2').Value2 = 'Amount'
    $summary.Range('B2').Formula = "='Sales Data'!E6"
    $summaryChart = $summary.ChartObjects().Add(200, 20, 300, 200)
    $summaryChart.Chart.ChartType = 4
    $summaryChart.Chart.SetSourceData($sheet.Range('E4:E5'))
    Save-Template $book 'chart.xlsx'

    $book = $excel.Workbooks.Add()
    $sheet = New-SalesSheet $book
    Add-Markers $sheet
    $sheet.Range('E5').Formula = '=C5*D5'
    $sheet.Range('A6').Value2 = 'Total'
    $sheet.Range('E6').Formula = '=SUM(E5:E5)'
    $sheet.Range('H8').Value2 = 'red'
    $sheet.Range('H9').Value2 = 'green'
    $sheet.Range('H10').Value2 = 'blue'
    $null = $sheet.Range('A5:E5').FormatConditions.Add(2, 0, '=$C5>$C$6')
    $null = $sheet.Range('E5').FormatConditions.AddColorScale(2)
    $sheet.Range('C5').Validation.Add(1, 1, 7, '0')
    $sheet.Range('B5').Validation.Add(3, 1, 1, '=$H$8:$H$10')
    Save-Template $book 'cfdv.xlsx'

    $book = $excel.Workbooks.Add()
    $sheet = New-SalesSheet $book
    Add-Markers $sheet
    $sheet.Range('E5').Formula = '=C5*D5'
    $sheet.Range('A6').Value2 = 'Total'
    $sheet.Range('E6').Formula = '=SUM(E5:E5)'
    $book.Names.Add('Amounts', "='Sales Data'!`$E`$5:`$E`$5") | Out-Null
    $book.Names.Add('GrandTotal', "='Sales Data'!`$E`$6") | Out-Null
    $book.Names.Add('Header', "='Sales Data'!`$A`$4:`$E`$4") | Out-Null
    $book.Names.Add('FirstRow', "='Sales Data'!`$A`$5:`$E`$5") | Out-Null
    $sheet.Names.Add('LocalTotal', "='Sales Data'!`$E`$6") | Out-Null
    $sheet.Range('B2').Formula = '=SUM(Amounts)'
    $sheet.Range('A8').Value2 = 'Average'
    $sheet.Range('B8').Formula = '=AVERAGE(Amounts)+LocalTotal*0'
    $summary = Add-Summary $book $sheet
    $summary.Range('A1').Formula = '=GrandTotal'
    $summary.Range('A2').Formula = '=SUM(Amounts)'
    $summary.Range('A3').Formula = '=ROWS(FirstRow)'
    Save-Template $book 'names.xlsx'
} finally {
    $excel.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
Write-Output "saved to $directory"
