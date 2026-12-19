import { createXlsxWriter } from '../../index'
import { outputPath } from '../shared/output-path'

const sales = [
    { month: 'Jan', north: 120, south: 95, west: 70 },
    { month: 'Feb', north: 135, south: 100, west: 82 },
    { month: 'Mar', north: 150, south: 110, west: 90 },
    { month: 'Apr', north: 142, south: 125, west: 96 },
    { month: 'May', north: 160, south: 130, west: 104 },
    { month: 'Jun', north: 175, south: 138, west: 118 }
]

async function main(): Promise<void> {
    const file = outputPath('14-sales-charts.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'Sales', columnWidths: [10, 12, 12, 12] })

    try {
        await writer.writeObjects(sales, [
            { key: 'month', header: 'Month' },
            { key: 'north', header: 'North', type: 'number', format: '#,##0' },
            { key: 'south', header: 'South', type: 'number', format: '#,##0' },
            { key: 'west', header: 'West', type: 'number', format: '#,##0' }
        ])

        await writer.addSheet('Summary', { position: 0, columnWidths: [28] })
        await writer.writeRows([{ cells: [{ value: 'Sales by region, January to June' }] }])

        await writer.addChart({
            type: 'column',
            cell: 'A3',
            dataSheet: 'Sales',
            categories: 'A',
            series: [{ values: 'B' }, { values: 'C' }, { values: 'D' }],
            title: 'Monthly sales by region',
            yAxisTitle: 'Units',
            numberFormat: '#,##0',
            legend: 'bottom'
        })

        await writer.addChart({
            type: 'pie',
            cell: 'K3',
            dataSheet: 'Sales',
            categories: 'B1:D1',
            series: [{ values: 'B7:D7', name: 'June' }],
            title: 'Share of June sales',
            dataLabels: 'percent'
        })

        const result = await writer.end()
        console.log(`Wrote ${result.rows} rows in ${result.sheets.length} sheets to ${file}`)
    } catch (error) {
        await writer.abort(error as Error)
        throw error
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
