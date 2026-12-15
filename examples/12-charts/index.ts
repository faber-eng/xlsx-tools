import { createXlsxWriter } from '../../index'
import { keysetPages, loadTable, RegionSales } from '../shared/fake-db'
import { outputPath } from '../shared/output-path'

async function main(): Promise<void> {
    const file = outputPath('12-charts.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'Sales' })

    try {
        const columns = [
            { key: 'branch', header: 'Branch' },
            { key: 'q1', header: 'Q1', type: 'number' as const, format: '#,##0' },
            { key: 'q2', header: 'Q2', type: 'number' as const, format: '#,##0' },
            { key: 'q3', header: 'Q3', type: 'number' as const, format: '#,##0' },
            { key: 'q4', header: 'Q4', type: 'number' as const, format: '#,##0' }
        ]

        const table = loadTable<RegionSales>('sales-by-region')
        for await (const page of keysetPages(table, 10)) {
            const objects: Record<string, unknown>[] = []
            for (const sale of page) objects.push({ branch: sale.branch, q1: sale.q1, q2: sale.q2, q3: sale.q3, q4: sale.q4 })
            await writer.writeObjects(objects, columns)
        }

        await writer.addChart({
            type: 'column',
            cell: 'G2',
            categories: 'A',
            series: [{ values: { key: 'q1' } }, { values: { key: 'q2' } }],
            title: 'Sales by branch',
            yAxisTitle: 'Amount',
            numberFormat: '#,##0'
        })

        await writer.addSheet('Summary', { position: 0 })
        await writer.writeRows([{ cells: [{ value: 'Sales summary' }] }])
        await writer.addChart({
            type: 'line',
            cell: 'A3',
            dataSheet: 'Sales',
            categories: 'A',
            series: [{ values: 'B', color: '#1F77B4' }, { values: 'E', color: '#2CA02C' }],
            title: 'First and last quarter',
            legend: 'bottom'
        })
        await writer.addChart({
            type: 'pie',
            cell: 'K3',
            dataSheet: 'Sales',
            categories: 'A',
            series: [{ values: 'C' }],
            dataLabels: 'percent',
            title: 'Q2 share'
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
