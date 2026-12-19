import { createXlsxWriter } from '../../index'
import { outputPath } from '../shared/output-path'

const MAX_ROWS = 11
const ORDER_COUNT = 25

async function main(): Promise<void> {
    const orders: { id: number, customer: string, total: number }[] = []
    for (let id = 1; id <= ORDER_COUNT; id++) {
        orders.push({ id, customer: `Customer ${(id % 7) + 1}`, total: id * 12.5 })
    }

    const columns = [
        { key: 'id', header: 'ID', type: 'number' as const, format: '0' },
        { key: 'customer', header: 'Customer' },
        { key: 'total', header: 'Total', type: 'number' as const, format: '#,##0.00' }
    ]

    const dataRowsPerSheet = MAX_ROWS - 1
    const file = outputPath('17-orders.xlsx')
    const writer = createXlsxWriter(file, {
        sheetName: 'Orders 1',
        maxRows: MAX_ROWS,
        expectedRows: Math.min(dataRowsPerSheet, orders.length)
    })

    try {
        let written = 0
        let sheetNumber = 1
        while (written < orders.length) {
            if (written > 0) {
                sheetNumber++
                await writer.addSheet(`Orders ${sheetNumber}`, {
                    expectedRows: Math.min(dataRowsPerSheet, orders.length - written)
                })
            }
            const take = Math.min(writer.remainingRows - 1, orders.length - written)
            await writer.writeObjects(orders.slice(written, written + take), columns)
            written += take
        }
        const result = await writer.end()
        for (const sheet of result.sheets) console.log(`${sheet.name}: ${sheet.rows} rows`)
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
