import { createXlsxWriter, openWorkbook, readObjects, readRows } from '../../index'
import { outputPath } from '../shared/output-path'

const ROW_COUNT = 100000

async function writeFile(file: string): Promise<void> {
    const writer = createXlsxWriter(file, { sheetName: 'Orders' })
    const columns = [
        { key: 'id', header: 'ID', type: 'number' as const, format: '0' },
        { key: 'customer', header: 'Customer' },
        { key: 'amount', header: 'Amount', type: 'number' as const, format: '#,##0.00' },
        { key: 'ordered', header: 'Ordered', type: 'date' as const }
    ]
    try {
        for (let start = 0; start < ROW_COUNT; start += 1000) {
            const page: Record<string, unknown>[] = []
            for (let id = start + 1; id <= Math.min(start + 1000, ROW_COUNT); id++) {
                page.push({ id, customer: `Customer ${id}`, amount: (id * 13.37) % 10000, ordered: new Date(2024, 0, 1 + (id % 365)) })
            }
            await writer.writeObjects(page, columns)
        }
        await writer.end()
    } catch (error) {
        await writer.abort(error as Error)
        throw error
    }
}

async function main(): Promise<void> {
    const file = outputPath('09-read-rows.xlsx')
    await writeFile(file)

    let rows = 0
    let total = 0
    for await (const row of readRows(file, { sheet: 'Orders' })) {
        if (row.number === 1) continue
        rows++
        total += row.values[2] as number
    }
    console.log(`readRows: ${rows} rows, total ${total.toFixed(2)}`)

    let largest = 0
    let firstOrder: Date | null = null
    for await (const order of readObjects(file)) {
        if ((order.Amount as number) > largest) largest = order.Amount as number
        if (firstOrder === null) firstOrder = order.Ordered as Date
    }
    console.log(`readObjects: largest amount ${largest.toFixed(2)}, first order ${firstOrder?.toISOString()}`)

    const workbook = await openWorkbook(file)
    try {
        for (const sheet of workbook.sheets) console.log(`sheet ${sheet.index}: ${sheet.name} (${sheet.state})`)
        let count = 0
        for await (const _row of workbook.rows(0)) {
            if (++count === 5) break
        }
        console.log(`read ${count} rows, then stopped with break`)
    } finally {
        await workbook.close()
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
