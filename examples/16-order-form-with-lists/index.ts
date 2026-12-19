import { createXlsxWriter, formula, link } from '../../index'
import { outputPath } from '../shared/output-path'

const orders = [
    { number: 'SO-1001', customer: 'Nusa Trading', status: 'Open', amount: 3597 },
    { number: 'SO-1002', customer: 'Kopi Hijau', status: 'Shipped', amount: 648.5 },
    { number: 'SO-1003', customer: 'Laut Biru', status: 'Open', amount: 1113.5 },
    { number: 'SO-1004', customer: 'Sinar Mas Kecil', status: 'Cancelled', amount: 1319.4 },
    { number: 'SO-1005', customer: 'Tani Makmur', status: 'Shipped', amount: 275 }
]

const columns = [
    { key: 'number', header: 'Order', style: { fontWeight: 'bold' as const } },
    { key: 'customer', header: 'Customer' },
    { key: 'status', header: 'Status', list: ['Open', 'Shipped', 'Cancelled'] },
    { key: 'amount', header: 'Amount', type: 'number' as const, format: '#,##0.00' },
    { key: 'page', header: 'Order page' }
]

const PAGE_SIZE = 2

async function main(): Promise<void> {
    const file = outputPath('16-order-form.xlsx')
    const writer = createXlsxWriter(file, {
        sheetName: 'Orders',
        columnWidths: [12, 20, 12, 14, 14],
        freezeRows: 1,
        autoFilter: true
    })

    try {
        let total = 0
        for (let start = 0; start < orders.length; start += PAGE_SIZE) {
            const objects: Record<string, unknown>[] = []
            const end = Math.min(start + PAGE_SIZE, orders.length)
            for (let index = start; index < end; index++) {
                const order = orders[index]
                total += order.amount
                objects.push({
                    number: order.number,
                    customer: order.customer,
                    status: order.status,
                    amount: order.amount,
                    page: link(`https://example.com/orders/${order.number}`, 'Open')
                })
            }
            await writer.writeObjects(objects, columns)
        }

        const firstDataRow = 2
        const lastDataRow = writer.rowCount
        await writer.writeObjects(
            [{ customer: 'Total', amount: formula(`SUM(D${firstDataRow}:D${lastDataRow})`, total) }],
            columns
        )

        const result = await writer.end()
        console.log(`Wrote ${result.rows} rows to ${file}`)
    } catch (error) {
        await writer.abort(error as Error)
        throw error
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
