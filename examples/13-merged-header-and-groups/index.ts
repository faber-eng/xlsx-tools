import { HtmlFragment, createXlsxWriter, html } from '../../index'
import { outputPath } from '../shared/output-path'

interface OrderLine {
    orderNumber: string
    customer: string
    orderedAt: string
    product: string
    quantity: number
    unitPrice: number
}

const lines: OrderLine[] = [
    { orderNumber: 'SO-1001', customer: 'Nusa Trading', orderedAt: '2026-12-01', product: 'Laptop', quantity: 2, unitPrice: 1299.5 },
    { orderNumber: 'SO-1001', customer: 'Nusa Trading', orderedAt: '2026-12-01', product: 'Dock', quantity: 2, unitPrice: 149 },
    { orderNumber: 'SO-1001', customer: 'Nusa Trading', orderedAt: '2026-12-01', product: 'Monitor', quantity: 4, unitPrice: 299 },
    { orderNumber: 'SO-1002', customer: 'Kopi Hijau', orderedAt: '2026-12-02', product: 'Keyboard', quantity: 10, unitPrice: 45 },
    { orderNumber: 'SO-1002', customer: 'Kopi Hijau', orderedAt: '2026-12-02', product: 'Mouse', quantity: 10, unitPrice: 19.9 },
    { orderNumber: 'SO-1003', customer: 'Laut Biru', orderedAt: '2026-12-04', product: 'Monitor', quantity: 1, unitPrice: 299 },
    { orderNumber: 'SO-1003', customer: 'Laut Biru', orderedAt: '2026-12-04', product: 'Cable', quantity: 5, unitPrice: 7.5 },
    { orderNumber: 'SO-1003', customer: 'Laut Biru', orderedAt: '2026-12-04', product: 'Dock', quantity: 1, unitPrice: 149 },
    { orderNumber: 'SO-1004', customer: 'Sinar Mas Kecil', orderedAt: '2026-12-07', product: 'Laptop', quantity: 1, unitPrice: 1299.5 },
    { orderNumber: 'SO-1004', customer: 'Sinar Mas Kecil', orderedAt: '2026-12-07', product: 'Mouse', quantity: 1, unitPrice: 19.9 }
]

const PAGE_SIZE = 4
const headerStyle = 'background-color:#1f4e79; color:#ffffff; font-weight:bold'

function countLines(orderNumber: string): number {
    let count = 0
    for (const line of lines) {
        if (line.orderNumber === orderNumber) count++
    }
    return count
}

async function main(): Promise<void> {
    const file = outputPath('13-orders.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'Orders', columnWidths: [12, 18, 14, 14, 10, 12] })

    try {
        await writer.writeHeader(html`
            <tr><th colspan="6" style="font-size:16px; font-weight:bold">Orders, December 2026</th></tr>
            <tr>
                <th rowspan="2" style="${headerStyle}">Order</th>
                <th rowspan="2" style="${headerStyle}">Customer</th>
                <th rowspan="2" style="${headerStyle}">Ordered at</th>
                <th colspan="3" style="${headerStyle}">Line</th>
            </tr>
            <tr>
                <th style="${headerStyle}">Product</th>
                <th data-type="number" data-format="#,##0" style="${headerStyle}">Quantity</th>
                <th data-type="number" data-format="#,##0.00" style="${headerStyle}">Unit price</th>
            </tr>`)

        let currentOrder = ''
        for (let start = 0; start < lines.length; start += PAGE_SIZE) {
            const rows: HtmlFragment[] = []
            const end = Math.min(start + PAGE_SIZE, lines.length)
            for (let index = start; index < end; index++) {
                const line = lines[index]
                let orderCells: HtmlFragment = html``
                if (line.orderNumber !== currentOrder) {
                    currentOrder = line.orderNumber
                    const span = countLines(line.orderNumber)
                    orderCells = html`
                        <td rowspan="${span}" style="font-weight:bold">${line.orderNumber}</td>
                        <td rowspan="${span}">${line.customer}</td>
                        <td rowspan="${span}">${line.orderedAt}</td>`
                }
                rows.push(html`
                    <tr>
                        ${orderCells}
                        <td>${line.product}</td>
                        <td>${line.quantity}</td>
                        <td class="text-right">${line.unitPrice}</td>
                    </tr>`)
            }
            await writer.writeChunk(html`${rows}`)
        }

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
