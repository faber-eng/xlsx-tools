import { createXlsxWriter, html } from '../../index'
import { keysetPages, loadTable, Order } from '../shared/fake-db'
import { outputPath } from '../shared/output-path'

const headerStyle = 'background-color:#6f42c1; color:#ffffff; font-weight:bold'

async function main(): Promise<void> {
    const file = outputPath('03-grouped-rowspan.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'Orders' })

    try {
        await writer.writeHeader(html`
            <tr>
                <th style="${headerStyle}">Order</th>
                <th style="${headerStyle}">Customer</th>
                <th style="${headerStyle}">Ordered at</th>
                <th style="${headerStyle}">Product</th>
                <th style="${headerStyle}">Quantity</th>
                <th style="${headerStyle}">Unit price</th>
            </tr>`)

        const table = loadTable<Order>('orders')
        let currentOrderId = 0
        for await (const page of keysetPages(table, 5)) {
            let rowsHtml = ''
            for (const line of page) {
                let orderCells = html``
                if (line.order_id !== currentOrderId) {
                    currentOrderId = line.order_id
                    orderCells = html`
                        <td rowspan="${line.item_count}" style="background-color:#f3eefc; font-weight:bold">${line.order_number}</td>
                        <td rowspan="${line.item_count}" class="text-left">${line.customer}</td>
                        <td rowspan="${line.item_count}">${line.ordered_at}</td>`
                }
                rowsHtml += html`
                    <tr>
                        ${orderCells}
                        <td class="text-left">${line.product}</td>
                        <td>${line.quantity}</td>
                        <td class="text-right">${line.unit_price}</td>
                    </tr>`
            }
            await writer.writeChunk(rowsHtml)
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
