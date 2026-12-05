import { createXlsxWriter, html } from '../../index'
import { keysetPages, loadTable, Transaction } from '../shared/fake-db'
import { outputPath } from '../shared/output-path'

async function main(): Promise<void> {
    const file = outputPath('07-numbers-and-dates.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'Transactions' })

    try {
        await writer.writeHeader(html`
            <tr style="background-color:#343a40; color:#ffffff; font-weight:bold">
                <th data-type="number" data-format="0">ID</th>
                <th data-type="date" data-format="dd mmm yyyy">Booked at</th>
                <th>Description</th>
                <th data-type="number" data-format="&quot;Rp&quot; #,##0.00">Amount</th>
                <th data-type="boolean">Posted</th>
            </tr>`)

        let total = 0
        const table = loadTable<Transaction>('transactions')
        for await (const page of keysetPages(table, 10)) {
            let rowsHtml = ''
            for (const transaction of page) {
                const amountColor = transaction.amount < 0 ? '#c82333' : '#000000'
                rowsHtml += html`
                    <tr>
                        <td>${transaction.id}</td>
                        <td>${transaction.booked_at}</td>
                        <td class="text-left">${transaction.description}</td>
                        <td class="text-right" style="color:${amountColor}">${transaction.amount}</td>
                        <td>${transaction.status === 'posted' ? 'yes' : 'no'}</td>
                    </tr>`
                total += transaction.amount
            }
            await writer.writeChunk(rowsHtml)
        }

        await writer.writeChunk(html`
            <tr style="font-weight:bold">
                <td></td><td></td><td class="text-left">Total</td>
                <td class="text-right">${total.toFixed(2)}</td><td></td>
            </tr>`)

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
