import { createXlsxWriter, html } from '../../index'
import { keysetPages, loadTable, Transaction } from '../shared/fake-db'
import { outputPath } from '../shared/output-path'

const statusColors: Record<Transaction['status'], string> = {
    posted: '#1e7e34',
    pending: '#b8860b',
    failed: '#c82333'
}

async function main(): Promise<void> {
    const file = outputPath('01-flat-table.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'Transactions' })

    try {
        await writer.writeHeader(html`
            <tr style="background-color:#343a40; color:#ffffff; font-weight:bold">
                <th>ID</th><th>Booked at</th><th>Description</th><th>Amount</th><th>Currency</th><th>Status</th>
            </tr>`)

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
                        <td class="text-right" style="color:${amountColor}">${transaction.amount.toFixed(2)}</td>
                        <td>${transaction.currency}</td>
                        <td style="color:${statusColors[transaction.status]}">${transaction.status}</td>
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
