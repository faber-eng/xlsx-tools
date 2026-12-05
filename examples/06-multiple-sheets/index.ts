import { createXlsxWriter, html } from '../../index'
import { keysetPages, loadTable, Transaction } from '../shared/fake-db'
import { outputPath } from '../shared/output-path'

const ROWS_PER_SHEET = 16

const transactionHeader = html`
    <tr style="background-color:#343a40; color:#ffffff; font-weight:bold">
        <th>ID</th><th>Booked at</th><th>Description</th><th>Amount</th><th>Status</th>
    </tr>`

interface StatusTotal {
    count: number
    amount: number
}

async function main(): Promise<void> {
    const file = outputPath('06-multiple-sheets.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'Transactions 1', maxRows: ROWS_PER_SHEET })

    try {
        await writer.writeHeader(transactionHeader)
        const totals = new Map<string, StatusTotal>()
        let sheetNumber = 1

        const table = loadTable<Transaction>('transactions')
        for await (const page of keysetPages(table, 10)) {
            for (const transaction of page) {
                if (writer.remainingRows < 1) {
                    sheetNumber++
                    await writer.addSheet(`Transactions ${sheetNumber}`)
                    await writer.writeHeader(transactionHeader)
                }
                await writer.writeChunk(html`
                    <tr>
                        <td>${transaction.id}</td>
                        <td>${transaction.booked_at}</td>
                        <td class="text-left">${transaction.description}</td>
                        <td class="text-right">${transaction.amount.toFixed(2)}</td>
                        <td>${transaction.status}</td>
                    </tr>`)

                const total = totals.get(transaction.status) ?? { count: 0, amount: 0 }
                total.count++
                total.amount += transaction.amount
                totals.set(transaction.status, total)
            }
        }

        await writer.addSheet('Summary', { position: 0 })
        await writer.writeHeader(html`
            <tr><th colspan="3" style="font-size:16px; font-weight:bold">Transactions by status</th></tr>
            <tr style="background-color:#343a40; color:#ffffff; font-weight:bold">
                <th>Status</th><th>Count</th><th>Amount</th>
            </tr>`)
        let summaryHtml = ''
        for (const [status, total] of totals) {
            summaryHtml += html`<tr><td>${status}</td><td>${total.count}</td><td class="text-right">${total.amount.toFixed(2)}</td></tr>`
        }
        await writer.writeChunk(summaryHtml)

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
