import { createXlsxWriter, html } from '../../index'
import { generatedTransactionPages } from '../shared/fake-db'
import { outputPath } from '../shared/output-path'

const totalRows = Number(process.argv[2] ?? 1000000)
const pageSize = 10000

async function main(): Promise<void> {
    const file = outputPath('04-large-export.xlsx')
    const writer = createXlsxWriter(file, {
        sheetName: 'Transactions',
        expectedRows: totalRows,
        logger: message => console.log(message)
    })
    const startedAt = Date.now()
    let peakRssMB = 0

    try {
        await writer.writeHeader(html`
            <tr style="background-color:#343a40; color:#ffffff; font-weight:bold">
                <th>ID</th><th>Booked at</th><th>Description</th><th>Amount</th><th>Status</th>
            </tr>`)

        for await (const page of generatedTransactionPages(totalRows, pageSize)) {
            let rowsHtml = ''
            for (const transaction of page) {
                const amountColor = transaction.amount < 0 ? '#c82333' : '#000000'
                rowsHtml += html`<tr><td>${transaction.id}</td><td>${transaction.booked_at}</td><td>${transaction.description}</td><td style="color:${amountColor}">${transaction.amount}</td><td>${transaction.status}</td></tr>`
            }
            await writer.writeChunk(rowsHtml)
            peakRssMB = Math.max(peakRssMB, process.memoryUsage().rss / 1048576)
        }

        const result = await writer.end()
        const seconds = (Date.now() - startedAt) / 1000
        console.log(`Wrote ${result.rows} rows to ${file} in ${seconds.toFixed(1)} s. Peak RSS: ${Math.round(peakRssMB)} MB.`)
    } catch (error) {
        await writer.abort(error as Error)
        throw error
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
