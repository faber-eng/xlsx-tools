import { createXlsxWriter, formula, link } from '../../index'
import { keysetPages, loadTable, Transaction } from '../shared/fake-db'
import { outputPath } from '../shared/output-path'

async function main(): Promise<void> {
    const file = outputPath('08-formulas-links-lists.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'Transactions' })

    try {
        const columns = [
            { key: 'id', header: 'ID', type: 'number' as const, format: '0' },
            { key: 'description', header: 'Description' },
            { key: 'amount', header: 'Amount', type: 'number' as const, format: '#,##0.00' },
            { key: 'status', header: 'Status', list: ['posted', 'pending', 'failed'] },
            { key: 'receipt', header: 'Receipt' }
        ]

        let lastRow = 1
        const table = loadTable<Transaction>('transactions')
        for await (const page of keysetPages(table, 10)) {
            const objects: Record<string, unknown>[] = []
            for (const transaction of page) {
                objects.push({
                    id: transaction.id,
                    description: transaction.description,
                    amount: transaction.amount,
                    status: transaction.status,
                    receipt: link(`https://example.com/receipts/${transaction.id}`, 'Open')
                })
            }
            await writer.writeObjects(objects, columns)
            lastRow += objects.length
        }

        await writer.writeObjects([{
            description: 'Total',
            amount: formula(`SUM(C2:C${lastRow})`)
        }], columns)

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
