import { createXlsxWriter, image } from '../../index'
import { keysetPages, loadTable, Transaction } from '../shared/fake-db'
import { solidPng } from '../shared/make-png'
import { outputPath } from '../shared/output-path'

async function main(): Promise<void> {
    const file = outputPath('11-images.xlsx')
    const writer = createXlsxWriter(file, { columnWidths: [8, 36, 14, 10, 10] })

    try {
        const statusIcons: Record<string, Buffer> = {
            posted: solidPng(16, 16, 46, 160, 67),
            pending: solidPng(16, 16, 240, 173, 78),
            failed: solidPng(16, 16, 217, 83, 79)
        }
        await writer.addSheet('Transactions')
        await writer.addImage(solidPng(120, 40, 0, 123, 255), { cell: 'G1', alt: 'Company logo' })

        const columns = [
            { key: 'id', header: 'ID', type: 'number' as const, format: '0' },
            { key: 'description', header: 'Description' },
            { key: 'amount', header: 'Amount', type: 'number' as const, format: '#,##0.00' },
            { key: 'status', header: 'Status' },
            { key: 'icon', header: 'Icon' }
        ]

        const table = loadTable<Transaction>('transactions')
        for await (const page of keysetPages(table, 10)) {
            const objects: Record<string, unknown>[] = []
            for (const transaction of page) {
                objects.push({
                    id: transaction.id,
                    description: transaction.description,
                    amount: transaction.amount,
                    status: transaction.status,
                    icon: image(statusIcons[transaction.status] ?? statusIcons.pending, { alt: transaction.status })
                })
            }
            await writer.writeObjects(objects, columns)
        }

        const result = await writer.end()
        console.log(`Wrote ${result.rows} rows and ${result.images} pictures to ${file}`)
    } catch (error) {
        await writer.abort(error as Error)
        throw error
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
