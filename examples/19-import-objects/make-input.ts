import * as path from 'path'
import { createXlsxWriter } from '../../index'

const columns = [
    { key: 'sku', header: 'SKU' },
    { key: 'product', header: 'Product' },
    { key: 'quantity', header: 'Quantity', type: 'number' as const },
    { key: 'price', header: 'Price', type: 'number' as const, format: '#,##0.00' },
    { key: 'received', header: 'Received', type: 'date' as const, format: 'yyyy-mm-dd' }
]

async function writeFile(name: string, rows: Record<string, unknown>[]): Promise<void> {
    const writer = createXlsxWriter(path.join(__dirname, 'input', name), { sheetName: 'Stock', dateTimeZone: 'utc' })
    await writer.writeObjects(rows, columns)
    await writer.end()
}

async function main(): Promise<void> {
    const stock: Record<string, unknown>[] = []
    for (let index = 1; index <= 20; index++) {
        stock.push({
            sku: `SKU-${String(index).padStart(5, '0')}`,
            product: `Product ${index}`,
            quantity: index % 9,
            price: Math.round(index * 3.17 * 100) / 100,
            received: new Date(Date.UTC(2026, 0, 1 + index * 7))
        })
    }
    await writeFile('stock.xlsx', stock)

    const bad = stock.slice(0, 5)
    bad[3] = { ...bad[3], quantity: 'twelve' }
    await writeFile('stock-bad.xlsx', bad)
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
