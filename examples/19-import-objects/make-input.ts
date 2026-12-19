import * as path from 'path'
import { CellInput, RowInput, createXlsxWriter } from '../../index'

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

async function writeBadFile(name: string, stock: Record<string, unknown>[]): Promise<void> {
    const writer = createXlsxWriter(path.join(__dirname, 'input', name), { sheetName: 'Stock', dateTimeZone: 'utc' })
    const header = []
    for (const column of columns) header.push({ value: column.header, type: column.type })
    const rows: RowInput[] = [{ header: true, cells: header }]
    for (let index = 0; index < stock.length; index++) {
        const item = stock[index]
        const quantity = index === 4 ? 'twelve' : item.quantity
        const cells: CellInput[] = [
            { value: item.sku as string },
            { value: item.product as string },
            { value: quantity as number },
            { value: item.price as number, style: { numberFormat: '#,##0.00' } },
            { value: item.received as Date, type: 'date', style: { numberFormat: 'yyyy-mm-dd' } }
        ]
        rows.push({ cells, skipRows: index === 2 ? 1 : 0 })
    }
    await writer.writeRows(rows)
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

    await writeBadFile('stock-bad.xlsx', stock.slice(0, 5))
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
