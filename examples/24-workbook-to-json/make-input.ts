import * as path from 'path'
import { createXlsxWriter } from '../../index'

const orders = [
    { id: 1, customer: 'Acme', placed: new Date(Date.UTC(2026, 10, 3)), total: 1250.5, paid: true },
    { id: 2, customer: 'Birch Ltd', placed: new Date(Date.UTC(2026, 10, 7, 14, 30)), total: 89, paid: false },
    { id: 3, customer: null, placed: new Date(Date.UTC(2026, 10, 12)), total: null, paid: true }
]

const columns = [
    { key: 'id', type: 'number' as const },
    { key: 'customer' },
    { key: 'placed', type: 'datetime' as const, format: 'yyyy-mm-dd hh:mm' },
    { key: 'total', type: 'number' as const, format: '#,##0.00' },
    { key: 'paid', type: 'boolean' as const }
]

async function main(): Promise<void> {
    const writer = createXlsxWriter(path.join(__dirname, 'input', 'orders.xlsx'), { sheetName: 'Orders', dateTimeZone: 'utc' })
    const headerCells = []
    for (const column of columns) headerCells.push({ value: column.key })
    await writer.writeHeader([{ cells: [{ value: 'Orders, November 2026' }] }, { cells: headerCells }])
    await writer.writeObjects(orders, columns)
    await writer.end()
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
