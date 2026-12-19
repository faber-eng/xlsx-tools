import * as path from 'path'
import { createXlsxWriter } from '../../index'

async function main(): Promise<void> {
    const writer = createXlsxWriter(path.join(__dirname, 'input', 'workbook.xlsx'), { sheetName: 'Orders' })
    await writer.writeObjects([
        { order: 1001, customer: 'Acme', total: 250.5 },
        { order: 1002, customer: 'Borealis', total: 99 }
    ], [
        { key: 'order', header: 'Order', type: 'number' },
        { key: 'customer', header: 'Customer' },
        { key: 'total', header: 'Total', type: 'number' }
    ])
    await writer.addSheet('Customers')
    await writer.writeObjects([
        { customer: 'Acme', city: 'Surabaya' },
        { customer: 'Borealis', city: 'Bandung' }
    ], [{ key: 'customer', header: 'Customer' }, { key: 'city', header: 'City' }])
    await writer.addSheet('Archive', { state: 'hidden' })
    await writer.writeObjects([{ order: 900, reason: 'Cancelled' }], [
        { key: 'order', header: 'Order', type: 'number' },
        { key: 'reason', header: 'Reason' }
    ])
    await writer.end()
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
