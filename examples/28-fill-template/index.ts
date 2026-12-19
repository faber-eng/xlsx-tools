import * as path from 'path'
import { TemplateError, openTemplate } from '../../index'
import { keysetPages, loadTable, Order } from '../shared/fake-db'
import { outputPath } from '../shared/output-path'

async function main(): Promise<void> {
    const template = await openTemplate(path.join(__dirname, 'input', 'template.xlsx'))
    const file = outputPath('28-invoice.xlsx')
    const writer = template.createWriter(file, {
        values: { customer: 'CV Maju Bersama', number: 'INV-2026-0001', date: new Date(Date.UTC(2026, 11, 1)) },
        dateTimeZone: 'utc'
    })

    try {
        const table = loadTable<Order>('orders')
        for await (const page of keysetPages(table, 10)) {
            const lines: Record<string, unknown>[] = []
            for (const order of page) lines.push({ item: order.product, quantity: order.quantity, price: order.unit_price })
            await writer.writeObjects(lines)
        }
        const result = await writer.end()
        console.log(`Wrote ${result.rows} lines to ${file}. The rows below the lines moved down by ${result.lastRow - result.firstRow}.`)
    } catch (error) {
        await writer.abort(error as Error)
        if (error instanceof TemplateError) console.error(`${error.code}: ${error.message}`)
        throw error
    } finally {
        await template.close()
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
