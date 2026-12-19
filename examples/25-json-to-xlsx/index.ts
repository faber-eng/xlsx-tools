import * as fs from 'fs'
import * as path from 'path'
import { ConvertError, JsonToXlsxOptions, jsonToXlsx } from '../../index'
import { outputPath } from '../shared/output-path'

const orderColumns = [
    { key: 'id', header: 'Order', type: 'number' as const },
    { key: 'customer', header: 'Customer' },
    { key: 'placed', header: 'Placed', type: 'datetime' as const, format: 'yyyy-mm-dd hh:mm' },
    { key: 'total', header: 'Total', type: 'number' as const, format: '#,##0.00' },
    { key: 'paid', header: 'Paid', type: 'boolean' as const }
]

const LEVELS = 70

async function tryConvert(label: string, source: string | Buffer, options: JsonToXlsxOptions, errors: Record<string, unknown>): Promise<void> {
    try {
        await jsonToXlsx(source, outputPath('25-rejected.xlsx'), options)
        errors[label] = 'no error'
    } catch (error) {
        if (!(error instanceof ConvertError)) throw error
        errors[label] = { code: error.code, record: error.record, message: error.message }
        console.log(`${label}: ${error.code}, object ${error.record}`)
    }
}

async function main(): Promise<void> {
    const fromArray = await jsonToXlsx(path.join(__dirname, 'input', 'orders.json'), outputPath('25-orders.xlsx'), {
        sheetName: 'Orders',
        dateTimeZone: 'utc',
        objectColumns: orderColumns
    })
    console.log(`orders.json: ${fromArray.rows} rows`)

    const eventsFile = path.join(__dirname, 'input', 'events.ndjson')
    const fromLines = await jsonToXlsx(eventsFile, outputPath('25-events.xlsx'), {
        format: 'ndjson',
        sheetName: 'Events',
        dateTimeZone: 'utc',
        extraKeys: 'ignore',
        types: true
    })
    console.log(`events.ndjson: ${fromLines.rows} rows`)

    const errors: Record<string, unknown> = {}
    await tryConvert('events without extraKeys', eventsFile, { format: 'ndjson' }, errors)
    const tooDeep = `[{"id":1,"data":${'{"a":'.repeat(LEVELS)}1${'}'.repeat(LEVELS)}}]`
    await tryConvert('nested 70 levels', Buffer.from(tooDeep), {}, errors)
    fs.writeFileSync(outputPath('25-errors.json'), JSON.stringify(errors, null, 2) + '\n')
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
