import * as fs from 'fs'
import * as path from 'path'
import { ReadRow, readRows } from '../../index'
import { outputPath } from '../shared/output-path'

const BATCH_SIZE = 8
const limits = { maxSourceBytes: 10_000_000, maxUncompressedBytes: 50_000_000, maxCells: 1_000_000, maxTextChars: 20_000_000 }

interface StockRecord {
    sku: string
    name: string
    quantity: number
    price: number
    received_on: string
}

const fieldOfHeader: Record<string, keyof StockRecord> = {
    SKU: 'sku',
    Product: 'name',
    Quantity: 'quantity',
    Price: 'price',
    Received: 'received_on'
}

class RowError extends Error {
    constructor(readonly row: number, message: string) {
        super(`row ${row}: ${message}`)
    }
}

function toRecord(object: Record<string, unknown>, row: number): StockRecord {
    const values: Record<string, unknown> = {}
    for (const header of Object.keys(fieldOfHeader)) {
        if (!(header in object)) throw new RowError(row, `the column ${header} is missing`)
        values[fieldOfHeader[header]] = object[header]
    }
    if (typeof values.sku !== 'string' || values.sku === '') throw new RowError(row, 'SKU must be text')
    if (typeof values.name !== 'string' || values.name === '') throw new RowError(row, 'Product must be text')
    const quantity = values.quantity
    if (typeof quantity !== 'number' || !Number.isInteger(quantity) || quantity < 0) {
        throw new RowError(row, `Quantity must be a whole number, not ${JSON.stringify(quantity)}`)
    }
    const price = values.price
    if (typeof price !== 'number' || price < 0) {
        throw new RowError(row, `Price must be a number, not ${JSON.stringify(price)}`)
    }
    const received = values.received_on
    if (!(received instanceof Date)) throw new RowError(row, 'Received must be a date')
    return { sku: values.sku, name: values.name, quantity, price, received_on: received.toISOString().slice(0, 10) }
}

/** A table in memory. Replace it with a transaction on your database. */
class StockTable {
    readonly records: StockRecord[] = []
    readonly batchSizes: number[] = []

    insertBatch(batch: StockRecord[]): void {
        for (const record of batch) this.records.push(record)
        this.batchSizes.push(batch.length)
    }
}

function hasValue(row: ReadRow): boolean {
    for (const value of row.values) {
        if (value !== null) return true
    }
    return false
}

function objectOfRow(header: string[], row: ReadRow): Record<string, unknown> {
    const object: Record<string, unknown> = {}
    for (let index = 0; index < header.length; index++) {
        object[header[index]] = index < row.values.length ? row.values[index] : null
    }
    return object
}

async function importStock(table: StockTable, file: string): Promise<number> {
    let batch: StockRecord[] = []
    let inserted = 0
    let header: string[] | undefined
    for await (const row of readRows(file, { dateTimeZone: 'utc', ...limits })) {
        if (!hasValue(row)) continue
        if (header === undefined) {
            header = []
            for (const value of row.values) header.push(String(value ?? ''))
            continue
        }
        batch.push(toRecord(objectOfRow(header, row), row.number))
        if (batch.length === BATCH_SIZE) {
            table.insertBatch(batch)
            inserted += batch.length
            batch = []
        }
    }
    if (batch.length > 0) {
        table.insertBatch(batch)
        inserted += batch.length
    }
    return inserted
}

async function main(): Promise<void> {
    const table = new StockTable()
    const report: Record<string, unknown> = {}

    report.inserted = await importStock(table, path.join(__dirname, 'input', 'stock.xlsx'))
    report.batchSizes = table.batchSizes
    report.firstRecords = table.records.slice(0, 3)

    const rowsBefore = table.records.length
    try {
        await importStock(table, path.join(__dirname, 'input', 'stock-bad.xlsx'))
    } catch (error) {
        if (!(error instanceof RowError)) throw error
        report.error = error.message
    }
    report.rowsInTable = table.records.length
    report.rowsAddedByBadFile = table.records.length - rowsBefore

    const file = outputPath('19-import-result.json')
    fs.writeFileSync(file, JSON.stringify(report, null, 2) + '\n')
    console.log(`Wrote ${file}`)
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
