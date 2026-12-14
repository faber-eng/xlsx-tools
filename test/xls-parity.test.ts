import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as path from 'path'
import { openWorkbook } from '../index'
import type { ReadOptions, ReadRow } from '../index'

const fixtures = path.join(__dirname, 'fixtures', 'read')

async function readAll(file: string, options: ReadOptions): Promise<{ sheets: unknown, rows: Record<string, ReadRow[] | string> }> {
    const workbook = await openWorkbook(file)
    try {
        const rows: Record<string, ReadRow[] | string> = {}
        for (const sheet of workbook.sheets) {
            try {
                const sheetRows: ReadRow[] = []
                for await (const row of workbook.rows(sheet.index, options)) sheetRows.push(row)
                rows[sheet.name] = sheetRows
            } catch (error) {
                rows[sheet.name] = (error as { code: string }).code
            }
        }
        return { sheets: workbook.sheets, rows }
    } finally {
        await workbook.close()
    }
}

test('excel.xls and excel.xlsx give the same sheets and the same rows for each worksheet', async () => {
    for (const options of [{}, { blankRows: true }, { dates: false }, { dateTimeZone: 'utc' as const }]) {
        const legacy = await readAll(path.join(fixtures, 'excel.xls'), options)
        const modern = await readAll(path.join(fixtures, 'excel.xlsx'), options)
        assert.deepEqual(legacy, modern, JSON.stringify(options))
    }
    const legacy = await readAll(path.join(fixtures, 'excel.xls'), {})
    assert.equal(legacy.rows.ChartSheet, 'UNSUPPORTED')
    assert.equal(legacy.rows.VeryHidden !== 'UNSUPPORTED', true)
    const data = legacy.rows.Data as ReadRow[]
    assert.equal(data[data.length - 1].number, 65536)
    assert.equal((data[6].values as unknown[]).length, 256)
    assert.equal((data[7].values[0] as string).length, 20000)
    assert.equal((legacy.rows.Many as ReadRow[]).length, 5000)
})

test('excel-1904.xls and excel-1904.xlsx give the same dates', async () => {
    for (const options of [{}, { dateTimeZone: 'utc' as const }]) {
        const legacy = await readAll(path.join(fixtures, 'excel-1904.xls'), options)
        const modern = await readAll(path.join(fixtures, 'excel-1904.xlsx'), options)
        assert.deepEqual(legacy, modern)
    }
    const rows = (await readAll(path.join(fixtures, 'excel-1904.xls'), { dateTimeZone: 'utc' })).rows.Data as ReadRow[]
    assert.deepEqual(rows[0].values, [new Date(Date.UTC(1906, 8, 27))])
})

test('sheetjs.xls gives the rows that SheetJS wrote', async () => {
    const result = await readAll(path.join(fixtures, 'sheetjs.xls'), { dateTimeZone: 'utc' })
    const rows = result.rows.Sheet1 as ReadRow[]
    assert.equal(rows.length, 42)
    assert.deepEqual(rows[0].values, ['ID', 'Name', 'Amount', 'Paid', 'Date'])
    assert.deepEqual(rows[1].values, [1, 'Customer 1', 13.37, false, new Date(Date.UTC(2021, 0, 1))])
    assert.deepEqual(rows[40].values, [40, 'Customer 40', 40 * 13.37, true, new Date(Date.UTC(2021, 1, 9))])
    assert.deepEqual(rows[41].values, ['text with café and 日本', 'plain', -0.5, true])
})
