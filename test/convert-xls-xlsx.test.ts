import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as path from 'path'
import { openWorkbook, xlsToXlsx } from '../index'
import './support/late-code'
import { CollectingWritable, rowValues } from './support/convert-helpers'
import { buildXls, cell } from './support/build-xls'
import { readXlsx } from './support/read-xlsx'
import { unzipSync } from 'fflate'
import { assertWithin, startClock } from './support/cpu-time'

const fixtures = path.join(__dirname, 'fixtures', 'read')

async function convert(records: Buffer[], options: Parameters<typeof xlsToXlsx>[2] = {}, spec: Partial<Parameters<typeof buildXls>[0]> = {}) {
    const sink = new CollectingWritable()
    const result = await xlsToXlsx(buildXls({ sheets: [{ name: 'Source', records }], ...spec }), sink, options)
    return { result, bytes: sink.bytes }
}

test('xlsToXlsx copies text, numbers, booleans, dates and empty cells', async () => {
    const records = [
        cell.label(0, 0, 'id'), cell.label(0, 1, 'value'),
        cell.number(1, 0, 1), cell.label(1, 1, 'text'), cell.number(1, 2, 44270, 1), cell.boolErr(1, 3, 1, false), cell.boolErr(1, 4, 7, true)
    ]
    const { result, bytes } = await convert(records, { dateTimeZone: 'utc' }, { xfFormats: [0, 14] })
    assert.deepEqual(result, { rows: 2, sheets: [{ name: 'Source', rows: 2 }] })
    assert.deepEqual(await rowValues(bytes, { dateTimeZone: 'utc' }), [['id', 'value'], [1, 'text', new Date(Date.UTC(2021, 2, 15)), true, '#DIV/0!']])
})

test('xlsToXlsx keeps the row numbers and makes the first row a bold header on the screen', async () => {
    const { bytes } = await convert([cell.label(0, 0, 'h'), cell.number(3, 0, 4)])
    assert.deepEqual(await rowValues(bytes, { blankRows: true }), [['h'], [], [], [4]])
    const sheet = await readXlsx(bytes)
    assert.deepEqual(sheet.rows.map(row => row.index), [1, 4])
    assert.equal(sheet.rows[0].cells[0].style?.font.bold, true)
    assert.equal(sheet.rows[1].cells[0].style?.font.bold ?? false, false)
})

test('xlsToXlsx takes the sheet option, the sheet name option and header false', async () => {
    const spec = { sheets: [{ name: 'One', records: [cell.number(0, 0, 1)] }, { name: 'Two', records: [cell.number(0, 0, 2)] }] }
    const sink = new CollectingWritable()
    await xlsToXlsx(buildXls(spec), sink, { sheet: 'Two', header: false })
    const workbook = await openWorkbook(sink.bytes)
    assert.deepEqual(workbook.sheets.map(sheet => sheet.name), ['Two'])
    await workbook.close()
    const renamed = new CollectingWritable()
    await xlsToXlsx(buildXls(spec), renamed, { sheet: 1, sheetName: 'Renamed' })
    const named = await openWorkbook(renamed.bytes)
    assert.deepEqual(named.sheets.map(sheet => sheet.name), ['Renamed'])
    await named.close()
    await assert.rejects(xlsToXlsx(buildXls(spec), new CollectingWritable(), { sheet: 'None' }), { code: 'UNKNOWN_SHEET' })
})

test('xlsToXlsx writes a date before 1900-03-01 and a time without a date as text', async () => {
    const records = [cell.number(0, 0, 0.5, 1), cell.number(0, 1, 30, 1), cell.number(0, 2, 61, 1)]
    const { bytes } = await convert(records, { dateTimeZone: 'utc', header: false }, { xfFormats: [0, 14] })
    assert.deepEqual(await rowValues(bytes, { dateTimeZone: 'utc' }), [['1899-12-30 12:00:00', '1900-01-30', new Date(Date.UTC(1900, 2, 1))]])
})

test('xlsToXlsx continues on a new sheet when a sheet is full', async () => {
    const records: Buffer[] = []
    for (let row = 0; row < 10; row++) records.push(cell.number(row, 0, row))
    const sink = new CollectingWritable()
    const result = await xlsToXlsx(buildXls({ sheets: [{ name: 'Source', records }] }), sink, { maxRows: 4, sheetOverflow: 'newSheet' })
    assert.deepEqual(result.sheets.map(sheet => sheet.name), ['Source', 'Source (2)', 'Source (3)'])
    await assert.rejects(xlsToXlsx(buildXls({ sheets: [{ name: 'Source', records }] }), new CollectingWritable(), { maxRows: 4 }), { name: 'SheetRowLimitError' })
})

test('xlsToXlsx drops the gap at a sheet break and does not make a sheet for each skipped row', async () => {
    const records = [cell.number(0, 0, 1), cell.number(65535, 0, 2)]
    const sink = new CollectingWritable()
    const result = await xlsToXlsx(buildXls({ sheets: [{ name: 'Source', records }] }), sink, { maxRows: 2, sheetOverflow: 'newSheet' })
    assert.deepEqual(result.sheets, [{ name: 'Source', rows: 1 }, { name: 'Source (2)', rows: 2 }])
    assert.deepEqual(await rowValues(sink.bytes), [[1]])
})

test('xlsToXlsx converts a file that Excel saved', async () => {
    const sink = new CollectingWritable()
    await xlsToXlsx(path.join(fixtures, 'excel.xls'), sink, { sheet: 'Many' })
    const rows = await rowValues(sink.bytes)
    assert.equal(rows.length, 5000)
    assert.deepEqual(rows[4999], ['item 5000', 14997, 'group 2'])
})

test('xlsToXlsx stops on a damaged file and does not write the destination', async () => {
    const sink = new CollectingWritable()
    await assert.rejects(xlsToXlsx(Buffer.from('<html></html>'), sink), { code: 'UNSUPPORTED' })
    assert.equal(sink.bytes.length, 0)
    assert.equal(sink.destroyed, true)
})

test('xlsToXlsx writes no XML for missing rows and empty cells, so the size follows the cells that exist', async () => {
    const records = [cell.label(0, 0, 'h'), cell.number(0, 99, 1), cell.number(19999, 99, 2), cell.number(30000, 0, 3), cell.label(30001, 50, 'end')]
    const clock = startClock()
    const { result, bytes } = await convert(records)
    assertWithin(clock(), 1000)
    assert.deepEqual(result, { rows: 30002, sheets: [{ name: 'Source', rows: 30002 }] })
    const xml = Buffer.from(unzipSync(bytes)['xl/worksheets/sheet1.xml']).toString('utf8')
    assert.ok(xml.length < 10000, `the sheet XML has ${xml.length} bytes`)
    assert.equal((xml.match(/<row /g) ?? []).length, 4)
    assert.equal((xml.match(/<c /g) ?? []).length, 5)
    assert.ok(xml.includes('<row r="20000"'))
    assert.ok(xml.includes('<row r="30001"'))
    assert.ok(xml.includes('<row r="30002"'))
    const values = await rowValues(bytes)
    assert.deepEqual(values.map(row => row.length), [100, 100, 1, 51])
    assert.equal(values[1][99], 2)
    assert.equal(values[3][50], 'end')
})
