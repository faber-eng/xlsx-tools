import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { openWorkbook, readObjects, readRows, xlsxToCsv, xlsxToJson, xlsToXlsx } from '../index'
import './support/late-code'
import { CollectingWritable } from './support/convert-helpers'
import { buildXlsx, sheetXml } from './support/build-xlsx'
import { buildXls, cell } from './support/build-xls'
import { cellData, spreadsheetMl, worksheet } from './support/text-helpers'
import { assertWithin, startClock } from './support/cpu-time'

const FAST_MS = 3000
const LIMIT = 100000

function rowspanHtml(rows: number): Buffer {
    let head = '<table><tr>'
    for (let index = 0; index < 16; index++) head += '<td rowspan=65534 colspan=1000>a'
    head += '<td rowspan=65534 colspan=383>a'
    return Buffer.from(head + '<tr><td>1'.repeat(rows))
}

function farRightXlsx(rows: number): Buffer {
    let body = ''
    for (let row = 1; row <= rows; row++) body += `<row r="${row}"><c r="XFD${row}"><v>1</v></c></row>`
    return buildXlsx(sheetXml(body))
}

function farRightXls(rows: number): Buffer {
    const records: Buffer[] = []
    for (let row = 0; row < rows; row++) records.push(cell.number(row, 255, 1))
    return buildXls({ sheets: [{ name: 'Far', records }] })
}

function farRightSpreadsheetMl(rows: number): Buffer {
    let body = ''
    for (let row = 0; row < rows; row++) body += `<Row><Cell ss:Index="16384">${cellData('Number', '1').slice(6, -7)}</Cell></Row>`
    return spreadsheetMl(worksheet(body))
}

function farRightTsv(rows: number): Buffer {
    return Buffer.from(('\t'.repeat(16000) + 'x\n').repeat(rows))
}

async function slotsOf(source: Buffer, options: { maxCells?: number } = {}): Promise<number> {
    let slots = 0
    for await (const row of readRows(source, options)) slots += row.values.length
    return slots
}

const hostile: [string, () => Buffer, number][] = [
    ['HTML rowspan', () => rowspanHtml(20000), 16384],
    ['.xlsx far-right', () => farRightXlsx(20000), 16384],
    ['.xls far-right', () => farRightXls(2000), 256],
    ['SpreadsheetML far-right', () => farRightSpreadsheetMl(20000), 16384],
    ['tab-separated far-right', () => farRightTsv(20000), 16001]
]

for (const [name, build] of hostile) {
    test(`maxCells stops a hostile ${name} file quickly`, async () => {
        const source = build()
        const clock = startClock()
        await assert.rejects(slotsOf(source, { maxCells: LIMIT }), (error: Error & { code?: string }) => {
            assert.equal(error.code, 'LIMIT')
            assert.match(error.message, /maxCells/)
            return true
        })
        assertWithin(clock(), FAST_MS)
    })
}

test('maxCells counts the slots of a row exactly and stops at the first row past the limit', async () => {
    const file = Buffer.from('<table><tr><td>a<td>b<td>c<tr><td>d</table>')
    assert.equal(await slotsOf(file, { maxCells: 4 }), 4)
    await assert.rejects(slotsOf(file, { maxCells: 3 }), { code: 'LIMIT', message: /maxCells/ })
})

test('maxCells counts across all rows() calls of one workbook', async () => {
    const workbook = await openWorkbook(Buffer.from('<table><tr><td>a<td>b</table>'), { maxCells: 5 })
    try {
        for (let call = 0; call < 2; call++) for await (const _ of workbook.rows(0)) { }
        await assert.rejects(async () => { for await (const _ of workbook.rows(0)) { } }, { code: 'LIMIT' })
    } finally {
        await workbook.close()
    }
})

test('maxCells limits readObjects, the CSV and JSON conversions and xlsToXlsx', async () => {
    const source = farRightXlsx(200)
    await assert.rejects(async () => { for await (const _ of readObjects(source, { maxCells: 1000 })) { } }, { code: 'LIMIT' })
    await assert.rejects(xlsxToCsv(source, new CollectingWritable(), { maxCells: 1000 }), { code: 'LIMIT' })
    await assert.rejects(xlsxToJson(source, new CollectingWritable(), { maxCells: 1000 }), { code: 'LIMIT' })
    await assert.rejects(xlsToXlsx(source, new CollectingWritable(), { maxCells: 1000 }), { code: 'LIMIT' })
})

test('files under the limit read the same with and without maxCells', async () => {
    const sources = [rowspanHtml(10), farRightXlsx(10), farRightXls(10), farRightSpreadsheetMl(10), farRightTsv(10), Buffer.from('<table><tr><td>a<td>b<tr><td>c</table>')]
    for (const source of sources) {
        const plain: unknown[] = []
        for await (const row of readRows(source)) plain.push(row)
        const limited: unknown[] = []
        for await (const row of readRows(source, { maxCells: 1e9 })) limited.push(row)
        assert.deepEqual(limited, plain)
    }
})

test('maxCells must be a number of 0 or more', async () => {
    for (const bad of [-1, NaN, -Infinity]) {
        await assert.rejects(openWorkbook(Buffer.from('<table><tr><td>a</table>'), { maxCells: bad }), TypeError)
    }
})
