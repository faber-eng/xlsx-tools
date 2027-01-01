import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { openWorkbook, readRows, xlsxToCsv, xlsToXlsx } from '../index'
import './support/late-code'
import { CollectingWritable } from './support/convert-helpers'
import { buildXls, cell, sstRecords } from './support/build-xls'
import { buildXlsx, sharedStringsXml, sheetXml } from './support/build-xlsx'
import { assertWithin, startClock } from './support/cpu-time'

const LONG_TEXT = 'a'.repeat(32767)
const HOSTILE_CELLS = 64000
const LIMIT = 1000000
const FAST_MS = 2000

function hostileXls(): Buffer {
    const records: Buffer[] = []
    for (let row = 0; row < HOSTILE_CELLS; row++) records.push(cell.labelSst(row, 0, 0))
    return buildXls({ sheets: [{ name: 'Hostile', records }], sst: sstRecords([LONG_TEXT]) })
}

function hostileXlsx(): Buffer {
    let rows = ''
    for (let row = 1; row <= HOSTILE_CELLS; row++) rows += `<row r="${row}"><c r="A${row}" t="s"><v>0</v></c></row>`
    return buildXlsx(sheetXml(rows), { sharedStrings: sharedStringsXml([LONG_TEXT]) })
}

async function drain(source: Buffer, options: { maxTextChars?: number }): Promise<number> {
    let count = 0
    for await (const _ of readRows(source, options)) count++
    return count
}

for (const [name, build] of [['.xls', hostileXls], ['.xlsx', hostileXlsx]] as const) {
    test(`maxTextChars stops a hostile ${name} file quickly`, async () => {
        const source = build()
        const clock = startClock()
        await assert.rejects(drain(source, { maxTextChars: LIMIT }), (error: Error & { code?: string }) => {
            assert.equal(error.code, 'LIMIT')
            assert.match(error.message, new RegExp(`more than ${LIMIT} characters.*maxTextChars`))
            return true
        })
        assertWithin(clock(), FAST_MS)
        await assert.rejects(drain(source, {}), { code: 'LIMIT', message: /This is the default of maxTextChars/ })
        assert.equal(await drain(source, { maxTextChars: Infinity }), HOSTILE_CELLS)
    })
}

test('maxTextChars stops a conversion of a hostile file before the output grows', async () => {
    const sink = new CollectingWritable()
    await assert.rejects(xlsxToCsv(hostileXlsx(), sink, { maxTextChars: LIMIT }), { code: 'LIMIT' })
    assert.ok(sink.bytes.length <= LIMIT * 2)
    await assert.rejects(xlsToXlsx(hostileXls(), new CollectingWritable(), { maxTextChars: LIMIT }), { code: 'LIMIT' })
})

test('maxTextChars counts inline text and all rows() calls of one workbook', async () => {
    let rows = ''
    for (let row = 1; row <= 10; row++) rows += `<row r="${row}"><c r="A${row}" t="inlineStr"><is><t>abcde</t></is></c></row>`
    const workbook = await openWorkbook(buildXlsx(sheetXml(rows)), { maxTextChars: 120 })
    try {
        for await (const _ of workbook.rows(0)) { }
        for await (const _ of workbook.rows(0)) { }
        await assert.rejects(async () => { for await (const _ of workbook.rows(0)) { } }, { code: 'LIMIT' })
    } finally {
        await workbook.close()
    }
})

test('a file under maxTextChars reads the same as without the option', async () => {
    const records = [cell.label(0, 0, 'abc'), cell.number(0, 1, 5), cell.label(1, 0, 'defg')]
    const file = buildXls({ sheets: [{ name: 'Small', records }] })
    const limited: unknown[] = []
    for await (const row of readRows(file, { maxTextChars: 7 })) limited.push(row)
    const free: unknown[] = []
    for await (const row of readRows(file)) free.push(row)
    assert.deepEqual(limited, free)
    await assert.rejects(drain(file, { maxTextChars: 6 }), { code: 'LIMIT' })
})

test('maxTextChars must be a number of 0 or more', async () => {
    await assert.rejects(openWorkbook(hostileXlsx(), { maxTextChars: -1 }), TypeError)
    await assert.rejects(openWorkbook(hostileXlsx(), { maxTextChars: NaN }), TypeError)
})
