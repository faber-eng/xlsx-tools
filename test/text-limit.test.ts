import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { openWorkbook, readRows, xlsxToCsv, xlsToXlsx } from '../index'
import { CollectingWritable } from './support/convert-helpers'
import { buildXls, cell, sstRecords } from './support/build-xls'
import { buildXlsx, sharedStringsXml, sheetXml } from './support/build-xlsx'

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

async function drain(source: Buffer, options: { maxTextBytes?: number }): Promise<number> {
    let count = 0
    for await (const _ of readRows(source, options)) count++
    return count
}

for (const [name, build] of [['.xls', hostileXls], ['.xlsx', hostileXlsx]] as const) {
    test(`maxTextBytes stops a hostile ${name} file quickly`, async () => {
        const source = build()
        const started = Date.now()
        await assert.rejects(drain(source, { maxTextBytes: LIMIT }), (error: Error & { code?: string }) => {
            assert.equal(error.code, 'LIMIT')
            assert.match(error.message, new RegExp(`more than ${LIMIT} characters.*maxTextBytes`))
            return true
        })
        assert.ok(Date.now() - started < FAST_MS)
        assert.equal(await drain(source, {}), HOSTILE_CELLS)
    })
}

test('maxTextBytes stops a conversion of a hostile file before the output grows', async () => {
    const sink = new CollectingWritable()
    await assert.rejects(xlsxToCsv(hostileXlsx(), sink, { maxTextBytes: LIMIT }), { code: 'LIMIT' })
    assert.ok(sink.bytes.length <= LIMIT * 2)
    await assert.rejects(xlsToXlsx(hostileXls(), new CollectingWritable(), { maxTextBytes: LIMIT }), { code: 'LIMIT' })
})

test('maxTextBytes counts inline text and all rows() calls of one workbook', async () => {
    let rows = ''
    for (let row = 1; row <= 10; row++) rows += `<row r="${row}"><c r="A${row}" t="inlineStr"><is><t>abcde</t></is></c></row>`
    const workbook = await openWorkbook(buildXlsx(sheetXml(rows)), { maxTextBytes: 120 })
    try {
        for await (const _ of workbook.rows(0)) { }
        for await (const _ of workbook.rows(0)) { }
        await assert.rejects(async () => { for await (const _ of workbook.rows(0)) { } }, { code: 'LIMIT' })
    } finally {
        await workbook.close()
    }
})

test('a file under maxTextBytes reads the same as without the option', async () => {
    const records = [cell.label(0, 0, 'abc'), cell.number(0, 1, 5), cell.label(1, 0, 'defg')]
    const file = buildXls({ sheets: [{ name: 'Small', records }] })
    const limited: unknown[] = []
    for await (const row of readRows(file, { maxTextBytes: 7 })) limited.push(row)
    const free: unknown[] = []
    for await (const row of readRows(file)) free.push(row)
    assert.deepEqual(limited, free)
    await assert.rejects(drain(file, { maxTextBytes: 6 }), { code: 'LIMIT' })
})

test('maxTextBytes must be a number of 0 or more', async () => {
    await assert.rejects(openWorkbook(hostileXlsx(), { maxTextBytes: -1 }), TypeError)
    await assert.rejects(openWorkbook(hostileXlsx(), { maxTextBytes: NaN }), TypeError)
})
