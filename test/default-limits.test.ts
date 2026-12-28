import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import { openWorkbook, readObjects, readRows, xlsxToCsv, xlsxToJson, xlsToXlsx } from '../index'
import type { OpenWorkbookOptions } from '../index'
import { DEFAULT_LIMITS } from '../src/limits'
import { CollectingWritable, temporaryPath } from './support/convert-helpers'
import { buildXlsx, sharedStringsXml, sheetXml } from './support/build-xlsx'
import { buildXls, cell, sstRecords } from './support/build-xls'
import { cellData, spreadsheetMl, table, worksheet } from './support/text-helpers'
import { assertLimitError, assertStops, withDefault } from './support/limit-helpers'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PACKAGE_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
const TEXT = 'a'.repeat(1000)
const ROWS = 100

async function drain(source: Buffer, options: OpenWorkbookOptions & { formulas?: boolean, blankRows?: boolean } = {}): Promise<number> {
    const { formulas = false, blankRows, ...limits } = options
    const workbook = await openWorkbook(source, limits)
    try {
        let rows = 0
        for (let sheet = 0; sheet < workbook.sheets.length; sheet++) {
            for await (const _row of workbook.rows(sheet, { formulas, blankRows })) rows++
        }
        return rows
    } finally {
        await workbook.close()
    }
}

function repeated(text: (row: number) => string): string {
    let rows = ''
    for (let row = 1; row <= ROWS; row++) rows += text(row)
    return rows
}

function sharedTextXlsx(): Buffer {
    return buildXlsx(sheetXml(repeated(row => `<row r="${row}"><c r="A${row}" t="s"><v>0</v></c></row>`)), { sharedStrings: sharedStringsXml([TEXT]) })
}

function sharedTextXls(): Buffer {
    const records: Buffer[] = []
    for (let row = 0; row < ROWS; row++) records.push(cell.labelSst(row, 0, 0))
    return buildXls({ sheets: [{ name: 'Shared', records }], sst: sstRecords([TEXT]) })
}

const repeatedText: [string, () => Buffer][] = [
    ['.xlsx', sharedTextXlsx],
    ['.xls', sharedTextXls],
    ['HTML', () => table(`<tr><td>${TEXT}</td></tr>`.repeat(ROWS))],
    ['SpreadsheetML', () => spreadsheetMl(worksheet(`<Row>${cellData('String', TEXT)}</Row>`.repeat(ROWS)))],
    ['tab-separated', () => Buffer.from(`${TEXT}\tb\n`.repeat(ROWS))]
]

function manySheetsOnePart(sheets: number): Buffer {
    let list = ''
    let relationships = `<Relationship Id="s" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`
    for (let sheet = 1; sheet <= sheets; sheet++) {
        list += `<sheet name="S${sheet}" sheetId="${sheet}" r:id="r${sheet}"/>`
        relationships += `<Relationship Id="r${sheet}" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>`
    }
    return buildXlsx(sheetXml('<row r="1"><c r="J1" t="s"><v>0</v></c></row>'), {
        sharedStrings: sharedStringsXml([TEXT]),
        extraParts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>${list}</sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<?xml version="1.0"?><Relationships xmlns="${PACKAGE_REL}">${relationships}</Relationships>`
        }
    })
}

function sharedFormulaXlsx(): Buffer {
    const formula = `"${'f'.repeat(1000)}"`
    return buildXlsx(sheetXml(repeated(row => row === 1
        ? `<row r="1"><c r="A1"><f t="shared" ref="A1:A${ROWS}" si="0">${formula}</f></c></row>`
        : `<row r="${row}"><c r="A${row}"><f t="shared" si="0"/></c></row>`)))
}

function farRightXlsx(rows = ROWS): Buffer {
    let body = ''
    for (let row = 1; row <= rows; row++) body += `<row r="${row}"><c r="XFD${row}"><v>1</v></c></row>`
    return buildXlsx(sheetXml(body))
}

function farRightXls(): Buffer {
    const records: Buffer[] = []
    for (let row = 0; row < 1000; row++) records.push(cell.number(row, 255, 1))
    return buildXls({ sheets: [{ name: 'Far', records }] })
}

const indexSpreadsheetMl = () => spreadsheetMl(worksheet(`<Row><Cell ss:Index="16384"><Data ss:Type="Number">1</Data></Cell></Row>`.repeat(ROWS)))

const manySlots: [string, () => Buffer][] = [
    ['.xlsx XFD', farRightXlsx],
    ['.xls far-right', farRightXls],
    ['SpreadsheetML ss:Index', indexSpreadsheetMl],
    ['SpreadsheetML MergeAcross', () => spreadsheetMl(worksheet(`<Row><Cell ss:MergeAcross="16382"/>${cellData('Number', '1')}</Row>`.repeat(ROWS)))],
    ['HTML colspan', () => table(`<tr><td colspan="16383"></td><td>1</td></tr>`.repeat(ROWS))],
    ['HTML rowspan', () => table(`<tr><td rowspan="65534" colspan="16383"></td><td>1</td></tr>` + '<tr><td>1</td></tr>'.repeat(ROWS))],
    ['tab-separated far-right', () => Buffer.from(('\t'.repeat(16000) + 'x\n').repeat(ROWS))]
]

for (const [name, build] of repeatedText) {
    test(`the text limit stops one long text in many cells of a ${name} file`, async () => {
        const source = build()
        await assertStops('maxTextChars', 5000, options => drain(source, options))
    })
}

test('the text limit stops a file with spaces that hide the ratio of text to sheet XML, and a file with many cells in each row', async () => {
    const text = 'k'.repeat(32767)
    const cell = '<c t="s"><v>0</v></c>'
    const sharedStrings = sharedStringsXml([text])
    const padded = buildXlsx(sheetXml(`<row>${cell}${' '.repeat(40000)}</row>`.repeat(ROWS)), { sharedStrings })
    const manyCells = buildXlsx(sheetXml(`<row>${cell.repeat(50)}</row>`.repeat(20)), { sharedStrings })
    for (const [source, cells] of [[padded, ROWS], [manyCells, 1000]] as const) {
        assert.ok(source.length < 20000, `${source.length} bytes`)
        await assertStops('maxTextChars', cells * text.length - 1, options => drain(source, options))
        await drain(source, { maxTextChars: cells * text.length })
    }
})

test('the text limit and the cell limit stop one sheet part that many sheets use', async () => {
    const source = manySheetsOnePart(20)
    await assertStops('maxTextChars', 5000, options => drain(source, options))
    await assertStops('maxCells', 100, options => drain(source, options))
})

test('the text limit stops shared formulas when formula reading is on', async () => {
    const source = sharedFormulaXlsx()
    await assertStops('maxTextChars', 5000, options => drain(source, { ...options, formulas: true }))
})

for (const [name, build] of manySlots) {
    test(`the cell limit stops a ${name} file`, async () => {
        const source = build()
        await assertStops('maxCells', 100000, options => drain(source, options))
    })
}

const blankRowFiles: [string, () => Buffer][] = [
    ['.xlsx', () => buildXlsx(sheetXml('<row r="1"><c r="A1"><v>1</v></c></row><row r="1000"><c r="A1000"><v>1</v></c></row>'))],
    ['.xls', () => buildXls({ sheets: [{ name: 'Gap', records: [cell.number(0, 0, 1), cell.number(999, 0, 1)] }] })],
    ['SpreadsheetML ss:Span', () => spreadsheetMl(worksheet(`<Row ss:Span="998">${cellData('Number', '1')}</Row><Row>${cellData('Number', '2')}</Row>`))]
]

for (const [name, build] of blankRowFiles) {
    test(`a blank row of a ${name} file counts as one slot, and only when the reader gives it out`, async () => {
        const source = build()
        assert.equal(await drain(source, { maxCells: 2 }), 2)
        assert.equal(await drain(source, { maxCells: 1000, blankRows: true }), 1000)
        await assertStops('maxCells', 999, options => drain(source, { ...options, blankRows: true }))
    })
}

test('the output limit stops a long header text in JSON objects, which the text limit counts one time', async () => {
    const header = 'h'.repeat(10000)
    const rows = `<row r="1"><c r="A1" t="inlineStr"><is><t>${header}</t></is></c></row>` + repeated(row => `<row r="${row + 1}"><c r="A${row + 1}"><v>1</v></c></row>`)
    const source = buildXlsx(sheetXml(rows))
    await assertStops('maxOutputBytes', 100000, options => xlsxToJson(source, new CollectingWritable(), { maxTextChars: 20000, ...options }))
})

for (const [name, build] of [['.xlsx XFD', farRightXlsx], ['SpreadsheetML ss:Index', indexSpreadsheetMl]] as const) {
    test(`the cell limit and the output limit stop the CSV and JSON conversions of a ${name} file`, async () => {
        const source = build()
        for (const convert of [xlsxToCsv, xlsxToJson]) {
            const options = convert === xlsxToJson ? { rows: 'arrays' as const } : {}
            await assertStops('maxCells', 100000, limits => convert(source, new CollectingWritable(), { ...options, ...limits }))
            await assertStops('maxOutputBytes', 100000, limits => convert(source, new CollectingWritable(), { ...options, ...limits }))
        }
    })
}

test('each entry of the reader uses the two default limits', async () => {
    const source = farRightXlsx(10)
    const runs = [
        async () => { for await (const _ of readRows(source)) { } },
        async () => { for await (const _ of readObjects(source)) { } },
        () => xlsxToCsv(source, new CollectingWritable()),
        () => xlsxToJson(source, new CollectingWritable()),
        () => xlsToXlsx(source, new CollectingWritable())
    ]
    await withDefault('maxCells', 100, async () => {
        for (const run of runs) await assert.rejects(run(), error => assertLimitError(error, 'maxCells', true))
    })
    const text = sharedTextXlsx()
    const textRuns = [
        async () => { for await (const _ of readRows(text)) { } },
        async () => { for await (const _ of readObjects(text)) { } },
        () => xlsxToCsv(text, new CollectingWritable()),
        () => xlsxToJson(text, new CollectingWritable()),
        () => xlsToXlsx(text, new CollectingWritable())
    ]
    await withDefault('maxTextChars', 100, async () => {
        for (const run of textRuns) await assert.rejects(run(), error => assertLimitError(error, 'maxTextChars', true))
    })
})

test('the defaults are 1 GiB of text, 500,000,000 cells, also from HTML, and 4 GiB of output', () => {
    assert.deepEqual({ ...DEFAULT_LIMITS }, { maxTextChars: 1073741824, maxCells: 500000000, maxHtmlCells: 500000000, maxOutputBytes: 4294967296 })
})

test('the text limit and the cell limit count two reads of one open workbook on the default path', async () => {
    for (const [name, low, source] of [['maxTextChars', 150000, sharedTextXlsx()], ['maxCells', 150, sharedTextXlsx()]] as const) {
        await withDefault(name, low, async () => {
            const workbook = await openWorkbook(source)
            try {
                for await (const _ of workbook.rows(0)) { }
                await assert.rejects(async () => { for await (const _ of workbook.rows(0)) { } }, error => assertLimitError(error, name, true))
            } finally {
                await workbook.close()
            }
        })
    }
})

test('a limit of 0 and bad values', async () => {
    const texts = table('<tr><td>a</td></tr>')
    const numbers = table('<tr><td>1</td></tr>')
    const empty = table('')
    await assert.rejects(drain(texts, { maxTextChars: 0 }), error => assertLimitError(error, 'maxTextChars', false))
    assert.equal(await drain(numbers, { maxTextChars: 0 }), 1)
    await assert.rejects(drain(numbers, { maxCells: 0 }), error => assertLimitError(error, 'maxCells', false))
    await xlsxToCsv(empty, new CollectingWritable(), { maxOutputBytes: 0 })
    await assert.rejects(xlsxToCsv(numbers, new CollectingWritable(), { maxOutputBytes: 0 }), error => assertLimitError(error, 'maxOutputBytes', false))
    for (const bad of [-1, NaN, -Infinity, '5' as unknown as number, null as unknown as number]) {
        for (const name of ['maxTextChars', 'maxCells'] as const) {
            await assert.rejects(openWorkbook(texts, { [name]: bad }), { name: 'TypeError', message: new RegExp(`^${name} must be`) })
        }
        for (const convert of [xlsxToCsv, xlsxToJson]) {
            await assert.rejects(convert(texts, new CollectingWritable(), { maxOutputBytes: bad }), { name: 'TypeError', message: /^maxOutputBytes must be/ })
        }
    }
})

test('an output of exactly maxOutputBytes passes and one byte less stops, counted in bytes', async () => {
    const source = table('<tr><td>k</td></tr>' + '<tr><td>héllo €</td></tr>'.repeat(5000))
    for (const convert of [xlsxToCsv, xlsxToJson]) {
        const options = convert === xlsxToCsv ? { bom: true } : {}
        const full = new CollectingWritable()
        await convert(source, full, options)
        const size = full.bytes.length
        assert.ok(size > full.text.length)
        const exact = new CollectingWritable()
        await convert(source, exact, { ...options, maxOutputBytes: size })
        assert.deepEqual(exact.bytes, full.bytes)
        const short = new CollectingWritable()
        await assert.rejects(convert(source, short, { ...options, maxOutputBytes: size - 1 }), error => assertLimitError(error, 'maxOutputBytes', false))
        assert.ok(short.bytes.length < size)
        assert.equal(short.destroyed, true)
        assert.equal(short.writableFinished, false)
        assert.ok(short.errored)
    }
})

test('the output limit leaves no file, and keeps an old file', async () => {
    const source = table('<tr><td>k</td></tr>' + `<tr><td>${TEXT}</td></tr>`.repeat(500))
    const written = temporaryPath('stopped.csv')
    await assert.rejects(xlsxToCsv(source, written, { maxOutputBytes: 200000 }), { code: 'LIMIT' })
    assert.equal(fs.existsSync(written), false)
    const old = temporaryPath('old.csv')
    fs.writeFileSync(old, 'old')
    for (const maxOutputBytes of [10, 200000]) await assert.rejects(xlsxToCsv(source, old, { maxOutputBytes }), { code: 'LIMIT' })
    assert.equal(fs.readFileSync(old, 'utf8'), 'old')
})

test('a stopped xlsToXlsx leaves no file, and keeps an old file', async () => {
    const source = farRightXlsx(10)
    const written = temporaryPath('stopped.xlsx')
    await assert.rejects(xlsToXlsx(source, written, { maxCells: 40000 }), { code: 'LIMIT' })
    assert.equal(fs.existsSync(written), false)
    const old = temporaryPath('old.xlsx')
    fs.writeFileSync(old, 'old')
    for (const maxCells of [1, 40000]) await assert.rejects(xlsToXlsx(source, old, { maxCells }), { code: 'LIMIT' })
    assert.equal(fs.readFileSync(old, 'utf8'), 'old')
    const sink = new CollectingWritable()
    await assert.rejects(xlsToXlsx(source, sink, { maxCells: 40000 }), { code: 'LIMIT' })
    assert.equal(sink.destroyed, true)
    assert.equal(sink.writableFinished, false)
})
