import './support/own-temporary-folder'
import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import XlsxTools, {
    ChartError, convert, convertStream, convertToBuffer, convertToFile, createCsvWriter, createStreamProcessor, createXlsxWriter, csvToXlsx, image, jsonToXlsx,
    openTemplate, openWorkbook, readObjects, readRows, xlsToXlsx, xlsxToCsv, xlsxToJson
} from '../index'
import * as lists from '../src/option-names'

type Loose = (...values: unknown[]) => unknown
const loose = (call: unknown): Loose => call as Loose

const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-names-'))
const table = '<table><tr><td>one</td></tr></table>'
const csv = Buffer.from('id,name\n1,one\n')
const json = Buffer.from('[{"id":1}]')

async function workbookBytes(): Promise<Buffer> {
    return await convertToBuffer('<table><tr><td>id</td></tr><tr><td>{{id}}</td></tr></table>')
}

async function collected(rows: unknown): Promise<unknown[]> {
    const values: unknown[] = []
    for await (const row of rows as AsyncIterable<unknown>) values.push(row)
    return values
}

/** Each public function that takes options, with a file for its output when it has one. */
async function publicCalls(output: string): Promise<[string, (options: unknown) => unknown][]> {
    const xlsx = await workbookBytes()
    return [
        ['convert', options => loose(convert)(table, output, options)],
        ['convertToFile', options => loose(convertToFile)(table, output, options)],
        ['convertToBuffer', options => loose(convertToBuffer)(table, options)],
        ['convertStream', options => loose(convertStream)(table, output, options)],
        ['createStreamProcessor', options => { loose(createStreamProcessor)(output, options) }],
        ['createXlsxWriter', async options => { await (loose(createXlsxWriter)(output, options) as { abort(): Promise<void> }).abort() }],
        ['createCsvWriter', async options => { await (loose(createCsvWriter)(output, options) as { abort(): Promise<void> }).abort() }],
        ['csvToXlsx', options => loose(csvToXlsx)(csv, output, options)],
        ['jsonToXlsx', options => loose(jsonToXlsx)(json, output, options)],
        ['xlsToXlsx', options => loose(xlsToXlsx)(xlsx, output, options)],
        ['xlsxToCsv', options => loose(xlsxToCsv)(xlsx, output, options)],
        ['xlsxToJson', options => loose(xlsxToJson)(xlsx, output, options)],
        ['readRows', options => collected(loose(readRows)(xlsx, options))],
        ['readObjects', options => collected(loose(readObjects)(xlsx, options))],
        ['toArray', options => loose(readRows(xlsx).toArray)(options)],
        ['image', options => loose(image)(Buffer.alloc(1), options)],
        ['openWorkbook', async options => { await (await loose(openWorkbook)(xlsx, options) as { close(): Promise<void> }).close() }],
        ['openTemplate', async options => { await (await loose(openTemplate)(xlsx, options) as { close(): Promise<void> }).close() }],
        ['rows', async options => {
            const workbook = await openWorkbook(xlsx)
            try { return await collected(loose(workbook.rows.bind(workbook))(undefined, options)) } finally { await workbook.close() }
        }],
        ['objects', async options => {
            const workbook = await openWorkbook(xlsx)
            try { return await collected(loose(workbook.objects.bind(workbook))(undefined, options)) } finally { await workbook.close() }
        }],
        ['createWriter', async options => {
            const template = await openTemplate(xlsx)
            try { await (loose(template.createWriter.bind(template))(output, options) as { abort(): Promise<void> }).abort() } finally { await template.close() }
        }]
    ]
}

const refuses = (owner: string, name: string) => (error: unknown) => {
    assert.ok(error instanceof TypeError, String(error))
    assert.ok(error.message.startsWith(`${owner} has no option "${name}". It has "`), error.message)
    return true
}

test('each public function refuses a name that it does not have, and an old file stays', async () => {
    const output = path.join(folder, 'old.xlsx')
    fs.writeFileSync(output, 'old')
    for (const [name, call] of await publicCalls(output)) {
        await assert.rejects(async () => { await call({ pasword: 'secret' }) }, refuses(name, 'pasword'), name)
        await assert.rejects(async () => { await call({ ['x'.repeat(100)]: 1 }) }, refuses(name, 'x'.repeat(64)), name)
        assert.equal(fs.readFileSync(output, 'utf8'), 'old', name)
        assert.deepEqual(fs.readdirSync(folder), ['old.xlsx'], name)
    }
})

test('a name with undefined, an inherited name and a symbol are not errors', async () => {
    const output = path.join(folder, 'allowed.bin')
    const options = Object.assign(Object.create({ inherited: true }), { pasword: undefined, [Symbol('mark')]: 1 })
    for (const [name, call] of await publicCalls(output)) {
        if (name === 'createStreamProcessor') continue
        await call(options)
        await call(undefined)
    }
    fs.rmSync(output, { force: true })
})

test('names of Object.prototype are not options', async () => {
    await assert.rejects(async () => { await loose(convertToBuffer)(table, { toString: 'x' }) }, refuses('convertToBuffer', 'toString'))
})

test('an option of a different function gives an error, not a file without the option', async () => {
    const output = path.join(folder, 'open.xlsx')
    await assert.rejects(async () => { await loose(jsonToXlsx)(json, output, { outputPassword: 'pw' }) }, refuses('jsonToXlsx', 'outputPassword'))
    await assert.rejects(async () => { await loose(convertToFile)(table, output, { outputPassword: 'pw' }) }, refuses('convertToFile', 'outputPassword'))
    await assert.rejects(async () => { await loose(xlsToXlsx)(csv, output, { password: 'pw' }) }, /xlsToXlsx has no option "password"\. Use "sourcePassword"/)
    for (const name of ['detectNumbers', 'sheetState', 'maxHtmlCells', 'richText']) {
        await assert.rejects(async () => { await loose(csvToXlsx)(csv, output, { [name]: true }) }, refuses('csvToXlsx', name))
        await assert.rejects(async () => { await loose(jsonToXlsx)(json, output, { [name]: true }) }, refuses('jsonToXlsx', name))
        await assert.rejects(async () => { await loose(xlsToXlsx)(csv, output, { [name]: true }) }, refuses('xlsToXlsx', name))
    }
    await assert.rejects(async () => { await loose(convertToBuffer)(table, { freezeRows: 1 }) }, refuses('convertToBuffer', 'freezeRows'))
    await assert.rejects(async () => { await collected(loose(readRows)(csv, { headerRow: 1 })) }, refuses('readRows', 'headerRow'))
    assert.equal(fs.existsSync(output), false)
})

test('the settings inside the options have the same check', async () => {
    const output = path.join(folder, 'nested.xlsx')
    const wrongColumn = { columns: [undefined, { with: 3 }] }
    for (const [name, call] of await publicCalls(output)) {
        if (!['createXlsxWriter', 'csvToXlsx', 'jsonToXlsx', 'xlsToXlsx'].includes(name)) continue
        await assert.rejects(async () => { await call(wrongColumn) }, refuses(`Column 2 of ${name}`, 'with'))
    }
    await assert.rejects(async () => {
        await loose(jsonToXlsx)(json, output, { objectColumns: [{ key: 'id', title: 'ID' }] })
    }, refuses('Column 1 of objectColumns', 'title'))
    const template = await workbookBytes()
    await assert.rejects(async () => { await loose(openTemplate)(template, { area: { tabel: 'A' } }) }, refuses('The option area of openTemplate', 'tabel'))
    const calls: [string, string, (writer: Record<string, Loose>) => unknown][] = [
        ['addSheet', 'sheetName', writer => writer.addSheet('Two', { sheetName: 'Two' })],
        ['Column 1 of addSheet', 'with', writer => writer.addSheet('Two', { columns: [{ with: 3 }] })],
        ['addImage', 'title', writer => writer.addImage(Buffer.alloc(1), { cell: 'A1', title: 'x' })],
        ['Column 2 of writeObjects', 'width', writer => writer.writeObjects([{ a: 1 }], [{ key: 'a' }, { key: 'b', width: 3 }])]
    ]
    for (const [owner, name, call] of calls) {
        const writer = createXlsxWriter(output)
        await assert.rejects(async () => { await call(writer as unknown as Record<string, Loose>) }, refuses(owner, name))
        assert.equal(fs.existsSync(output), false)
    }
})

test('a wrong name in a chart or a series is a ChartError with the code BAD_OPTION', async () => {
    const output = path.join(folder, 'chart.xlsx')
    const wrong: [string, unknown][] = [
        ['addChart', { type: 'column', cell: 'C1', series: [{ values: 'A' }], tittle: 'x' }],
        ['series 1', { type: 'column', cell: 'C1', series: [{ values: 'A', colour: 'x' }] }]
    ]
    for (const [owner, chart] of wrong) {
        const writer = createXlsxWriter(output)
        await writer.writeObjects([{ a: 1 }])
        await assert.rejects(async () => { await loose(writer.addChart.bind(writer))(chart) }, error => {
            assert.ok(error instanceof ChartError && error.code === 'BAD_OPTION', String(error))
            assert.ok(error.message.startsWith(`${owner} has no option "`), error.message)
            return true
        })
    }
})

test('a conversion with many sheets does not hit the check itself', async () => {
    const output = path.join(folder, 'sheets.xlsx')
    const result = await csvToXlsx(Buffer.from('id\n1\n2\n3\n4\n'), output, {
        maxRows: 3, sheetOverflow: 'newSheet', freezeRows: 1, columns: [{ width: 5 }], types: true, delimiter: ','
    })
    assert.equal(result.sheets.length, 2)
    fs.rmSync(output)
})

test('the class has the same check', async () => {
    const convertWithClass = loose(XlsxTools.convertToBuffer.bind(XlsxTools))
    await assert.rejects(async () => { await convertWithClass(table, { pasword: 'x' }) }, refuses('convertToBuffer', 'pasword'))
})

test('each list has names, and only the value true', () => {
    const names = Object.entries(lists).filter(([, value]) => typeof value === 'object') as [string, Record<string, true>][]
    assert.ok(names.length > 20)
    for (const [name, list] of names) {
        assert.ok(Object.keys(list).length > 0, name)
        assert.ok(Object.values(list).every(value => value === true), name)
    }
})
