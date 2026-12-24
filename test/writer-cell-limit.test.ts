import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import { unzipSync } from 'fflate'
import XlsxTools, {
    convert, convertStream, convertToBuffer, convertToFile, createStreamProcessor, createXlsxWriter, csvToXlsx, jsonToXlsx,
    TableToXlsx, WorkbookLimitError
} from '../index'
import { CollectingWritable, temporaryPath } from './support/convert-helpers'
import { assertLimitError, assertStops, withDefault } from './support/limit-helpers'
import { cpuTimed } from './support/cpu-time'

function cellCount(file: Uint8Array): number {
    const parts = unzipSync(file)
    let cells = 0
    for (const name of Object.keys(parts)) {
        if (name.startsWith('xl/worksheets/')) cells += Buffer.from(parts[name]).toString('utf8').split('<c r=').length - 1
    }
    return cells
}

const WIDTH = 100
const keys = Array.from({ length: WIDTH }, (_, index) => `k${index}`)
const wideObject = Object.fromEntries(keys.map(key => [key, 1]))
const shortCsv = keys.join(',') + '\n' + '1\n'.repeat(50)
const ndjson = JSON.stringify(wideObject) + '\n' + '{}\n'.repeat(50)
const jsonArray = '[' + JSON.stringify(wideObject) + ',{}'.repeat(50) + ']'

const conversions: [string, (destination: CollectingWritable | string, options: object) => Promise<unknown>, number][] = [
    ['csvToXlsx', (destination, options) => csvToXlsx(Buffer.from(shortCsv), destination, options), 51 * WIDTH],
    ['csvToXlsx on new sheets', (destination, options) => csvToXlsx(Buffer.from(shortCsv), destination, { maxRows: 11, sheetOverflow: 'newSheet', ...options }), 55 * WIDTH],
    ['jsonToXlsx NDJSON', (destination, options) => jsonToXlsx(Buffer.from(ndjson), destination, options), 52 * WIDTH],
    ['jsonToXlsx array', (destination, options) => jsonToXlsx(Buffer.from(jsonArray), destination, options), 52 * WIDTH],
    ['jsonToXlsx on new sheets', (destination, options) => jsonToXlsx(Buffer.from(ndjson), destination, { maxRows: 18, sheetOverflow: 'newSheet', ...options }), 54 * WIDTH]
]

for (const [name, run, cells] of conversions) {
    test(`maxCells counts exactly the cells that ${name} writes`, async () => {
        const sink = new CollectingWritable()
        await run(sink, { maxCells: cells })
        assert.equal(cellCount(sink.bytes), cells)
        await assert.rejects(run(new CollectingWritable(), { maxCells: cells - 1 }), (error: Error) => {
            assert.ok(error instanceof WorkbookLimitError)
            return assertLimitError(error, 'maxCells', false)
        })
    })

    test(`${name} uses the cell limit by default and keeps the old file`, async () => {
        await assertStops('maxCells', 1000, options => run(new CollectingWritable(), options))
        const file = temporaryPath('stopped.xlsx')
        fs.writeFileSync(file, 'old')
        await assert.rejects(run(file, { maxCells: cells - 1 }), { code: 'LIMIT' })
        assert.equal(fs.readFileSync(file, 'utf8'), 'old')
        const sink = new CollectingWritable()
        await assert.rejects(run(sink, { maxCells: cells - 1 }), { code: 'LIMIT' })
        assert.equal(sink.destroyed, true)
        assert.equal(sink.writableFinished, false)
    })
}

const SPAN_ROWS = `<tr><td colspan="${WIDTH}">x</td></tr>`.repeat(50)
const spanTable = `<table>${SPAN_ROWS}</table>`
const SPAN_CELLS = 50 * WIDTH

const converts: [string, (options: object) => Promise<Uint8Array>][] = [
    ['convert', async options => await convert(spanTable, undefined, options) as Buffer],
    ['convertToBuffer', options => convertToBuffer(spanTable, options)],
    ['convertStream', async options => await convertStream(spanTable, undefined, options) as Buffer],
    ['XlsxTools.convertToBuffer', options => XlsxTools.convertToBuffer(spanTable, options)],
    ['TableToXlsx.convertToBuffer', options => TableToXlsx.convertToBuffer(spanTable, options)],
    ['convertToFile', async options => {
        const file = temporaryPath('table.xlsx')
        await convertToFile(spanTable, file, options)
        return fs.readFileSync(file)
    }],
    ['createStreamProcessor writeRow', async options => {
        const processor = createStreamProcessor(undefined, options)
        processor.writeHeader('<tr></tr>')
        for (let row = 0; row < 50; row++) processor.writeRow(`<tr><td colspan="${WIDTH}">x</td></tr>`)
        return await processor.finalize() as Buffer
    }],
    ['createStreamProcessor writeHeader', async options => {
        const processor = createStreamProcessor(undefined, options)
        processor.writeHeader(SPAN_ROWS)
        return await processor.finalize() as Buffer
    }],
    ['createStreamProcessor writeChunk', async options => {
        const processor = createStreamProcessor(undefined, options)
        processor.writeHeader('<tr></tr>')
        processor.writeChunk(SPAN_ROWS)
        return await processor.finalize() as Buffer
    }],
    ['createXlsxWriter writeChunk', async options => {
        const sink = new CollectingWritable()
        const writer = createXlsxWriter(sink, options)
        await writer.writeChunk(SPAN_ROWS)
        await writer.end()
        return sink.bytes
    }],
    ['createXlsxWriter writeHeader', async options => {
        const sink = new CollectingWritable()
        const writer = createXlsxWriter(sink, options)
        await writer.writeHeader(SPAN_ROWS)
        await writer.end()
        return sink.bytes
    }],
    ['createXlsxWriter on two sheets', async options => {
        const sink = new CollectingWritable()
        const writer = createXlsxWriter(sink, options)
        await writer.writeChunk(`<tr><td colspan="${WIDTH}">x</td></tr>`.repeat(25))
        await writer.addSheet('Second')
        await writer.writeChunk(`<tr><td colspan="${WIDTH}">x</td></tr>`.repeat(25))
        await writer.end()
        return sink.bytes
    }]
]

for (const [name, run] of converts) {
    test(`maxHtmlCells counts the cells that colspan makes in ${name}`, async () => {
        assert.equal(cellCount(await run({ maxHtmlCells: SPAN_CELLS })), SPAN_CELLS)
        await assert.rejects(run({ maxHtmlCells: SPAN_CELLS - 1 }), error => assertLimitError(error, 'maxHtmlCells', false))
        await assertStops('maxHtmlCells', 1000, run)
    })
}

const rowspanAttacks: [string, string, number][] = [
    ['a wide colspan in each row', `<table>${'<tr><td colspan="16384"></td></tr>'.repeat(3000)}</table>`, 16384],
    ['one tall and wide cell before short rows', `<table><tr><td colspan="16383" rowspan="65534"></td></tr>${'<tr><td>1</td></tr>'.repeat(3000)}</table>`, 16384],
    ['rowspan with empty rows', `<table><tr><td colspan="16384" rowspan="65534"></td></tr>${'<tr></tr>'.repeat(3000)}</table>`, 16384],
    ['one wide row after many narrow rows', `<table>${'<tr><td>1</td></tr>'.repeat(3000)}<tr><td colspan="16384"></td></tr></table>`, 16384]
]

for (const [name, html, width] of rowspanAttacks) {
    test(`maxHtmlCells stops ${name} before the cells are built`, async () => {
        const run = async () => {
            await assert.rejects(convertToBuffer(html, { maxHtmlCells: width * 10 }), { code: 'LIMIT' })
            const processor = createStreamProcessor(undefined, { maxHtmlCells: width * 10 })
            processor.writeHeader('<tr></tr>')
            if (!name.startsWith('one wide row')) assert.throws(() => processor.writeChunk(html), { code: 'LIMIT' })
        }
        await run()
        const { milliseconds } = await cpuTimed(run)
        assert.ok(milliseconds < 3000, `${milliseconds} ms`)
    })
}

test('rowspan and padding cells count the same as colspan cells', async () => {
    const html = '<table><tr><td rowspan="3">a</td><td>b</td><td>c</td></tr><tr><td>d</td></tr><tr></tr></table>'
    assert.equal(cellCount(await convertToBuffer(html, { maxHtmlCells: 9 })), 9)
    await assert.rejects(convertToBuffer(html, { maxHtmlCells: 8 }), { code: 'LIMIT' })
})

test('a stopped convert does not open or change the output file', async () => {
    for (const run of [convert, convertToFile, convertStream]) {
        const fresh = temporaryPath('fresh.xlsx')
        await assert.rejects(run(spanTable, fresh, { maxHtmlCells: 1 }), { code: 'LIMIT' })
        assert.equal(fs.existsSync(fresh), false)
        const old = temporaryPath('old.xlsx')
        fs.writeFileSync(old, 'old')
        await assert.rejects(run(spanTable, old, { maxHtmlCells: 1 }), (error: Error) => {
            assert.match(error.message, /^Failed to convert HTML to Excel/)
            assert.ok(error.cause instanceof WorkbookLimitError)
            return assertLimitError(error, 'maxHtmlCells', false)
        })
        assert.equal(fs.readFileSync(old, 'utf8'), 'old')
    }
})

test('a stopped stream processor and a stopped writer keep the old file', async () => {
    const processed = temporaryPath('processor.xlsx')
    fs.writeFileSync(processed, 'old')
    const processor = createStreamProcessor(processed, { maxHtmlCells: 150 })
    processor.writeHeader('<tr><th>a</th></tr>')
    assert.throws(() => processor.writeChunk(SPAN_ROWS), { code: 'LIMIT' })
    assert.equal(fs.readFileSync(processed, 'utf8'), 'old')

    const written = temporaryPath('writer.xlsx')
    fs.writeFileSync(written, 'old')
    const writer = createXlsxWriter(written, { maxHtmlCells: 150 })
    await assert.rejects(writer.writeChunk(SPAN_ROWS), { code: 'LIMIT' })
    assert.equal(fs.readFileSync(written, 'utf8'), 'old')

    const sink = new CollectingWritable()
    await assert.rejects(createXlsxWriter(sink, { maxHtmlCells: 150 }).writeChunk(SPAN_ROWS), { code: 'LIMIT' })
    assert.equal(sink.destroyed, true)
    assert.equal(sink.writableFinished, false)
})

test('maxHtmlCells of createXlsxWriter does not count writeRows and writeObjects', async () => {
    await withDefault('maxHtmlCells', 2, async () => {
        const sink = new CollectingWritable()
        const writer = createXlsxWriter(sink, { maxHtmlCells: 1 })
        await writer.writeHeader([{ cells: [{ value: 'a', colspan: 5 }] }])
        await writer.writeRows([{ cells: [{ value: 1 }, { value: 2 }] }])
        await writer.writeObjects([{ x: 1, y: 2 }])
        await writer.end()
        assert.equal(cellCount(sink.bytes), 15)
    })
})

test('a bad maxHtmlCells or maxCells is a TypeError before the output opens', async () => {
    const file = temporaryPath('bad.xlsx')
    for (const bad of [-1, NaN, -Infinity, '5' as unknown as number]) {
        const expected = { name: 'TypeError', message: /^maxCells must be/ }
        const htmlExpected = { name: 'TypeError', message: /^maxHtmlCells must be/ }
        await assert.rejects(convertToFile(spanTable, file, { maxHtmlCells: bad }), htmlExpected)
        await assert.rejects(convertStream(spanTable, file, { maxHtmlCells: bad }), htmlExpected)
        await assert.rejects(csvToXlsx(Buffer.from('a'), file, { maxCells: bad }), expected)
        await assert.rejects(jsonToXlsx(Buffer.from('{"a":1}'), file, { maxCells: bad }), expected)
        assert.throws(() => createXlsxWriter(file, { maxHtmlCells: bad }), htmlExpected)
        assert.throws(() => createStreamProcessor(file, { maxHtmlCells: bad }), htmlExpected)
    }
    assert.equal(fs.existsSync(file), false)
})

test('a limit of 0 lets no cell through', async () => {
    await assert.rejects(convertToBuffer('<table><tr><td>a</td></tr></table>', { maxHtmlCells: 0 }), { code: 'LIMIT' })
    await assert.rejects(csvToXlsx(Buffer.from('a'), new CollectingWritable(), { maxCells: 0 }), { code: 'LIMIT' })
    await assert.rejects(jsonToXlsx(Buffer.from('{"a":1}'), new CollectingWritable(), { maxCells: 0 }), { code: 'LIMIT' })
})
