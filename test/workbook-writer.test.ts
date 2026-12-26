import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { randomBytes } from 'crypto'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { PassThrough, Writable } from 'stream'
import { BufferSink, WritableSink } from '../src/byte-sink'
import { openFileOutput } from '../src/file-output'
import { GridCell, SheetRowLimitError, WorkbookStreamWriter, columnWidths, rowHeight } from '../src/workbook-writer'
import { escapeXml, columnName } from '../src/xml'
import { readXlsx } from './support/read-xlsx'

function temporaryPath(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-')), name)
}

async function writeToBuffer(rows: GridCell[][], merges: [number, number, number, number][] = [], widthSampleRows?: number) {
    const sink = new BufferSink()
    const writer = new WorkbookStreamWriter(sink, { widthSampleRows })
    rows.forEach(row => writer.writeRow(row))
    merges.forEach(merge => writer.addMerge(...merge))
    await writer.finish()
    return { buffer: sink.toBuffer(), writer }
}

test('column names follow the Excel sequence', () => {
    assert.deepEqual([0, 25, 26, 51, 52, 701, 702, 16383].map(columnName), ['A', 'Z', 'AA', 'AZ', 'BA', 'ZZ', 'AAA', 'XFD'])
})

test('escapeXml escapes markup and removes characters that XML does not allow', () => {
    assert.equal(escapeXml('a & b < c > d "e"'), 'a &amp; b &lt; c &gt; d &quot;e&quot;')
    assert.equal(escapeXml('bell\u0007 tab\t newline\n'), 'bell tab\t newline\n')
    assert.equal(escapeXml('lone \uD800 surrogate, pair 😀'), 'lone  surrogate, pair 😀')
})

test('row height and column width use the rules of the current version', () => {
    assert.equal(rowHeight([{ value: 'short' }]), 15)
    assert.equal(rowHeight([{ value: 'Green 14', style: { fontSize: 14 } }]), 14 * 1.2)
    assert.equal(rowHeight([{ value: 'x'.repeat(75) }]), 3 * (11 * 1.2))
    assert.deepEqual(columnWidths([[{ value: 'Sales Report' }, { value: '' }]]), [14.83203125, 10.83203125])
    assert.equal(columnWidths([[{ value: 'x'.repeat(200) }]])[0], 50.83203125)
})

test('a cell has no fill unless backgroundColor is a color', async () => {
    const { buffer } = await writeToBuffer([[
        { value: 'default' },
        { value: 'none', style: { backgroundColor: 'none' } },
        { value: 'transparent', style: { backgroundColor: ' Transparent ' } },
        { value: 'white', style: { backgroundColor: '#fff' } },
        { value: 'yellow', style: { backgroundColor: 'FFFF00' } }
    ]])
    const fills = (await readXlsx(buffer)).rows[0].cells.map(cell => cell.style?.fill)
    assert.deepEqual(fills, [null, null, null, 'FFFFFF', 'FFFF00'])
})

test('the writer writes values, styles, widths, heights and merges', async () => {
    const header: GridCell = { value: 'Title', style: { backgroundColor: '007bff', color: 'FFFFFF', fontWeight: 'bold', fontSize: 16 } }
    const { buffer } = await writeToBuffer([
        [header, { value: '', style: header.style }],
        [{ value: 'a & <b>' }, { value: 42, style: { textAlign: 'right', borderStyle: 'none' } }]
    ], [[0, 0, 0, 1]])

    const sheet = readXlsx(buffer)
    assert.deepEqual(sheet.merges, ['A1:B1'])
    assert.deepEqual(sheet.columnWidths, [10.83203125, 10.83203125])
    assert.deepEqual(sheet.rows.map(row => row.height), [19.2, 15])

    const [title, filler] = sheet.rows[0].cells
    assert.equal(title.value, 'Title')
    assert.deepEqual(title.style, filler.style)
    assert.deepEqual(title.style?.font, { bold: true, size: 16, color: 'FFFFFF' })
    assert.equal(title.style?.fill, '007BFF')
    assert.equal(title.style?.border.top.style, 'thin')

    const [text, number] = sheet.rows[1].cells
    assert.equal(text.value, 'a & <b>')
    assert.equal(text.style?.fill, null)
    assert.deepEqual(text.style?.alignment, { horizontal: 'center', vertical: 'center', wrapText: true })
    assert.equal(number.value, '42')
    assert.equal(number.style?.alignment.horizontal, 'right')
    assert.equal(number.style?.border.top.style, null)
})

test('the style registry keeps one entry for each unique style', async () => {
    const rows: GridCell[][] = Array.from({ length: 5000 }, (_, index) => [
        { value: index, style: { backgroundColor: index % 2 ? 'FF9E54' : 'FFFFFF' } }
    ])
    const { writer } = await writeToBuffer(rows)
    assert.equal(writer.styleCount, 3)
})

test('rows after the width sample stream out with the same content', async () => {
    const rows: GridCell[][] = Array.from({ length: 25 }, (_, index) => [{ value: `row ${index}` }])
    const { buffer } = await writeToBuffer(rows, [], 4)
    const sheet = readXlsx(buffer)
    assert.equal(sheet.rows.length, 25)
    assert.equal(sheet.rows[24].index, 25)
    assert.equal(sheet.rows[24].cells[0].value, 'row 24')
})

test('the writer throws SheetRowLimitError before it writes a row past the limit', async () => {
    const writer = new WorkbookStreamWriter(new BufferSink(), { maxRows: 3 })
    for (let index = 0; index < 3; index++) writer.writeRow([{ value: index }])
    assert.throws(() => writer.writeRow([{ value: 'extra' }]), SheetRowLimitError)
    assert.equal(writer.rowCount, 3)
    assert.throws(() => writer.assertCanWrite(1), /holds 3 rows at most/)
})

test('abort removes the partial file', async () => {
    for (const createSink of [(target: string) => openFileOutput(target, { syncWrites: true }), (target: string) => openFileOutput(target)]) {
        const target = temporaryPath('partial.xlsx')
        const writer = new WorkbookStreamWriter(createSink(target), { widthSampleRows: 1 })
        writer.writeRow([{ value: 'x'.repeat(100000) }])
        await writer.flushed()
        await writer.abort()
        assert.equal(fs.existsSync(target), false)
    }
})

test('the sync file sink and the stream sink make files that open', async () => {
    for (const createSink of [(target: string) => openFileOutput(target, { syncWrites: true }), (target: string) => openFileOutput(target)]) {
        const target = temporaryPath('complete.xlsx')
        const writer = new WorkbookStreamWriter(createSink(target))
        writer.writeRow([{ value: 'hello' }])
        await writer.finish()
        assert.equal(readXlsx(fs.readFileSync(target)).rows[0].cells[0].value, 'hello')
    }
})

test('flushed waits for a slow output to drain', async () => {
    let releaseWrite: (() => void) | undefined
    const slowOutput = new Writable({
        highWaterMark: 1024,
        write(_chunk, _encoding, callback) { releaseWrite = callback }
    })
    const writer = new WorkbookStreamWriter(new WritableSink(slowOutput), { widthSampleRows: 1 })
    for (let index = 0; index < 50; index++) writer.writeRow([{ value: randomBytes(1000).toString('hex') }])

    let drained = false
    const waiting = writer.flushed().then(() => { drained = true })
    await new Promise(resolve => setImmediate(resolve))
    assert.equal(drained, false)

    while (!drained) {
        releaseWrite?.()
        await new Promise(resolve => setImmediate(resolve))
    }
    await waiting
    await writer.abort()
})

test('flushed rejects when the output fails', async () => {
    const output = new PassThrough({ highWaterMark: 16 })
    const writer = new WorkbookStreamWriter(new WritableSink(output), { widthSampleRows: 1 })
    for (let index = 0; index < 3; index++) writer.writeRow([{ value: randomBytes(16000).toString('hex') }])
    const waiting = writer.flushed()
    output.destroy(new Error('disk full'))
    await assert.rejects(waiting, /disk full/)
})

test('a WritableSink rejects writes after the output closes without an error', async () => {
    const output = new PassThrough()
    const sink = new WritableSink(output)
    output.destroy()
    await new Promise(resolve => setImmediate(resolve))
    assert.throws(() => sink.write(new Uint8Array([1])), /output closed/)
    await assert.rejects(sink.flushed(), /output closed/)
})

test('row height stops at the Excel maximum of 409.5 points', () => {
    assert.equal(rowHeight([{ value: 'x'.repeat(30000) }]), 409.5)
})

test('cell text longer than the Excel limit is cut to 32,767 characters', async () => {
    const sink = new BufferSink()
    const writer = new WorkbookStreamWriter(sink)
    writer.writeRow([{ value: 'a'.repeat(40000) }])
    await writer.finish()
    assert.equal(readXlsx(sink.toBuffer()).rows[0].cells[0].value.length, 32767)
})

test('skipRows keeps the row numbers inside and after the width sample, and counts toward the row limit', async () => {
    for (const widthSampleRows of [2, 1000]) {
        const sink = new BufferSink()
        const writer = new WorkbookStreamWriter(sink, { widthSampleRows, maxRows: 1000 })
        writer.writeRow([{ value: 'a' }])
        writer.skipRows(10)
        writer.writeRow([{ value: 'b' }, { value: null, extra: { omitted: true } }, { value: 'c' }])
        writer.skipRows(100)
        writer.writeRow([{ value: 'd' }])
        writer.skipRows(100)
        writer.writeRow([{ value: 'e' }])
        assert.equal(writer.rowCount, 214)
        assert.throws(() => writer.skipRows(787), SheetRowLimitError)
        await writer.finish()
        const sheet = await readXlsx(sink.toBuffer())
        assert.deepEqual(sheet.rows.map(row => row.index), [1, 12, 113, 214])
        assert.deepEqual(sheet.rows[1].cells.map(cell => cell.value), ['b', 'c'])
    }
})
