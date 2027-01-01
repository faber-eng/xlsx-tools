import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Writable } from 'stream'
import { strFromU8, unzipSync } from 'fflate'
import { WorkbookLimitError, createStreamProcessor, createXlsxWriter } from '../index'
import { RowInput } from '../src/table-layout'
import { MAX_MERGES_PER_SHEET, MergeList } from '../src/merge-list'
import { assertWithin, startClock } from './support/cpu-time'

function temporaryPath(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-safety-')), name)
}

function readPart(file: string, part: string): string {
    const content = unzipSync(fs.readFileSync(file))[part]
    if (!content) throw new Error(`${part} is not in the file`)
    return strFromU8(content)
}

function slowWritable(options: { emitClose?: boolean } = {}): Writable & { peakBuffered: number } {
    const writable = new Writable({
        highWaterMark: 16384,
        emitClose: options.emitClose ?? true,
        write(_chunk, _encoding, callback) {
            writable.peakBuffered = Math.max(writable.peakBuffered, writable.writableLength)
            setImmediate(callback)
        }
    }) as Writable & { peakBuffered: number }
    writable.peakBuffered = 0
    return writable
}

function randomRows(count: number): RowInput[] {
    const rows: RowInput[] = []
    for (let index = 0; index < count; index++) {
        rows.push({ cells: [{ value: Math.random().toString(36).repeat(6) }, { value: index }] })
    }
    return rows
}

test('a very large colspan stops at the last Excel column', async () => {
    const file = temporaryPath('colspan.xlsx')
    const writer = createXlsxWriter(file, { columnWidths: [10] })
    await writer.writeChunk('<tr><td colspan="1000000000">wide</td></tr><tr><td>1</td></tr>')
    await writer.end()
    const sheet = readPart(file, 'xl/worksheets/sheet1.xml')
    assert.match(sheet, /<mergeCell ref="A1:XFD1"\/>/)
})

test('a cell after the last Excel column fails with a clear error', async () => {
    const writer = createXlsxWriter(temporaryPath('too-wide.xlsx'))
    await assert.rejects(
        writer.writeChunk('<tr><td colspan="16384">a</td><td>b</td></tr>'),
        /Row 1 has more than 16384 columns/
    )
})

test('more cell styles than Excel allows fail with a clear error', async () => {
    const writer = createXlsxWriter(temporaryPath('styles.xlsx'), { columnWidths: [10] })
    const rows: RowInput[] = []
    for (let index = 0; index < 65500; index++) {
        rows.push({ cells: [{ value: 'x', style: { color: `#${index.toString(16).padStart(6, '0')}` } }] })
    }
    await assert.rejects(writer.writeRows(rows), error => {
        assert.ok(error instanceof WorkbookLimitError)
        assert.equal(error.code, 'LIMIT')
        assert.match(error.message, /more than 65490 different cell styles/)
        return true
    })
})

test('a number format longer than 255 characters fails with a clear error', async () => {
    const writer = createXlsxWriter(temporaryPath('format.xlsx'), { columnWidths: [10] })
    await assert.rejects(
        writer.writeChunk(`<tr><td data-type="number" data-format="${'0'.repeat(300)}">1</td></tr>`),
        /longer than 255 characters/
    )
})

test('one large batch does not fill the buffer of a slow output', async () => {
    const output = slowWritable()
    const writer = createXlsxWriter(output, { columnWidths: [30, 10] })
    await writer.writeRows(randomRows(100000))
    await writer.end()
    assert.ok(output.peakBuffered < 1024 * 1024, `peak buffer ${output.peakBuffered} bytes`)
})

test('calls without await run in order and add no listeners to the output', async () => {
    const warnings: string[] = []
    const onWarning = (warning: Error) => { warnings.push(warning.name) }
    process.on('warning', onWarning)
    const file = temporaryPath('no-await.xlsx')
    const fileOutput = fs.createWriteStream(file)
    const writer = createXlsxWriter(fileOutput, { columnWidths: [30, 10] })
    const calls: Promise<void>[] = []
    for (let batch = 0; batch < 50; batch++) {
        calls.push(writer.writeRows([{ cells: [{ value: `batch ${batch}` }, { value: batch }] }, ...randomRows(999)]))
    }
    await Promise.all(calls)
    await writer.end()
    await new Promise(resolve => setImmediate(resolve))
    process.off('warning', onWarning)
    assert.deepEqual(warnings, [])
    assert.equal(fileOutput.listenerCount('drain'), 0)
    const sheet = readPart(file, 'xl/worksheets/sheet1.xml')
    assert.ok(sheet.indexOf('batch 10<') < sheet.indexOf('batch 11<'))
    assert.match(sheet, /<row r="50000"/)
})

test('the writer removes its listeners from the output at the end', async () => {
    const output = slowWritable()
    const before = output.listenerCount('error')
    const writer = createXlsxWriter(output)
    await writer.writeRows(randomRows(10))
    await writer.end()
    assert.equal(output.listenerCount('error'), before)
    assert.equal(output.listenerCount('close'), 0)
})

test('abort does not wait for a close event that never comes', async () => {
    const output = slowWritable({ emitClose: false })
    const writer = createXlsxWriter(output)
    await writer.writeRows(randomRows(10))
    await writer.abort(new Error('stop'))
    assert.ok(output.destroyed)
})

test('a very long cell text keeps only the Excel maximum while the HTML is read', async () => {
    const file = temporaryPath('long-text.xlsx')
    const writer = createXlsxWriter(file, { columnWidths: [10] })
    await writer.writeChunk(`<tr><td>   ${'a'.repeat(5000000)}</td></tr>`)
    await writer.end()
    const text = readPart(file, 'xl/worksheets/sheet1.xml').match(/<t>(a+)<\/t>/)
    assert.equal(text?.[1].length, 32767)
})

test('the stream processor can stop and delete its output file', async () => {
    const file = temporaryPath('processor.xlsx')
    const processor = createStreamProcessor(file)
    processor.writeHeader('<tr><th>A</th></tr>')
    processor.writeChunk('<tr><td>1</td></tr>')
    await processor.abort(new Error('the database failed'))
    assert.equal(fs.existsSync(file), false)
})

test('many unclosed comments are a fast error and do not slow down the table check', async () => {
    const writer = createXlsxWriter(temporaryPath('comments.xlsx'))
    const clock = startClock()
    await assert.rejects(writer.writeChunk('<!--'.repeat(50000) + '<tr><td>1</td></tr>'), /ends inside a comment/)
    assertWithin(clock(), 2000)
})

test('merged cells keep their references at the last row and column, and stop with an error at the limit', () => {
    const merges = new MergeList()
    merges.add(0, 0, 1, 1)
    merges.add(1048574, 16382, 1048575, 16383)
    for (let index = 2; index < MAX_MERGES_PER_SHEET; index++) merges.add(index, 2, index, 3)

    assert.equal(merges.reference(0), 'A1:B2')
    assert.equal(merges.reference(1), 'XFC1048575:XFD1048576')
    assert.equal(merges.reference(300), 'C301:D301')
    assert.equal(merges.length, MAX_MERGES_PER_SHEET)
    assert.throws(() => merges.add(0, 0, 0, 1), /more than 1048576 merged cells/)
})
