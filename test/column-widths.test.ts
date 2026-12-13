import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { PassThrough, Readable } from 'stream'
import { unzipSync } from 'fflate'
import { createXlsxWriter } from '../index'
import { readXlsx } from './support/read-xlsx'

function temporaryPath(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-widths-')), name)
}

function sheetPaths(data: Uint8Array): string[] {
    const names: string[] = []
    for (const name of Object.keys(unzipSync(data))) {
        if (name.startsWith('xl/worksheets/sheet')) names.push(name)
    }
    return names.sort()
}

test('columnWidths sets the width of each column and the writer does not calculate them', async () => {
    const target = temporaryPath('fixed.xlsx')
    const writer = createXlsxWriter(target, { columnWidths: [8, 40.5] })
    await writer.writeHeader('<tr><th>No</th><th>Error</th><th>Extra</th></tr>')
    await writer.writeRows([{ cells: [{ value: 1 }, { value: 'x'.repeat(200) }, { value: 'y'.repeat(80) }] }])
    await writer.end()
    const sheet = readXlsx(fs.readFileSync(target))
    assert.deepEqual(sheet.columnWidths, [8, 40.5])
    assert.deepEqual(sheet.rows.map(row => row.cells.length), [3, 3])
})

test('columnWidths writes the first rows at once and does not hold them back', async () => {
    const output = new PassThrough()
    let received = 0
    output.on('data', chunk => { received += chunk.length })
    const writer = createXlsxWriter(output, { columnWidths: [10] })
    for (let batch = 0; batch < 20 && received === 0; batch++) {
        const rows = []
        for (let index = 0; index < 500; index++) rows.push({ cells: [{ value: `row ${batch} ${index} ${'z'.repeat(40)}` }] })
        await writer.writeRows(rows)
        await new Promise(resolve => setImmediate(resolve))
    }
    assert.ok(received > 0)
    await writer.abort()
})

test('addSheet columnWidths applies to that sheet only', async () => {
    const target = temporaryPath('sheets.xlsx')
    const writer = createXlsxWriter(target, { columnWidths: [30] })
    await writer.writeRows([{ cells: [{ value: 'a' }] }])
    await writer.addSheet('Errors', { columnWidths: [12, 60] })
    await writer.writeRows([{ cells: [{ value: 'b' }, { value: 'c' }] }])
    await writer.addSheet('Auto')
    await writer.writeRows([{ cells: [{ value: 'd' }] }])
    await writer.end()
    const data = fs.readFileSync(target)
    const widths = sheetPaths(data).map(sheetPath => readXlsx(data, sheetPath).columnWidths)
    assert.deepEqual(widths, [[30], [12, 60], [10.83203125]])
})

test('addSheet before the first row keeps the columnWidths of the writer', async () => {
    const target = temporaryPath('first.xlsx')
    const writer = createXlsxWriter(target, { columnWidths: [25] })
    await writer.addSheet('Data')
    await writer.writeRows([{ cells: [{ value: 'a' }] }])
    await writer.end()
    assert.deepEqual(readXlsx(fs.readFileSync(target)).columnWidths, [25])
})

test('a column width that Excel cannot use is an error before the file opens', async () => {
    const target = temporaryPath('bad.xlsx')
    assert.throws(() => createXlsxWriter(target, { columnWidths: [10, 0] }), /Column width 2 must be a number/)
    assert.throws(() => createXlsxWriter(target, { columnWidths: [256] }), /Column width 1/)
    assert.throws(() => createXlsxWriter(target, { columnWidths: [Number.NaN] }), /Column width 1/)
    assert.equal(fs.existsSync(target), false)

    const writer = createXlsxWriter(new PassThrough())
    await assert.rejects(writer.addSheet('Bad', { columnWidths: [-1] }), /Column width 1/)
})

async function readToEnd(output: PassThrough): Promise<string> {
    const reader = (Readable.toWeb(output) as ReadableStream<Uint8Array>).getReader()
    try {
        let chunk = await reader.read()
        while (!chunk.done) chunk = await reader.read()
        return 'complete'
    } catch (error) {
        return (error as Error).message
    }
}

test('abort gives its error to the reader of a Writable output', async () => {
    const output = new PassThrough()
    const reading = readToEnd(output)
    const writer = createXlsxWriter(output, { widthSampleRows: 1 })
    await writer.writeRows([{ cells: [{ value: 'x'.repeat(100000) }] }])
    await writer.abort(new Error('database failed'))
    assert.equal(await reading, 'database failed')
})

test('abort without an error still gives an error to the reader', async () => {
    const output = new PassThrough()
    const reading = readToEnd(output)
    const writer = createXlsxWriter(output)
    await writer.writeRows([{ cells: [{ value: 'a' }] }])
    await writer.abort()
    assert.equal(await reading, 'The export stopped before it was complete')
})

test('a failed write gives its error to the reader', async () => {
    const output = new PassThrough()
    const reading = readToEnd(output)
    const writer = createXlsxWriter(output, { maxRows: 1 })
    await assert.rejects(writer.writeRows([{ cells: [{ value: 'a' }] }, { cells: [{ value: 'b' }] }]))
    assert.match(await reading, /A sheet holds 1 rows at most/)
})
