import { before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as path from 'path'
import { Writable } from 'stream'
import { unzipSync } from 'fflate'
import { BufferSink } from '../src/byte-sink'
import { GridCell, WIDTH_SAMPLE_CELLS, WIDTH_SAMPLE_CHARS, WorkbookStreamWriter } from '../src/workbook-writer'
import { ConvertError, createXlsxWriter, csvToXlsx, jsonToXlsx, readRows } from '../index'
import { temporaryPath } from './support/convert-helpers'

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-width-sample-test')
const heapLimitMB = 64
const liveHeapLimitMB = 40
const fieldCount = 16384
const childFiles = ['wide-csv-child', 'wide-json-child', 'xls-wide-child', 'json-record-child', 'long-field-child']

interface ChildResult {
    status: number | null
    stdout: string
    stderr: string
}

before(() => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        ...childFiles.map(name => path.join(repositoryRoot, 'test', 'support', `${name}.ts`))
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
})

function runChild(name: string, heapMB: number, args: string[]): ChildResult {
    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${heapMB}`,
        path.join(compiledDirectory, 'test', 'support', `${name}.js`), ...args
    ], { encoding: 'utf8', timeout: 300000 })
    return { status: child.status, stdout: child.stdout, stderr: child.stderr }
}

function resultOf(child: ChildResult): { rows: number, afterGcMB: number[] } {
    assert.equal(child.status, 0, child.stderr.slice(0, 600))
    return JSON.parse(child.stdout.trim().split('\n').pop() as string)
}

function assertLiveHeap(samples: number[]): void {
    assert.ok(samples.length >= 8)
    const worst = Math.max(...samples)
    assert.ok(worst < liveHeapLimitMB, `live heap reached ${worst} MB`)
}

async function firstRows(file: string, count: number): Promise<number[]> {
    const widths: number[] = []
    for await (const row of readRows(file)) {
        widths.push(row.values.length)
        if (widths.length === count) break
    }
    return widths
}

function columnLabel(index: number): string {
    let label = ''
    for (let value = index + 1; value > 0; value = Math.floor((value - 1) / 26)) label = String.fromCharCode(65 + ((value - 1) % 26)) + label
    return label
}

test('csvToXlsx of 200 rows with 16,384 fields runs under a 64 MB heap limit', async () => {
    const output = temporaryPath('wide.xlsx')
    const result = resultOf(runChild('wide-csv-child', heapLimitMB, [output, '200', String(fieldCount)]))
    assert.equal(result.rows, 200)
    assertLiveHeap(result.afterGcMB)
    assert.deepEqual(await firstRows(output, 2), [fieldCount, fieldCount])
})

test('csvToXlsx of 20 rows with 200 fields of 32,000 characters runs under a 64 MB heap limit', async () => {
    const output = temporaryPath('long-text.xlsx')
    const result = resultOf(runChild('wide-csv-child', heapLimitMB, [output, '20', '200', '32000']))
    assert.equal(result.rows, 20)
    assertLiveHeap(result.afterGcMB)
    assert.deepEqual(await firstRows(output, 1), [200])
})

test('jsonToXlsx of 300 objects with 16,384 keys runs under a 64 MB heap limit', async () => {
    const output = temporaryPath('wide-json.xlsx')
    const result = resultOf(runChild('wide-json-child', heapLimitMB, [output, '300', String(fieldCount)]))
    assert.equal(result.rows, 300)
    assertLiveHeap(result.afterGcMB)
    assert.deepEqual(await firstRows(output, 3), [fieldCount, fieldCount, fieldCount])
})

test('xlsToXlsx of a source with 16,384 columns runs under a 64 MB heap limit', async () => {
    const source = temporaryPath('wide-source.xlsx')
    const writer = createXlsxWriter(source)
    for (let row = 0; row < 120; row++) {
        const cells = new Array(fieldCount)
        for (let column = 0; column < fieldCount; column++) cells[column] = { value: 'a' }
        await writer.writeRows([{ cells }])
    }
    await writer.end()
    const output = temporaryPath('wide-copy.xlsx')
    const result = resultOf(runChild('xls-wide-child', heapLimitMB, [source, output]))
    assert.equal(result.rows, 120)
    assertLiveHeap(result.afterGcMB)
    assert.deepEqual(await firstRows(output, 2), [fieldCount, fieldCount])
})

test('one JSON object with 1,048,000 values runs under a 64 MB heap limit', () => {
    for (const kind of ['array', 'object']) {
        const child = runChild('json-record-child', heapLimitMB, [temporaryPath(`${kind}.xlsx`), kind, '524000'])
        assert.equal(child.status, 0, child.stderr.slice(0, 600))
    }
})

test('one JSON object with more than 1,048,576 values fails with RECORD_TOO_LARGE', async () => {
    const input = Buffer.from(`{"a":[${'[],'.repeat(600000)}0]}\n`)
    await assert.rejects(jsonToXlsx(input, temporaryPath('large.xlsx'), { format: 'ndjson' }), (error: unknown) => {
        assert.ok(error instanceof ConvertError)
        assert.equal(error.code, 'RECORD_TOO_LARGE')
        assert.match(error.message, /more than 1048576 values/)
        return true
    })
})

test('commas and braces inside JSON strings are not values', async () => {
    const input = Buffer.from(JSON.stringify({ a: ',{['.repeat(400000) }) + '\n')
    const output = temporaryPath('strings.xlsx')
    await jsonToXlsx(input, output, { format: 'ndjson' })
    assert.deepEqual(await firstRows(output, 2), [1, 1])
})

test('a CSV record of 1,000 long fields of ampersands runs under a 128 MB heap limit and the row XML is exact', () => {
    const output = temporaryPath('ampersands.xlsx')
    const child = runChild('long-field-child', 128, [output, '1000'])
    assert.equal(child.status, 0, child.stderr.slice(0, 600))
    const sheet = Buffer.from(unzipSync(new Uint8Array(fs.readFileSync(output)))['xl/worksheets/sheet1.xml']).toString('utf8')
    const open = /<row r="1" ht="[^"]+" customHeight="1">/.exec(sheet)
    assert.ok(open)
    const style = /<c r="A1" s="(\d+)"/.exec(sheet)
    assert.ok(style)
    const text = '&amp;'.repeat(32760)
    let position = open.index + open[0].length
    for (let column = 0; column < 1000; column++) {
        const expected: string = `<c r="${columnLabel(column)}1" s="${style[1]}" t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`
        assert.equal(sheet.startsWith(expected, position), true, `cell ${column}`)
        position += expected.length
    }
    assert.equal(sheet.startsWith('</row>', position), true)
})

test('a ragged CSV file makes the writer wait for the output, and the output buffer stays small', async () => {
    const rows = 200
    const input = Buffer.from(','.repeat(16383) + '\n' + 'a\n'.repeat(rows))
    let peakBuffered = 0
    const sink = new Writable({
        highWaterMark: 16384,
        write(_chunk, _encoding, callback): void {
            peakBuffered = Math.max(peakBuffered, this.writableLength)
            setImmediate(callback)
        }
    })
    const result = await csvToXlsx(input, sink, { header: false })
    assert.equal(result.rows, rows + 1)
    assert.ok(peakBuffered < 2 * 1048576, `the output buffer reached ${peakBuffered} bytes`)
})

function textRow(cells: number, text: string): GridCell[] {
    const row: GridCell[] = []
    for (let index = 0; index < cells; index++) row.push({ value: text })
    return row
}

function rowsBeforeSheetData(rowTotal: number, cells: number, text: string): number {
    const sink = new BufferSink()
    const writer = new WorkbookStreamWriter(sink, { widthSampleRows: 100000 })
    const probe = writer as unknown as { sheet: { sampleRows: unknown[] | undefined } }
    for (let index = 1; index <= rowTotal; index++) {
        writer.writeRow(textRow(cells, text))
        if (probe.sheet.sampleRows === undefined) return index
    }
    return -1
}

test('the width sample starts the sheet data at the cell budget', () => {
    const cells = 4096
    assert.equal(WIDTH_SAMPLE_CELLS % cells, 0)
    assert.equal(rowsBeforeSheetData(100, cells, 'a'), WIDTH_SAMPLE_CELLS / cells)
    assert.equal(rowsBeforeSheetData(100, cells - 1, 'a'), Math.ceil(WIDTH_SAMPLE_CELLS / (cells - 1)))
})

test('the width sample starts the sheet data at the character budget', () => {
    const length = 1024
    assert.equal(WIDTH_SAMPLE_CHARS % length, 0)
    assert.equal(rowsBeforeSheetData(5000, 1, 'a'.repeat(length)), WIDTH_SAMPLE_CHARS / length)
    assert.equal(rowsBeforeSheetData(5000, 1, 'a'.repeat(length - 1)), Math.ceil(WIDTH_SAMPLE_CHARS / (length - 1)))
})

test('a sheet under the budget keeps the sample of 1,000 rows', () => {
    const sink = new BufferSink()
    const writer = new WorkbookStreamWriter(sink, {})
    const probe = writer as unknown as { sheet: { sampleRows: unknown[] | undefined } }
    for (let index = 1; index <= 999; index++) writer.writeRow(textRow(10, 'abc'))
    assert.ok(probe.sheet.sampleRows)
    writer.writeRow(textRow(10, 'abc'))
    assert.equal(probe.sheet.sampleRows, undefined)
})
