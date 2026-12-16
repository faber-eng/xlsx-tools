import { before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as path from 'path'
import { BufferSink } from '../src/byte-sink'
import { GridCell, WIDTH_SAMPLE_CELLS, WIDTH_SAMPLE_CHARS, WorkbookStreamWriter } from '../src/workbook-writer'
import { readRows } from '../index'
import { temporaryPath } from './support/convert-helpers'

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-width-sample-test')
const heapLimitMB = 64
const rowCount = 1000
const fieldCount = 16384

before(() => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'test', 'support', 'wide-csv-child.ts'), path.join(repositoryRoot, 'test', 'support', 'wide-json-child.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
})

test(`csvToXlsx of ${rowCount} rows with ${fieldCount} fields runs under a ${heapLimitMB} MB heap limit`, async () => {
    const output = temporaryPath('wide.xlsx')
    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${heapLimitMB}`, '--expose-gc',
        path.join(compiledDirectory, 'test', 'support', 'wide-csv-child.js'), output, String(rowCount), String(fieldCount)
    ], { encoding: 'utf8', timeout: 300000 })
    assert.equal(child.status, 0, child.stderr.slice(0, 600))
    const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
    assert.equal(result.rows, rowCount)
    const samples = result.afterGcMB as number[]
    assert.ok(samples.length >= 5)
    const worst = Math.max(...samples)
    assert.ok(worst < 40, `live heap reached ${worst} MB`)

    let rows = 0
    for await (const row of readRows(output)) {
        if (rows === 0) {
            assert.equal(row.values.length, fieldCount)
            assert.equal(row.values[fieldCount - 1], 'a')
        }
        rows++
    }
    assert.equal(rows, rowCount)
})

test('jsonToXlsx of 300 objects with 16,384 keys runs under a 64 MB heap limit', async () => {
    const output = temporaryPath('wide-json.xlsx')
    const objects = 300
    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${heapLimitMB}`, '--expose-gc',
        path.join(compiledDirectory, 'test', 'support', 'wide-json-child.js'), output, String(objects), String(fieldCount)
    ], { encoding: 'utf8', timeout: 300000 })
    assert.equal(child.status, 0, child.stderr.slice(0, 600))
    const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
    assert.equal(result.rows, objects)
    const samples = result.afterGcMB as number[]
    assert.ok(samples.length >= 5)
    const worst = Math.max(...samples)
    assert.ok(worst < 40, `live heap reached ${worst} MB`)

    let rows = 0
    for await (const row of readRows(output)) {
        if (rows === 0) assert.equal(row.values.length, fieldCount)
        if (++rows === 3) break
    }
    assert.equal(rows, 3)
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
