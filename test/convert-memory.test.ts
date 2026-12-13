import { before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as path from 'path'
import { createXlsxWriter } from '../index'
import { temporaryPath } from './support/convert-helpers'

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-convert-memory-test')
const heapLimitMB = 48
const rowCount = 200000
const stallRowSlack = 2000
let sourceFile = ''

before(async () => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'bench', 'convert-memory.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)

    sourceFile = temporaryPath('source.xlsx')
    const writer = createXlsxWriter(sourceFile)
    await writer.writeRows([{ cells: ['ID', 'Name', 'Email', 'Amount', 'Status'].map(value => ({ value })) }])
    for (let start = 0; start < rowCount; start += 1000) {
        const batch = []
        for (let index = start; index < start + 1000; index++) {
            batch.push({ cells: [index, `Customer ${index}`, `customer${index}@example.com`, (index * 13.37) % 10000, index % 2 === 0 ? 'paid' : 'open'].map(value => ({ value })) })
        }
        await writer.writeRows(batch)
    }
    await writer.end()
})

for (const mode of ['xlsx-csv', 'xlsx-ndjson', 'csv-xlsx', 'ndjson-xlsx']) {
    for (const speed of ['fast', 'slow']) {
        test(`${mode}: ${rowCount} rows with a ${heapLimitMB} MB heap limit, ${speed} destination`, () => {
            const child = spawnSync(process.execPath, [
                `--max-old-space-size=${heapLimitMB}`, '--expose-gc',
                path.join(compiledDirectory, 'bench', 'convert-memory.js'), mode, sourceFile, speed, String(rowCount)
            ], { encoding: 'utf8', timeout: 240000 })
            assert.equal(child.status, 0, child.stderr)
            const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
            assert.ok(result.rows >= rowCount)

            const samples = result.samplesMB as number[]
            assert.ok(samples.length >= 4, `only ${samples.length} samples`)
            const steady = samples.slice(1, -1)
            assert.ok(Math.max(...steady) - Math.min(...steady) < 3, `heap changed from ${Math.min(...steady)} to ${Math.max(...steady)} MB`)
            assert.ok(result.maxBuffered <= 16384 + 65536 + 4096, `${result.maxBuffered} bytes queued in the destination`)

            if (speed === 'slow' && mode.endsWith('-xlsx')) {
                assert.ok(result.producedAtStall > 0)
                const growth = result.producedAfterStall - result.producedAtStall
                assert.ok(growth <= stallRowSlack, `the source produced ${growth} rows while the destination was stopped`)
            }
        })
    }
}
