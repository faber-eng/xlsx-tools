import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as path from 'path'

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-csv-writer-memory-test')
const heapLimitMB = 48
const rowCount = 1000000

test(`createCsvWriter: ${rowCount} rows with a ${heapLimitMB} MB heap limit and a slow destination`, () => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'bench', 'csv-writer-memory.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)

    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${heapLimitMB}`, '--expose-gc',
        path.join(compiledDirectory, 'bench', 'csv-writer-memory.js'), String(rowCount)
    ], { encoding: 'utf8', timeout: 240000 })
    assert.equal(child.status, 0, child.stderr)
    const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
    assert.equal(result.rows, rowCount + 1)
    assert.equal(result.written, result.bytes)

    const samples = result.samplesMB as number[]
    assert.ok(samples.length >= 8, `only ${samples.length} samples`)
    const steady = samples.slice(1)
    assert.ok(Math.max(...steady) - Math.min(...steady) < 3, `heap changed from ${Math.min(...steady)} to ${Math.max(...steady)} MB`)
    assert.ok(result.maxBuffered <= 16384 + 65536 + 4096, `${result.maxBuffered} bytes queued in the destination`)
})
