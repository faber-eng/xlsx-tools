import { before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-template-memory-test')
const heapLimitMB = 48
const rowCount = 200000

before(() => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'bench', 'template-memory.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
})

function runChild(mode: string): { rows: number, afterGcMB: number[], peakHeapMB: number } {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-template-memory-'))
    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${heapLimitMB}`, '--expose-gc',
        path.join(compiledDirectory, 'bench', 'template-memory.js'), String(rowCount), path.join(folder, 'out.xlsx'), mode
    ], { encoding: 'utf8', timeout: 300000, env: { ...process.env, TMPDIR: folder, TEMP: folder, TMP: folder } })
    assert.equal(child.status, 0, child.stderr)
    assert.deepEqual(fs.readdirSync(folder), ['out.xlsx'])
    fs.rmSync(folder, { recursive: true, force: true })
    return JSON.parse(child.stdout.trim().split('\n').pop() as string)
}

function assertFlat(result: { rows: number, afterGcMB: number[] }): void {
    assert.equal(result.rows, rowCount)
    const steady = result.afterGcMB.slice(1)
    assert.ok(steady.length >= 4, `only ${steady.length} samples`)
    assert.ok(Math.max(...steady) - Math.min(...steady) < 6, `heap changed from ${Math.min(...steady)} to ${Math.max(...steady)} MB`)
}

test(`${rowCount} rows into a template with a chart, a table and conditional formatting complete with a ${heapLimitMB} MB heap limit and no temporary files left`, () => {
    assertFlat(runChild('one'))
})

test(`${rowCount} rows into two areas with a hidden name above them complete with a ${heapLimitMB} MB heap limit and no temporary files left`, () => {
    assertFlat(runChild('two'))
})
