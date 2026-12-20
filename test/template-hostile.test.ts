import { after, before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { openWorkbook } from '../index'
import { HOSTILE_SIZES, HostileKind, writeHostileTemplate } from './support/hostile-templates'

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-template-hostile-test')
const heapLimitMB = 48
const filledRows = 20000
const workFolder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-template-hostile-'))

interface ChildResult {
    rows?: number
    firstRow?: number
    movedRows?: number
    afterGcMB: number[]
    peakHeapMB: number
    error?: { name: string, code: string, message: string }
}

before(() => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'bench', 'template-hostile.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
})

after(() => {
    fs.rmSync(workFolder, { recursive: true, force: true })
})

function runChild(kind: HostileKind, heapMB = heapLimitMB): { result: ChildResult, output: string, temporary: string[] } {
    const folder = fs.mkdtempSync(path.join(workFolder, `${kind}-`))
    const input = path.join(folder, 'template.xlsx')
    const output = path.join(folder, 'out.xlsx')
    const temporaryFolder = path.join(folder, 'tmp')
    fs.mkdirSync(temporaryFolder)
    writeHostileTemplate(kind, input)
    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${heapMB}`, '--expose-gc',
        path.join(compiledDirectory, 'bench', 'template-hostile.js'), input, output, String(filledRows)
    ], { encoding: 'utf8', timeout: 300000, env: { ...process.env, TMPDIR: temporaryFolder, TEMP: temporaryFolder, TMP: temporaryFolder } })
    assert.equal(child.status, 0, child.stderr)
    const result = JSON.parse(child.stdout.trim().split('\n').pop() as string) as ChildResult
    if (process.env.TEMPLATE_HEAP_REPORT) console.log(`hostile ${kind}: peak ${result.peakHeapMB.toFixed(1)} MB, after gc ${result.afterGcMB.map(value => value.toFixed(1)).join(' ')}`)
    return { result, output, temporary: fs.readdirSync(temporaryFolder) }
}

function assertBounded(result: ChildResult, maxLiveMB: number): void {
    assert.equal(result.error, undefined, JSON.stringify(result.error))
    const steady = result.afterGcMB.slice(3, -1)
    assert.ok(steady.length >= 3, `only ${steady.length} samples`)
    assert.ok(Math.max(...steady) - Math.min(...steady) < 3, `heap changed from ${Math.min(...steady)} to ${Math.max(...steady)} MB`)
    assert.ok(Math.max(...result.afterGcMB) < maxLiveMB, `live heap ${Math.max(...result.afterGcMB)} MB`)
}

async function countRows(file: string): Promise<number> {
    const workbook = await openWorkbook(file)
    let count = 0
    for await (const row of workbook.rows(0)) {
        assert.ok(row.values !== undefined)
        count++
    }
    await workbook.close()
    return count
}

const CASES: { kind: HostileKind, label: string, firstRow: number, rowsInFile: number, maxLiveMB: number, heapMB?: number }[] = [
    { kind: 'strings', label: '1,000,000 shared strings are never loaded', firstRow: 5, rowsInFile: 1 + filledRows + 1, maxLiveMB: 12 },
    { kind: 'rowsAbove', label: '500,000 rows above the area stream through', firstRow: 500001, rowsInFile: 500000 + filledRows + 1, maxLiveMB: 12 },
    { kind: 'parts', label: '19,996 parts copy as raw bytes', firstRow: 5, rowsInFile: filledRows, maxLiveMB: 30 },
    { kind: 'names', label: '100,000 defined names stream through the workbook rewrite', firstRow: 5, rowsInFile: filledRows, maxLiveMB: 12 },
    { kind: 'masters', label: '60,000 open shared formula masters unshare', firstRow: 60001, rowsInFile: 60000 + filledRows + 60000, maxLiveMB: 42, heapMB: 64 },
    { kind: 'smallComments', label: '100,000 formula cells with a comment and a processing instruction before the formula', firstRow: 100001, rowsInFile: 100000 + filledRows, maxLiveMB: 12 }
]

for (const item of CASES) {
    const heapMB = item.heapMB ?? heapLimitMB
    test(`${item.label} with a ${heapMB} MB heap limit`, async () => {
        const { result, output, temporary } = runChild(item.kind, heapMB)
        assertBounded(result, item.maxLiveMB)
        assert.equal(result.rows, filledRows)
        assert.equal(result.firstRow, item.firstRow)
        assert.deepEqual(temporary, [])
        assert.equal(await countRows(output), item.rowsInFile)
    })
}

test(`a template row of 16,384 cells with long formulas is a LIMIT error with a ${heapLimitMB} MB heap limit`, () => {
    assert.equal(HOSTILE_SIZES.wideRow, 16384)
    const { result, temporary } = runChild('wideRow')
    assert.ok(result.error, 'no error')
    assert.equal(result.error.name, 'XlsxReadError')
    assert.equal(result.error.code, 'LIMIT')
    assert.ok(result.error.message.includes('area row has more than 1048576 characters'), result.error.message)
    assert.ok(result.peakHeapMB < 30, `peak heap ${result.peakHeapMB} MB`)
    assert.deepEqual(temporary, [])
})

test(`30 MB of comments after a held cell tag is a LIMIT error with a ${heapLimitMB} MB heap limit`, () => {
    assert.equal(HOSTILE_SIZES.heldComments, 30 * 1048576)
    const { result, temporary } = runChild('heldComments')
    assert.ok(result.error, 'no error')
    assert.equal(result.error.name, 'XlsxReadError')
    assert.equal(result.error.code, 'LIMIT')
    assert.ok(result.error.message.includes('more than 4194304 characters after a held tag'), result.error.message)
    assert.ok(result.peakHeapMB < 30, `peak heap ${result.peakHeapMB} MB`)
    assert.deepEqual(temporary, [])
})
