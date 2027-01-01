import { after, before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { createXlsxWriter, openWorkbook, readObjects, readRows, ReadRow, ReadObject, XlsxReadError } from '../index'
import './support/late-code'
import { buildXlsx, sheetXml } from './support/build-xlsx'
import { assertWithin, startClock } from './support/cpu-time'

function numberRows(count: number): string {
    let rows = ''
    for (let row = 1; row <= count; row++) rows += `<row r="${row}"><c r="A${row}" t="inlineStr"><is><t>k${row}</t></is></c><c r="B${row}"><v>${row}</v></c></row>`
    return rows
}

const madeFolders: string[] = []

after(() => {
    for (const folder of madeFolders) fs.rmSync(folder, { recursive: true, force: true })
})

function temporaryDirectory(): string {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-toarray-'))
    madeFolders.push(folder)
    return folder
}

function temporaryReadFiles(): string[] {
    const found: string[] = []
    for (const name of fs.readdirSync(os.tmpdir())) if (name.startsWith('xlsx-tools-read-') && !name.startsWith('xlsx-tools-read-test-')) found.push(name)
    return found
}

test('toArray collects the rows, and for await gives the same rows', async () => {
    const file = buildXlsx(sheetXml(numberRows(5)))
    const collected: ReadRow[] = await readRows(file).toArray()
    const streamed: ReadRow[] = []
    for await (const row of readRows(file)) streamed.push(row)
    assert.deepEqual(collected, streamed)
    assert.equal(collected.length, 5)
    assert.deepEqual(collected[2].values, ['k3', 3])
})

test('toArray on readObjects gives objects', async () => {
    const file = buildXlsx(sheetXml(numberRows(4)))
    const objects: ReadObject[] = await readObjects(file).toArray()
    assert.deepEqual(objects, [{ k1: 'k2', 1: 2 }, { k1: 'k3', 1: 3 }, { k1: 'k4', 1: 4 }])
})

test('the result of readRows still works with next() and Symbol.asyncIterator', async () => {
    const stream = readRows(buildXlsx(sheetXml(numberRows(3))))
    assert.equal(stream[Symbol.asyncIterator](), stream)
    const first = await stream.next()
    assert.equal(first.done, false)
    assert.equal((first.value as ReadRow).number, 1)
    const done = await stream.return(undefined)
    assert.equal(done.done, true)
})

test('the workbook streams have toArray', async () => {
    const workbook = await openWorkbook(buildXlsx(sheetXml(numberRows(3))))
    try {
        assert.equal((await workbook.rows(0).toArray()).length, 3)
        assert.equal((await workbook.rows(0, { formulas: true }).toArray()).length, 3)
        assert.equal((await workbook.objects(0).toArray()).length, 2)
        assert.equal((await workbook.rows(undefined, { maxSharedStringBytes: 10 }).toArray({ maxRows: 3 })).length, 3)
    } finally {
        await workbook.close()
    }
})

test('toArray works on HTML and tab-separated text', async () => {
    assert.equal((await readRows(Buffer.from('<table><tr><td>a<tr><td>b</table>')).toArray()).length, 2)
    assert.equal((await readRows(Buffer.from('a\tb\nc\td\n')).toArray()).length, 2)
})

test('past maxRows, toArray throws LIMIT with a clear message', async () => {
    const file = buildXlsx(sheetXml(numberRows(10)))
    assert.equal((await readRows(file).toArray({ maxRows: 10 })).length, 10)
    await assert.rejects(readRows(file).toArray({ maxRows: 9 }), (error: XlsxReadError) => {
        assert.ok(error instanceof XlsxReadError)
        assert.equal(error.code, 'LIMIT')
        assert.match(error.message, /more than 9 rows/)
        assert.match(error.message, /maxRows/)
        assert.match(error.message, /for await/)
        return true
    })
    await assert.rejects(readObjects(file).toArray({ maxRows: 3 }), { code: 'LIMIT' })
})

test('the default maxRows is 100,000', async () => {
    const file = buildXlsx(sheetXml(numberRows(100001)))
    await assert.rejects(readRows(file).toArray(), { code: 'LIMIT', message: /more than 100000 rows/ })
    assert.equal((await readRows(file).toArray({ maxRows: 100001 })).length, 100001)
})

test('a bad maxRows is a TypeError', async () => {
    const file = buildXlsx(sheetXml(numberRows(3)))
    for (const value of [0, -1, 1.5, NaN, Infinity, 1048577, '5' as unknown as number, null as unknown as number]) {
        await assert.rejects(readRows(file).toArray({ maxRows: value }), TypeError, String(value))
    }
    assert.equal((await readRows(file).toArray({ maxRows: 1048576 })).length, 3)
    assert.equal((await readRows(file).toArray({})).length, 3)
})

test('toArray closes a stream source on success, and on LIMIT', async () => {
    const file = path.join(temporaryDirectory(), 'many.xlsx')
    fs.writeFileSync(file, buildXlsx(sheetXml(numberRows(2000))))
    const before = temporaryReadFiles()

    const streams: fs.ReadStream[] = []
    const open = (): fs.ReadStream => {
        const stream = fs.createReadStream(file)
        streams.push(stream)
        return stream
    }
    assert.equal((await readRows(open()).toArray()).length, 2000)
    await assert.rejects(readRows(open()).toArray({ maxRows: 5 }), { code: 'LIMIT' })
    for (const stream of streams) assert.equal(stream.closed || stream.destroyed, true)
    assert.deepEqual(temporaryReadFiles(), before)
})

test('toArray stops reading at the limit and does not read the rest of the file', async () => {
    const file = buildXlsx(sheetXml(numberRows(50000)))
    const clock = startClock()
    await assert.rejects(readRows(file).toArray({ maxRows: 10 }), { code: 'LIMIT' })
    assertWithin(clock(), 3000)
})

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-to-array-test')
let largeFile = ''

before(async () => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'test', 'support', 'to-array-child.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
    largeFile = path.join(temporaryDirectory(), 'large.xlsx')
    const writer = createXlsxWriter(largeFile)
    for (let start = 0; start < 200000; start += 1000) {
        const batch = []
        for (let index = start; index < start + 1000; index++) batch.push({ cells: [{ value: `Customer ${index}` }, { value: index }, { value: 'paid' }] })
        await writer.writeRows(batch)
    }
    await writer.end()
})

test('toArray with a small maxRows on a 200,000 row sheet stays flat with a 48 MB heap and fails with LIMIT', () => {
    const child = spawnSync(process.execPath, [
        '--max-old-space-size=48', '--expose-gc',
        path.join(compiledDirectory, 'test', 'support', 'to-array-child.js'), largeFile
    ], { encoding: 'utf8', timeout: 180000 })
    assert.equal(child.status, 0, child.stderr)
    const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
    assert.deepEqual(result.codes, ['LIMIT', 'LIMIT'])
    assert.ok(result.growthMB < 4, `memory grew by ${result.growthMB} MB`)
})
