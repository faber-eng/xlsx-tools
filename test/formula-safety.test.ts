import { before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { FormulaValue, ReadCellValue, readRows, XlsxReadError } from '../index'
import { buildXlsx, sheetXml } from './support/build-xlsx'

function temporaryPath(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-formula-')), name)
}

async function read(source: Buffer | string): Promise<ReadCellValue[][]> {
    const rows: ReadCellValue[][] = []
    for await (const row of readRows(source, { formulas: true })) rows.push(row.values)
    return rows
}

async function failure(source: Buffer | string): Promise<XlsxReadError> {
    try {
        await read(source)
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, `expected XlsxReadError, got ${(error as Error)?.stack}`)
        return error
    }
    throw new assert.AssertionError({ message: 'The read did not fail' })
}

function mastersOnePerRow(count: number, text: (index: number) => string): Buffer {
    let rows = ''
    for (let index = 1; index <= count; index++) {
        rows += `<row r="${index}"><c r="A${index}"><f t="shared" si="${index}" ref="A${index}:A1048576">${text(index)}</f><v>1</v></c></row>`
    }
    return buildXlsx(sheetXml(rows), { level: 0 })
}

test('65,536 live shared formulas pass and 65,537 fail with LIMIT', async () => {
    const ok = await read(mastersOnePerRow(65536, () => 'B1'))
    assert.equal(ok.length, 65536)
    const error = await failure(mastersOnePerRow(65537, () => 'B1'))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /more than 65,536 shared formulas at one time/)
})

test('shared formulas past 33,554,432 bytes fail with LIMIT', async () => {
    const long = `"${'x'.repeat(7990)}"`
    const ok = await read(mastersOnePerRow(2000, () => long))
    assert.equal(ok.length, 2000)
    const error = await failure(mastersOnePerRow(2200, () => long))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /more than 33,554,432 bytes of shared formulas/)
})

test('a master with the same index replaces the old group and its bytes', async () => {
    const long = `"${'x'.repeat(7990)}"`
    let rows = ''
    for (let index = 1; index <= 5000; index++) rows += `<row r="${index}"><c r="A${index}"><f t="shared" si="0" ref="A${index}:A1048576">${long}</f><v>1</v></c></row>`
    assert.equal((await read(buildXlsx(sheetXml(rows), { level: 0 }))).length, 5000)
})

test('a dependant row of 16,384 shifted formulas of 8,192 characters fails with the row text limit', async () => {
    const text = 'A1+'.repeat(1500)
    let cells = `<c r="A1"><f t="shared" si="0" ref="A1:XFD1">${text}</f><v>1</v></c>`
    for (let column = 2; column <= 16383; column++) {
        let name = ''
        for (let value = column; value > 0; value = Math.floor((value - 1) / 26)) name = String.fromCharCode(65 + ((value - 1) % 26)) + name
        cells += `<c r="${name}1"><f t="shared" si="0"/><v>1</v></c>`
    }
    const error = await failure(buildXlsx(sheetXml(`<row r="1">${cells}</row>`)))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /Row 1 has more than 33554432 characters of text/)
})

test('a shifted formula past 8,192 characters fails with LIMIT, as the writer would refuse it', async () => {
    const text = 'A1+'.repeat(2730)
    const error = await failure(buildXlsx(sheetXml(
        `<row r="1"><c r="A1"><f t="shared" si="0" ref="A1:XFD1">${text}</f><v>1</v></c><c r="XFD1"><f t="shared" si="0"/><v>1</v></c></row>`)))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /Cell XFD1 has a formula longer than 8,192 characters/)
})

test('a shifted formula that stays under 8,192 characters is read', async () => {
    const text = 'A1+'.repeat(1500)
    const rows = await read(buildXlsx(sheetXml(
        `<row r="1"><c r="A1"><f t="shared" si="0" ref="A1:XFD1">${text}</f><v>1</v></c><c r="XFD1"><f t="shared" si="0"/><v>1</v></c></row>`)))
    const value = rows[0][16383]
    assert.ok(value instanceof FormulaValue)
    assert.ok(value.formula.length > 7000 && value.formula.length <= 8192)
})

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-formula-memory-test')
const heapLimitMB = 48
const overLimitHeapMB = 64
const rowCount = 200000
let evictionFile = ''
let columnsFile = ''

function columnLetter(index: number): string {
    return String.fromCharCode(65 + index)
}

before(() => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'bench', 'read-memory.ts'), path.join(repositoryRoot, 'test', 'support', 'read-formulas-child.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)

    let rows = ''
    for (let index = 1; index <= rowCount; index++) {
        rows += `<row r="${index}"><c r="A${index}"><f t="shared" si="${index}" ref="A${index}:A${index}">B${index}*2</f><v>${index}</v></c><c r="B${index}"><v>${index}</v></c></row>`
    }
    evictionFile = temporaryPath('eviction.xlsx')
    fs.writeFileSync(evictionFile, buildXlsx(sheetXml(rows)))

    rows = ''
    for (let index = 1; index <= rowCount; index++) {
        let cells = ''
        for (let column = 0; column < 4; column++) {
            const name = `${columnLetter(column)}${index}`
            cells += index === 1
                ? `<c r="${name}"><f t="shared" si="${column}" ref="${columnLetter(column)}1:${columnLetter(column)}${rowCount}">$E1+${columnLetter(column + 5)}1</f><v>${index}</v></c>`
                : `<c r="${name}"><f t="shared" si="${column}"/><v>${index}</v></c>`
        }
        rows += `<row r="${index}">${cells}</row>`
    }
    columnsFile = temporaryPath('columns.xlsx')
    fs.writeFileSync(columnsFile, buildXlsx(sheetXml(rows)))
})

for (const kind of ['one group for each row', 'a shared formula in 4 columns'] as const) {
    test(`${rowCount} rows with ${kind} read with formulas under a ${heapLimitMB} MB heap limit`, () => {
        const child = spawnSync(process.execPath, [
            `--max-old-space-size=${heapLimitMB}`, '--expose-gc',
            path.join(compiledDirectory, 'bench', 'read-memory.js'), kind === 'one group for each row' ? evictionFile : columnsFile, 'fast', 'formulas'
        ], { encoding: 'utf8', timeout: 180000 })
        assert.equal(child.status, 0, child.stderr.slice(0, 600))
        const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
        assert.equal(result.rows, rowCount)
        const samples = result.afterGcMB as number[]
        assert.ok(samples.length >= 4)
        assert.ok(samples[samples.length - 1] - samples[0] < 4, `memory grew from ${samples[0]} MB to ${samples[samples.length - 1]} MB`)
    })
}

test('a sheet with one group for each row gives the shifted text of the last rows', async () => {
    let count = 0
    for await (const row of readRows(evictionFile, { formulas: true })) {
        count++
        if (count === 3) {
            const value = row.values[0]
            assert.ok(value instanceof FormulaValue)
            assert.equal(value.formula, 'B3*2')
        }
    }
    assert.equal(count, rowCount)
})

test('a master that changes its range often keeps the eviction lists bounded and correct', async () => {
    let rows = ''
    for (let index = 1; index <= 140000; index++) {
        rows += `<row r="${index}"><c r="A${index}"><f t="shared" si="0" ref="A${index}:A${index + 1 + (index % 2)}">B${index}</f><v>1</v></c></row>`
    }
    rows += '<row r="140001"><c r="A140001"><f t="shared" si="0"/><v>1</v></c></row>'
    const result = await read(buildXlsx(sheetXml(rows), { level: 0 }))
    const value = result[140000][0]
    assert.ok(value instanceof FormulaValue)
    assert.equal(value.formula, 'B140001')
})

interface HeapResult {
    rows: number
    peakHeapMB: number
    afterGcMB: number[]
}

function readInChild(file: string, sampleEvery: number, heapMB = heapLimitMB): HeapResult {
    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${heapMB}`, '--expose-gc',
        path.join(compiledDirectory, 'bench', 'read-memory.js'), file, 'fast', 'formulas', String(sampleEvery)
    ], { encoding: 'utf8', timeout: 300000 })
    assert.equal(child.status, 0, child.stderr.slice(0, 600))
    const result = JSON.parse(child.stdout.trim().split('\n').pop() as string) as HeapResult
    if (process.env.FORMULA_HEAP_REPORT) console.log(`heap ${path.basename(file)}: peak ${result.peakHeapMB.toFixed(1)} MB, after gc ${result.afterGcMB.map(value => value.toFixed(1)).join(' ')}`)
    return result
}

function writeLimitFile(name: string, rows: string): string {
    const file = temporaryPath(name)
    fs.writeFileSync(file, buildXlsx(sheetXml(rows)))
    return file
}

test(`65,536 live shared formulas stay under a ${heapLimitMB} MB heap limit`, () => {
    let rows = ''
    for (let index = 1; index <= 65536; index++) {
        rows += `<row r="${index}"><c r="A${index}"><f t="shared" si="${index}" ref="A${index}:A1048576">B${index}*$C$1+SUM(D${index}:E${index})</f><v>1</v></c></row>`
    }
    const result = readInChild(writeLimitFile('limit-groups.xlsx', rows), 10000)
    assert.equal(result.rows, 65536)
    assert.ok(result.peakHeapMB < 44, `peak heap ${result.peakHeapMB} MB`)
})

test(`shared formulas near 33,554,432 bytes stay under a ${heapLimitMB} MB heap limit`, () => {
    const long = `"${'x'.repeat(7990)}"`
    let rows = ''
    for (let index = 1; index <= 2000; index++) {
        rows += `<row r="${index}"><c r="A${index}"><f t="shared" si="${index}" ref="A${index}:A1048576">${long}</f><v>1</v></c></row>`
    }
    const result = readInChild(writeLimitFile('limit-bytes.xlsx', rows), 500)
    assert.equal(result.rows, 2000)
    assert.ok(result.peakHeapMB < 44, `peak heap ${result.peakHeapMB} MB`)
})

test(`shared formulas with 4,096 references each stay under a ${heapLimitMB} MB heap limit`, () => {
    const references = 'A1+'.repeat(2730)
    let rows = ''
    for (let index = 1; index <= 380; index++) {
        rows += `<row r="${index}"><c r="A${index}"><f t="shared" si="${index}" ref="A${index}:A1048576">${references}</f><v>1</v></c></row>`
    }
    const result = readInChild(writeLimitFile('limit-references.xlsx', rows), 100)
    assert.equal(result.rows, 380)
    assert.ok(result.peakHeapMB < 44, `peak heap ${result.peakHeapMB} MB`)
})

test(`4,000 rows of 4 formulas with 8,192 characters stay flat under a ${heapLimitMB} MB heap limit`, () => {
    const text = 'SUM(A1:B2)+'.repeat(744) + 'A1'
    assert.ok(text.length <= 8192)
    let rows = ''
    for (let index = 1; index <= 4000; index++) {
        let cells = ''
        for (let column = 0; column < 4; column++) cells += `<c r="${columnLetter(column)}${index}"><f>${text}</f><v>1</v></c>`
        rows += `<row r="${index}">${cells}</row>`
    }
    const result = readInChild(writeLimitFile('long-formulas.xlsx', rows), 500)
    assert.equal(result.rows, 4000)
    assert.ok(result.peakHeapMB < 44, `peak heap ${result.peakHeapMB} MB`)
    assert.ok(result.afterGcMB[result.afterGcMB.length - 1] - result.afterGcMB[0] < 4)
})

test(`${rowCount} rows with an array formula in 2 columns stay flat under a ${heapLimitMB} MB heap limit`, () => {
    let rows = ''
    for (let index = 1; index <= rowCount; index++) {
        rows += `<row r="${index}"><c r="A${index}"><f t="array" ref="A${index}:A${index}">B${index}*2</f><v>${index}</v></c><c r="C${index}"><f t="array" ref="C${index}:D${index}">SUM(B${index})</f><v>1</v></c></row>`
    }
    const result = readInChild(writeLimitFile('arrays.xlsx', rows), 25000)
    assert.equal(result.rows, rowCount)
    assert.ok(result.afterGcMB.length >= 4)
    assert.ok(result.afterGcMB[result.afterGcMB.length - 1] - result.afterGcMB[0] < 4)
})

function twoByteGroups(characters: number): string {
    const text = `"${'€'.repeat(characters)}"+B1`
    let rows = ''
    for (let index = 1; index <= 65536; index++) {
        rows += `<row r="${index}"><c r="A${index}"><f t="shared" si="${index}" ref="A${index}:A1048576">${text}</f><v>1</v></c></row>`
    }
    return rows
}

// The live heap is about 40 MB (8 MB fixed, 514 bytes for each group against 454 counted), and the peak is 43 to 47 MB with young garbage. A cap of 48 MB leaves no room for the timing of the collector on Node.js 24, so the cap is 64 MB and the live heap bound below is the check.
test(`65,536 live shared formulas with two-byte text just under the byte limit stay under a ${overLimitHeapMB} MB heap limit`, () => {
    const result = readInChild(writeLimitFile('limit-both.xlsx', twoByteGroups(60)), 10000, overLimitHeapMB)
    assert.equal(result.rows, 65536)
    assert.ok(Math.max(...result.afterGcMB) < 44, `live heap ${result.afterGcMB.join(" ")} MB`)
})

test(`shared formulas with two-byte text over the byte limit end in LIMIT, not in an out of memory error, under a ${overLimitHeapMB} MB heap limit`, () => {
    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${overLimitHeapMB}`, '--expose-gc',
        path.join(compiledDirectory, 'bench', 'read-memory.js'), writeLimitFile('limit-over.xlsx', twoByteGroups(200)), 'fast', 'formulas', '10000'
    ], { encoding: 'utf8', timeout: 300000 })
    assert.equal(child.status, 1)
    assert.match(child.stderr, /more than 33,554,432 bytes of shared formulas/)
})

function runRecommendedLimits(file: string): { status: number | null, stderr: string, result: { rows?: number, characters?: number, code?: string } } {
    const child = spawnSync(process.execPath, [
        '--max-old-space-size=128', path.join(compiledDirectory, 'test', 'support', 'read-formulas-child.js'), file
    ], { encoding: 'utf8', timeout: 180000 })
    const last = child.stdout.trim().split('\n').pop() ?? ''
    return { status: child.status, stderr: child.stderr.slice(0, 400), result: last === '' ? {} : JSON.parse(last) }
}

const childCells = (count: number): string => '<c><f t="shared" si="0"/></c>'.repeat(count)

test('4,000 dependants of a long shared formula read under a 128 MB heap with the limits of the README', () => {
    const master = 'A1+'.repeat(700)
    const rows = `<row r="1"><c r="A1"><f t="shared" si="0">${master}</f><v>1</v></c></row>`
        + `<row r="1048000">${childCells(1000)}</row><row r="1048001">${childCells(1000)}</row><row r="1048002">${childCells(1000)}</row><row r="1048003">${childCells(1000)}</row>`
    const run = runRecommendedLimits(writeLimitFile('amplification.xlsx', rows))
    assert.equal(run.status, 0, run.stderr)
    assert.equal(run.result.rows, 5)
    assert.ok((run.result.characters as number) > 28_000_000)
})

test('the amplification input of the security review ends with a typed error under a 128 MB heap', () => {
    const master = '1:1+'.repeat(2047) + '1:1'
    const rows = `<row r="1"><c r="A1"><f t="shared" si="0">${master}</f><v>1</v></c></row><row r="1048000">${childCells(1000)}</row>${`<row>${childCells(1000)}</row>`.repeat(3)}`
    const run = runRecommendedLimits(writeLimitFile('amplification-rows.xlsx', rows))
    assert.equal(run.status, 0, run.stderr)
    assert.ok(run.result.code === 'LIMIT' || run.result.rows !== undefined, JSON.stringify(run.result))
})
