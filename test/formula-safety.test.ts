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
    const text = 'A1+'.repeat(2730)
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

test('a shifted formula can pass 8,192 characters', async () => {
    const text = 'A1+'.repeat(2730)
    const rows = await read(buildXlsx(sheetXml(
        `<row r="1"><c r="A1"><f t="shared" si="0" ref="A1:XFD1">${text}</f><v>1</v></c><c r="XFD1"><f t="shared" si="0"/><v>1</v></c></row>`)))
    const value = rows[0][16383]
    assert.ok(value instanceof FormulaValue)
    assert.ok(value.formula.length > 8192)
})

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-formula-memory-test')
const heapLimitMB = 48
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
        path.join(repositoryRoot, 'bench', 'read-memory.ts')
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
