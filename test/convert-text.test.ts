import { before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as path from 'path'
import { openWorkbook, xlsToXlsx, xlsxToCsv, xlsxToJson } from '../index'
import { CollectingWritable, rowValues, temporaryPath } from './support/convert-helpers'

const repositoryRoot = path.join(__dirname, '..')
const fixtures = path.join(__dirname, 'fixtures', 'read', 'text')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-cli-text-test')
const cli = path.join(compiledDirectory, 'cli.js')

function run(args: string[]) {
    return spawnSync(process.execPath, [cli, ...args], { timeout: 120000 })
}

before(() => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'cli.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
})

const bank = path.join(fixtures, 'bank-statement-1252.xls')

test('xlsToXlsx from HTML', async () => {
    const sink = new CollectingWritable()
    const result = await xlsToXlsx(bank, sink, { sheet: 1 })
    assert.deepEqual(result, { rows: 3, sheets: [{ name: 'Table2', rows: 3 }] })
    assert.deepEqual(await rowValues(sink.bytes), [
        ['Date', 'Description', 'Amount', 'Note'], ['15/03/2021', 'Café Paris\nsecond line', 1234.56], ['16/03/2021', 'Total € 100', -5]
    ])
})

test('xlsToXlsx from SpreadsheetML keeps the sheet name', async () => {
    const sink = new CollectingWritable()
    await xlsToXlsx(path.join(fixtures, 'excel-2003.xml'), sink, { sheet: 'Hidden' })
    const workbook = await openWorkbook(sink.bytes)
    assert.deepEqual(workbook.sheets.map(sheet => sheet.name), ['Hidden'])
    await workbook.close()
    assert.deepEqual(await rowValues(sink.bytes), [['hidden sheet']])
})

test('xlsToXlsx from tab text and types false', async () => {
    const sink = new CollectingWritable()
    await xlsToXlsx(Buffer.from('a\tb\n1\t2\n'), sink, { types: false })
    assert.deepEqual(await rowValues(sink.bytes), [['a', 'b'], ['1', '2']])
})

test('xlsxToCsv from TSV', async () => {
    const sink = new CollectingWritable()
    await xlsxToCsv(path.join(fixtures, 'sap-export.xls'), sink, { eol: '\n' })
    assert.equal(sink.text, 'Material,Description,Qty\n100,"two\tcolumns\r\nand two lines",5\n200,plain,007\n')
})

test('xlsxToJson from HTML with types false', async () => {
    const sink = new CollectingWritable()
    await xlsxToJson(bank, sink, { sheet: 'Table2', types: false, format: 'ndjson' })
    const lines = sink.text.trim().split('\n').map(line => JSON.parse(line))
    assert.deepEqual(lines, [
        { Date: '15/03/2021', Description: 'Café Paris\nsecond line', Amount: '1,234.56', Note: null },
        { Date: '16/03/2021', Description: 'Total € 100', Amount: '-5', Note: null }
    ])
})

test('CLI convert bank.xls out.csv', () => {
    const output = temporaryPath('out.csv')
    const result = run(['convert', bank, output, '--sheet', 'Table2', '--eol', 'lf'])
    assert.equal(result.status, 0, result.stderr.toString())
    assert.equal(fs.readFileSync(output, 'utf8'), 'Date,Description,Amount,Note\n15/03/2021,"Café Paris\nsecond line",1234.56\n16/03/2021,Total € 100,-5\n')
})

test('CLI convert in.xml out.xlsx', async () => {
    const output = temporaryPath('out.xlsx')
    const result = run(['convert', path.join(fixtures, 'spreadsheetml-hand.xml'), output, '--serial-dates'])
    assert.equal(result.status, 0, result.stderr.toString())
    assert.deepEqual((await rowValues(output)).slice(0, 2), [[44270, 44270, 44271, 44270], ['merged', null, 'after merge']])
})

test('CLI convert in.htm out.json --no-types', () => {
    const input = temporaryPath('in.htm')
    fs.writeFileSync(input, '<table><tr><th>id</th><th>ok</th></tr><tr><td>1</td><td>TRUE</td></tr></table>')
    const output = temporaryPath('out.json')
    const result = run(['convert', input, output, '--no-types'])
    assert.equal(result.status, 0, result.stderr.toString())
    assert.deepEqual(JSON.parse(fs.readFileSync(output, 'utf8')), [{ id: '1', ok: 'TRUE' }])
    const typed = temporaryPath('typed.json')
    assert.equal(run(['convert', input, typed]).status, 0)
    assert.deepEqual(JSON.parse(fs.readFileSync(typed, 'utf8')), [{ id: 1, ok: true }])
})

test('CLI --from html reads a file with another extension', () => {
    const input = temporaryPath('in.txt')
    fs.writeFileSync(input, '<table><tr><td>a</td></tr></table>')
    const output = temporaryPath('out.csv')
    assert.equal(run(['convert', input, output]).status, 2)
    for (const from of ['xls', 'html', 'xml', 'spreadsheetml']) {
        assert.equal(run(['convert', input, output, '--from', from]).status, 0, from)
        assert.equal(fs.readFileSync(output, 'utf8'), 'a\r\n')
    }
})

test('CLI --to html is a usage error', () => {
    for (const target of ['out.html', 'out.xml', 'out.htm']) {
        const result = run(['convert', bank, temporaryPath(target)])
        assert.equal(result.status, 2)
        assert.match(result.stderr.toString(), /The tool does not write HTML or XML files\. Use \.xlsx, CSV or JSON for the output\./)
    }
    const explicit = run(['convert', bank, temporaryPath('out.dat'), '--to', 'html'])
    assert.equal(explicit.status, 2)
    assert.match(explicit.stderr.toString(), /does not write HTML or XML/)
    assert.match(run(['convert', bank, temporaryPath('out.xls')]).stderr.toString(), /does not write \.xls files/)
})

test('CLI sheets lists Table1 and Table2', () => {
    const result = run(['sheets', bank])
    assert.equal(result.status, 0, result.stderr.toString())
    assert.equal(result.stdout.toString(), '0\tTable1\tvisible\tworksheet\n1\tTable2\tvisible\tworksheet\n')
})

test('CLI comma text named .xls fails with the csvToXlsx hint', () => {
    const input = temporaryPath('comma.xls')
    fs.writeFileSync(input, 'a,b\n1,2\n')
    const result = run(['convert', input, temporaryPath('out.csv')])
    assert.equal(result.status, 1)
    assert.match(result.stderr.toString(), /Use csvToXlsx/)
})
