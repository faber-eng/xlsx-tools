import { before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawn, spawnSync } from 'child_process'
import * as fs from 'fs'
import * as path from 'path'
import { strFromU8, unzipSync } from 'fflate'
import { createXlsxWriter } from '../index'
import { rowValues, temporaryPath, xlsxFromRows } from './support/convert-helpers'

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-cli-test')
const cli = path.join(compiledDirectory, 'cli.js')
let sample = ''
let large = ''

function run(args: string[], input?: Buffer | string) {
    return spawnSync(process.execPath, [cli, ...args], { input: typeof input === 'string' ? Buffer.from(input) : input, timeout: 120000 })
}

before(async () => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'cli.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)

    sample = temporaryPath('sample.xlsx')
    const writer = createXlsxWriter(sample, { sheetName: 'People' })
    await writer.writeRows([{ cells: [{ value: 'id' }, { value: 'name' }] }, { cells: [{ value: 1 }, { value: 'Ann, "A"' }] }, { cells: [{ value: 2 }, { value: 'Bo' }] }])
    await writer.addSheet('2023')
    await writer.writeRows([{ cells: [{ value: 'x' }] }])
    await writer.end()

    large = temporaryPath('large.xlsx')
    const bigWriter = createXlsxWriter(large)
    for (let start = 0; start < 100000; start += 1000) {
        const batch = []
        for (let index = start; index < start + 1000; index++) batch.push({ cells: [{ value: index }, { value: `Customer ${index} with some more text to fill the line` }] })
        await bigWriter.writeRows(batch)
    }
    await bigWriter.end()
})

test('--help and --version', () => {
    const help = run(['--help'])
    assert.equal(help.status, 0)
    assert.match(help.stdout.toString(), /xlsx-tools convert <input> <output>/)
    const version = run(['--version'])
    assert.equal(version.status, 0)
    assert.equal(version.stdout.toString().trim(), require('../package.json').version)
})

test('no command and unknown command are usage errors', () => {
    assert.equal(run([]).status, 2)
    const unknown = run(['bogus'])
    assert.equal(unknown.status, 2)
    assert.match(unknown.stderr.toString(), /Unknown command "bogus"/)
    assert.equal(unknown.stdout.length, 0)
    assert.equal(run(['convert', sample]).status, 2)
    assert.equal(run(['convert', sample, 'out.csv', '--nope']).status, 2)
    assert.equal(run(['convert', sample, 'out.unknown']).status, 2)
})

test('sheets lists index, name and state', () => {
    const result = run(['sheets', sample])
    assert.equal(result.status, 0)
    assert.equal(result.stdout.toString(), '0\tPeople\tvisible\tworksheet\n1\t2023\tvisible\tworksheet\n')
    assert.equal(run(['sheets']).status, 2)
    assert.equal(run(['sheets', temporaryPath('missing.xlsx')]).status, 1)
})

test('convert xlsx to csv, tsv, json and ndjson by extension', () => {
    const csv = temporaryPath('out.csv')
    assert.equal(run(['convert', sample, csv]).status, 0)
    assert.equal(fs.readFileSync(csv, 'utf8'), 'id,name\r\n1,"Ann, ""A"""\r\n2,Bo\r\n')
    const tsv = temporaryPath('out.tsv')
    assert.equal(run(['convert', sample, tsv, '--eol', 'lf']).status, 0)
    assert.equal(fs.readFileSync(tsv, 'utf8'), 'id\tname\n1\t"Ann, ""A"""\n2\tBo\n')
    const json = temporaryPath('out.json')
    assert.equal(run(['convert', sample, json]).status, 0)
    assert.deepEqual(JSON.parse(fs.readFileSync(json, 'utf8')), [{ id: 1, name: 'Ann, "A"' }, { id: 2, name: 'Bo' }])
    const ndjson = temporaryPath('out.jsonl')
    assert.equal(run(['convert', sample, ndjson]).status, 0)
    assert.equal(fs.readFileSync(ndjson, 'utf8'), '{"id":1,"name":"Ann, \\"A\\""}\n{"id":2,"name":"Bo"}\n')
    const arrays = temporaryPath('arrays.json')
    assert.equal(run(['convert', sample, arrays, '--arrays']).status, 0)
    assert.deepEqual(JSON.parse(fs.readFileSync(arrays, 'utf8')), [['id', 'name'], [1, 'Ann, "A"'], [2, 'Bo']])
})

test('--sheet takes a name, an index, or a digit name that exists', () => {
    assert.equal(run(['convert', sample, '-', '--to', 'csv', '--sheet', 'People']).stdout.toString(), 'id,name\r\n1,"Ann, ""A"""\r\n2,Bo\r\n')
    assert.equal(run(['convert', sample, '-', '--to', 'csv', '--sheet', '1']).stdout.toString(), 'x\r\n')
    assert.equal(run(['convert', sample, '-', '--to', 'csv', '--sheet', '2023']).stdout.toString(), 'x\r\n')
    const missing = run(['convert', sample, '-', '--to', 'csv', '--sheet', 'None'])
    assert.equal(missing.status, 1)
    assert.match(missing.stderr.toString(), /sheet "None" does not exist.*\[UNKNOWN_SHEET\]/)
})

test('convert csv and json to xlsx', async () => {
    const csv = temporaryPath('in.csv')
    fs.writeFileSync(csv, 'a;b\n1;2024-01-05\n')
    const out = temporaryPath('csv.xlsx')
    assert.equal(run(['convert', csv, out, '--sheet', 'Data']).status, 0)
    assert.deepEqual(await rowValues(out), [['a', 'b'], [1, new Date(2024, 0, 5)]])
    assert.equal(run(['convert', csv, out, '--no-types', '--delimiter', 'semicolon']).status, 0)
    assert.deepEqual(await rowValues(out), [['a', 'b'], ['1', '2024-01-05']])

    const json = temporaryPath('in.ndjson')
    fs.writeFileSync(json, '{"a":1,"b":"2024-01-05"}\n{"a":2,"b":"x"}\n')
    assert.equal(run(['convert', json, out]).status, 0)
    assert.deepEqual(await rowValues(out), [['a', 'b'], [1, '2024-01-05'], [2, 'x']])
    assert.equal(run(['convert', json, out, '--types']).status, 0)
    assert.deepEqual((await rowValues(out))[1], [1, new Date(2024, 0, 5)])

    const tsv = temporaryPath('in.tsv')
    fs.writeFileSync(tsv, 'a\tb\n1\t2\n')
    assert.equal(run(['convert', tsv, out]).status, 0)
    assert.deepEqual(await rowValues(out), [['a', 'b'], [1, 2]])

    const latin1 = temporaryPath('latin1.csv')
    fs.writeFileSync(latin1, Buffer.from('n\nJos\xe9\n', 'latin1'))
    assert.equal(run(['convert', latin1, out, '--encoding', 'latin1']).status, 0)
    assert.deepEqual(await rowValues(out), [['n'], ['José']])
})

test('standard input and standard output with -', async () => {
    const fromStdin = run(['convert', '-', '-', '--from', 'csv', '--to', 'xlsx'], 'a,b\n1,2\n')
    assert.equal(fromStdin.status, 0)
    assert.deepEqual(await rowValues(fromStdin.stdout), [['a', 'b'], [1, 2]])

    const xlsxBytes = await xlsxFromRows([['k', 'v'], ['x', 1]])
    const toCsv = run(['convert', '-', '-', '--from', 'xlsx', '--to', 'csv'], xlsxBytes)
    assert.equal(toCsv.status, 0)
    assert.equal(toCsv.stdout.toString(), 'k,v\r\nx,1\r\n')

    const json = run(['convert', '-', '-', '--from', 'json', '--to', 'xlsx'], '[{"a":1}]')
    assert.equal(json.status, 0)
    assert.deepEqual(await rowValues(json.stdout), [['a'], [1]])

    const needsFormat = run(['convert', '-', 'out.csv'], xlsxBytes)
    assert.equal(needsFormat.status, 2)
    assert.match(needsFormat.stderr.toString(), /--from is required/)
})

test('unsupported pairs and the same input and output are usage errors', () => {
    const csvToJson = run(['convert', 'in.csv', 'out.json'])
    assert.equal(csvToJson.status, 2)
    assert.match(csvToJson.stderr.toString(), /csv to json is not supported/)
    assert.equal(run(['convert', sample, temporaryPath('copy.xlsx')]).status, 2)
    assert.equal(run(['convert', sample, sample]).status, 2)
    assert.equal(run(['convert', sample, 'out.csv', '--sheet-overflow', 'maybe']).status, 2)
    assert.equal(run(['convert', sample, 'out.csv', '--delimiter', 'ab']).status, 2)
    assert.equal(run(['convert', sample, 'out.json', '--header-row', '0']).status, 2)
    assert.equal(run(['convert', sample, 'out.csv', '--max-uncompressed-bytes', 'lots']).status, 2)
})

test('a conversion error exits with 1, prints the message and the code, and no stack', () => {
    const csv = temporaryPath('bad.csv')
    fs.writeFileSync(csv, 'a,b\n1,"never closed\n')
    const output = temporaryPath('bad.xlsx')
    const result = run(['convert', csv, output])
    assert.equal(result.status, 1)
    const message = result.stderr.toString()
    assert.match(message, /xlsx-tools: error: Record 2 has a quote that does not close.* \[BAD_CSV\]/)
    assert.ok(!/\n\s+at /.test(message))
    assert.equal(fs.existsSync(output), false)

    const notZip = temporaryPath('plain.xlsx')
    fs.writeFileSync(notZip, 'this is plain text with no separator at all')
    const readError = run(['convert', notZip, temporaryPath('x.csv')])
    assert.equal(readError.status, 1)
    assert.match(readError.stderr.toString(), /\[NOT_ZIP\]/)
})

test('--max-uncompressed-bytes stops a large sheet', () => {
    const result = run(['convert', large, temporaryPath('limit.csv'), '--max-uncompressed-bytes', '100000'])
    assert.equal(result.status, 1)
    assert.match(result.stderr.toString(), /\[LIMIT\]/)
    assert.equal(run(['convert', large, temporaryPath('ok.csv'), '--max-uncompressed-bytes', '100000000']).status, 0)
})

test('--sheet-overflow new-sheet is accepted for xlsx output', () => {
    const csv = temporaryPath('rows.csv')
    fs.writeFileSync(csv, 'a\n1\n2\n')
    assert.equal(run(['convert', csv, temporaryPath('o.xlsx'), '--sheet-overflow', 'new-sheet']).status, 0)
})

function closedReader(args: string[]): Promise<{ code: number | null, stderr: string }> {
    return new Promise((resolve, reject) => {
        const child = spawn(process.execPath, [cli, ...args], { stdio: ['ignore', 'pipe', 'pipe'] })
        let stderr = ''
        child.stderr.on('data', chunk => { stderr += chunk })
        child.stdout.once('data', () => child.stdout.destroy())
        child.once('error', reject)
        child.once('close', code => resolve({ code, stderr }))
        setTimeout(() => { child.kill(); reject(new Error('The command did not stop after the reader closed')) }, 60000).unref()
    })
}

test('a closed reader (EPIPE) ends the command with exit code 0 and no error text', async () => {
    for (const to of ['csv', 'ndjson']) {
        const { code, stderr } = await closedReader(['convert', large, '-', '--to', to])
        assert.equal(code, 0, stderr)
        assert.equal(stderr, '')
    }
})

const xlsFile = path.join(__dirname, 'fixtures', 'read', 'sheetjs.xls')

test('convert reads an .xls file to CSV', () => {
    const out = temporaryPath('from-xls.csv')
    const result = run(['convert', xlsFile, out, '--utc'])
    assert.equal(result.status, 0, result.stderr.toString())
    const lines = fs.readFileSync(out, 'utf8').split('\r\n')
    assert.equal(lines[0], 'ID,Name,Amount,Paid,Date')
    assert.equal(lines[1], '1,Customer 1,13.37,FALSE,2021-01-01')
    assert.equal(lines.length, 43)
    const renamed = temporaryPath('legacy.xlsx')
    fs.copyFileSync(xlsFile, renamed)
    assert.equal(run(['convert', renamed, '-', '--to', 'csv']).stdout.toString().split('\r\n')[0], 'ID,Name,Amount,Paid,Date')
})

test('convert reads an .xls file from standard input with --from xls', () => {
    const result = run(['convert', '-', '-', '--from', 'xls', '--to', 'ndjson', '--utc'], fs.readFileSync(xlsFile))
    assert.equal(result.status, 0, result.stderr.toString())
    assert.equal(result.stdout.toString().split('\n')[0], '{"ID":1,"Name":"Customer 1","Amount":13.37,"Paid":false,"Date":"2021-01-01"}')
})

test('convert refuses .xls output', () => {
    const result = run(['convert', sample, temporaryPath('out.xls')])
    assert.equal(result.status, 2)
    assert.match(result.stderr.toString(), /The tool does not write \.xls files\. Use \.xlsx for the output\./)
    assert.equal(run(['convert', 'in.csv', '-', '--to', 'xls']).status, 2)
})

test('convert xls to xlsx writes the values of one sheet', async () => {
    const out = temporaryPath('from-xls.xlsx')
    const result = run(['convert', xlsFile, out, '--utc'])
    assert.equal(result.status, 0, result.stderr.toString())
    const rows = await rowValues(out, { dateTimeZone: 'utc' })
    assert.equal(rows.length, 42)
    assert.deepEqual(rows[0], ['ID', 'Name', 'Amount', 'Paid', 'Date'])
    assert.deepEqual(rows[1], [1, 'Customer 1', 13.37, false, new Date(Date.UTC(2021, 0, 1))])
    assert.equal(run(['convert', sample, temporaryPath('again.xlsx')]).status, 2)
})

test('sheets lists the sheets of an .xls file', () => {
    const result = run(['sheets', path.join(__dirname, 'fixtures', 'read', 'excel.xls')])
    assert.equal(result.status, 0)
    assert.equal(result.stdout.toString(), '0\tData\tvisible\tworksheet\n1\tMany\tvisible\tworksheet\n2\tHidden\thidden\tworksheet\n3\tChartSheet\tvisible\tchartsheet\n4\tVeryHidden\tveryHidden\tworksheet\n')
})

function columnWidthsOf(file: string): string[] {
    const sheet = strFromU8(unzipSync(fs.readFileSync(file))['xl/worksheets/sheet1.xml'])
    return sheet.match(/<col [^>]*>/g) ?? []
}

test('convert to .xlsx: --max-column-width and --no-auto-width', () => {
    const csv = temporaryPath('wide.csv')
    fs.writeFileSync(csv, `name,note\nAnn,${'x'.repeat(100)}\n`)
    const plain = temporaryPath('plain.xlsx')
    assert.equal(run(['convert', csv, plain]).status, 0)
    assert.match(columnWidthsOf(plain)[1], /width="50\.83203125"/)

    const limited = temporaryPath('limited.xlsx')
    const result = run(['convert', csv, limited, '--max-column-width', '20'])
    assert.equal(result.status, 0, result.stderr.toString())
    assert.match(columnWidthsOf(limited)[1], /width="20\.83203125"/)

    const off = temporaryPath('off.xlsx')
    assert.equal(run(['convert', csv, off, '--no-auto-width']).status, 0)
    assert.deepEqual(columnWidthsOf(off), [])

    const json = temporaryPath('wide.json')
    fs.writeFileSync(json, JSON.stringify([{ name: 'Ann', note: 'x'.repeat(100) }]))
    const fromJson = temporaryPath('json.xlsx')
    assert.equal(run(['convert', json, fromJson, '--max-column-width', '12']).status, 0)
    assert.match(columnWidthsOf(fromJson)[1], /width="12\.83203125"/)

    const fromXlsx = temporaryPath('from-xlsx.xlsx')
    assert.equal(run(['convert', xlsFile, fromXlsx, '--no-auto-width', '--max-column-width', '30']).status, 0)
})

test('convert: a bad --max-column-width is a usage error', () => {
    const csv = temporaryPath('bad.csv')
    fs.writeFileSync(csv, 'a,b\n1,2\n')
    for (const value of ['0', '256', 'abc', '']) {
        const result = run(['convert', csv, temporaryPath('bad.xlsx'), '--max-column-width', value])
        assert.equal(result.status, 2, value)
        assert.match(result.stderr.toString(), /--max-column-width must be a number from 1 to 255/)
    }
})

test('--encoding reads CSV in Shift_JIS and rejects a bad label', async () => {
    const csv = temporaryPath('sjis.csv')
    const out = temporaryPath('sjis.xlsx')
    fs.writeFileSync(csv, Buffer.concat([Buffer.from('n\n'), Buffer.from('93fa967b8cea', 'hex'), Buffer.from('\n')]))
    assert.equal(run(['convert', csv, out, '--encoding', 'sjis']).status, 0)
    assert.deepEqual(await rowValues(out), [['n'], ['日本語']])
    const bad = run(['convert', csv, out, '--encoding', 'klingon'])
    assert.equal(bad.status, 2)
    assert.match(bad.stderr.toString(), /--encoding must be one of: utf-8, utf-16le/)
})

test('--encoding applies to tab-separated workbook input', async () => {
    const tsv = path.join(repositoryRoot, 'test', 'fixtures', 'read', 'text', 'encodings', 'shift_jis-tsv.txt')
    const csv = temporaryPath('sjis-tsv.csv')
    assert.equal(run(['convert', tsv, csv, '--from', 'xls', '--encoding', 'shift_jis']).status, 0)
    assert.match(fs.readFileSync(csv, 'utf8'), /日本語/)
    const xlsx = temporaryPath('sjis-tsv.xlsx')
    assert.equal(run(['convert', tsv, xlsx, '--from', 'xls', '--encoding', 'shift_jis']).status, 0)
    assert.equal((await rowValues(xlsx)).flat().includes('日本語'), true)
    const json = temporaryPath('sjis-tsv.json')
    assert.equal(run(['convert', tsv, json, '--from', 'xls', '--encoding', 'sjis']).status, 0)
    assert.match(fs.readFileSync(json, 'utf8'), /日本語/)
    assert.equal(run(['convert', tsv, csv, '--from', 'xls', '--encoding', 'klingon']).status, 2)
})

test('--max-output-bytes stops a CSV or JSON conversion and none removes the limit', () => {
    for (const extension of ['csv', 'json']) {
        const output = temporaryPath(`limit.${extension}`)
        const stopped = run(['convert', large, output, '--max-output-bytes', '1000'])
        assert.equal(stopped.status, 1)
        assert.match(stopped.stderr.toString(), /more than 1000 bytes\. This is the maxOutputBytes limit\. \[LIMIT\]/)
        assert.equal(fs.existsSync(output), false)
        assert.equal(run(['convert', large, output, '--max-output-bytes', 'none']).status, 0)
    }
})

test('convert refuses a link and a different spelling of the input as the output', () => {
    const input = temporaryPath('links.csv')
    fs.writeFileSync(input, 'a,b\n1,2\n')
    const outputs = [input, path.relative(process.cwd(), input)]
    if (process.platform === 'win32') outputs.push(input.toUpperCase())
    for (const [name, link] of [['hard.xlsx', fs.linkSync], ['soft.xlsx', fs.symlinkSync]] as const) {
        const output = path.join(path.dirname(input), name)
        try {
            link(input, output)
        } catch {
            continue
        }
        outputs.push(output)
    }
    for (const output of outputs) {
        const result = run(['convert', input, output, '--to', 'xlsx'])
        assert.equal(result.status, 2, output)
        assert.match(result.stderr.toString(), /The input and the output are the same file/)
        assert.equal(fs.readFileSync(input, 'utf8'), 'a,b\n1,2\n')
    }
})

test('convert refuses an output that is the file on standard input', () => {
    const input = temporaryPath('redirect.csv')
    const text = 'a,b\n' + '1,2\n'.repeat(50000)
    fs.writeFileSync(input, text)
    const convertFrom = (output: string) => {
        const descriptor = fs.openSync(input, 'r')
        try {
            return spawnSync(process.execPath, [cli, 'convert', '-', output, '--from', 'csv', '--to', 'xlsx'], { stdio: [descriptor, 'pipe', 'pipe'], timeout: 120000 })
        } finally {
            fs.closeSync(descriptor)
        }
    }
    const refused = convertFrom(input)
    assert.equal(refused.status, 1, refused.stderr.toString())
    assert.match(refused.stderr.toString(), /The input and the output are the same file/)
    assert.equal(fs.readFileSync(input, 'utf8'), text)
    assert.equal(convertFrom(temporaryPath('redirect.xlsx')).status, 0)
})

test('each --max- limit option accepts none', () => {
    const options = ['--max-uncompressed-bytes', '--max-source-bytes', '--max-text-chars', '--max-cells', '--max-output-bytes']
    const args = options.flatMap(option => [option, 'none'])
    for (const extension of ['csv', 'json', 'xlsx']) {
        const source = extension === 'xlsx' ? path.join(__dirname, 'fixtures', 'read', 'sheetjs.xls') : sample
        const result = run(['convert', source, temporaryPath(`none.${extension}`), ...args])
        assert.equal(result.status, 0, result.stderr.toString())
    }
    const bad = run(['convert', sample, temporaryPath('bad.csv'), '--max-cells', 'all'])
    assert.equal(bad.status, 2)
    assert.match(bad.stderr.toString(), /--max-cells must be a number, 0 or more, or none/)
})

test('--max-cells limits the cells that a conversion from CSV or JSON writes', () => {
    for (const [name, text] of [['in.csv', 'a,b,c\n1\n'], ['in.ndjson', '{"a":1,"b":2,"c":3}\n{}\n']]) {
        const input = temporaryPath(name)
        fs.writeFileSync(input, text)
        const output = temporaryPath('cells.xlsx')
        const stopped = run(['convert', input, output, '--max-cells', '5'])
        assert.equal(stopped.status, 1)
        assert.match(stopped.stderr.toString(), /This is the maxCells limit\. \[LIMIT\]/)
        assert.equal(fs.existsSync(output), false)
        assert.equal(run(['convert', input, output, '--max-cells', '9']).status, 0)
    }
})
