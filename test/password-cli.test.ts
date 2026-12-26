import './support/own-temporary-folder'
import { after, before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { buildXls, cell } from './support/build-xls'
import { buildEncryptedXls } from './support/build-encrypted-xls'
import { encrypted } from './support/build-encrypted'
import { buildXlsx, sheetXml } from './support/build-xlsx'
import { decryptFile } from './support/decrypt-encrypted'
import { readRows } from '../index'

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-password-cli-test')
const cli = path.join(compiledDirectory, 'cli.js')
const PASSWORD = 'Zq9 unique \u00e4 \u20ac password'
const BYTE_ORDER_MARK = '\ufeff'
let folder = ''
let xls = ''
let xlsx = ''

function run(args: string[], variable?: string, outputVariable?: string) {
    const environment = { ...process.env }
    delete environment.XLSX_TOOLS_PASSWORD
    delete environment.XLSX_TOOLS_OUTPUT_PASSWORD
    if (variable !== undefined) environment.XLSX_TOOLS_PASSWORD = variable
    if (outputVariable !== undefined) environment.XLSX_TOOLS_OUTPUT_PASSWORD = outputVariable
    const result = spawnSync(process.execPath, [cli, ...args], { env: environment, encoding: 'utf8', timeout: 120000 })
    assert.ok(!(result.stdout + result.stderr).includes('Zq9'), 'the output shows the password')
    return result
}

function written(name: string, content: string | Buffer): string {
    const target = path.join(folder, name)
    fs.writeFileSync(target, content)
    return target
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
    folder = fs.mkdtempSync(path.join(os.tmpdir(), 'password-cli-'))
    xls = written('old.xls', buildEncryptedXls({ sheets: [{ name: 'A', records: [cell.label(0, 0, 'name'), cell.label(1, 0, 'Ann')] }] }, PASSWORD, { kind: 'cryptoapi' }).file)
    xlsx = written('new.xlsx', encrypted(buildXlsx(sheetXml('<row r="1"><c r="A1"><v>7</v></c></row>')), PASSWORD, { spinCount: 1 }))
})

after(() => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
})

test('convert and sheets take the password from a file, with LF, CRLF, a byte order mark or no line end', () => {
    const contents = [['lf', `${PASSWORD}\n`], ['crlf', `${PASSWORD}\r\nnot this\r\n`], ['bom', `${BYTE_ORDER_MARK}${PASSWORD}\r\n`], ['plain', PASSWORD]]
    for (const [name, content] of contents) {
        const file = written(`password-${name}`, content)
        const converted = run(['convert', xls, '-', '--to', 'csv', '--password-file', file])
        assert.equal(converted.status, 0, `${name}: ${converted.stderr}`)
        assert.equal(converted.stdout, 'name\r\nAnn\r\n', name)
        const listed = run(['sheets', xls, '--password-file', file])
        assert.equal(listed.stdout, '0\tA\tvisible\tworksheet\n', name)
    }
})

test('each conversion of a workbook takes the password, and the .xlsx output has none', () => {
    const file = written('password', `${PASSWORD}\n`)
    for (const [input, expected] of [[xls, 'Ann'], [xlsx, '7']]) {
        const from = input === xls ? [] : ['--from', 'xls']
        const json = run(['convert', input, '-', '--to', 'ndjson', '--arrays', '--sheet', '0', '--password-file', file])
        assert.equal(json.status, 0, json.stderr)
        assert.ok(json.stdout.includes(expected))
        const output = path.join(folder, 'out.xlsx')
        const converted = run(['convert', input, output, ...from, '--password-file', file])
        assert.equal(converted.status, 0, converted.stderr)
        assert.equal(fs.readFileSync(output).toString('latin1', 0, 2), 'PK')
        fs.rmSync(output)
    }
})

test('the variable gives the password, and the file wins over the variable', () => {
    assert.equal(run(['convert', xls, '-', '--to', 'csv'], PASSWORD).stdout, 'name\r\nAnn\r\n')
    assert.equal(run(['sheets', xlsx], PASSWORD).status, 0)
    assert.equal(run(['sheets', xls, '--password-file', written('right', PASSWORD)], 'wrong').status, 0)
    const result = run(['sheets', xls, '--password-file', written('wrong', 'Zq9 wrong')], PASSWORD)
    assert.equal(result.status, 1)
    assert.match(result.stderr, /The password is wrong\. \[WRONG_PASSWORD\]/)
    const none = run(['sheets', xls], '')
    assert.equal(none.status, 1)
    assert.match(none.stderr, /\[ENCRYPTED\] Use --password-file <file> or the variable XLSX_TOOLS_PASSWORD\./)
})

test('--password fails with a usage error that names the two ways', () => {
    for (const option of [['--password', PASSWORD], [`--password=${PASSWORD}`], ['--password']]) {
        for (const command of [['sheets', xls], ['convert', xls, '-', '--to', 'csv']]) {
            const result = run([...command, ...option])
            assert.equal(result.status, 2, result.stderr)
            assert.match(result.stderr, /--password-file <file> or the variable XLSX_TOOLS_PASSWORD/)
            assert.match(result.stderr, /other users of the computer/)
        }
    }
})

test('a password file that is missing, too large, empty, too long or not UTF-8 is a usage error', () => {
    const cases: [string, RegExp][] = [
        [path.join(folder, PASSWORD), /Cannot read the password file \(ENOENT\)/],
        [folder, /Cannot read the password file/],
        [written('large', PASSWORD + '\n' + 'x'.repeat(4096)), /more than 4096 bytes/],
        [written('empty', ''), /first line of the password file is not valid/],
        [written('blank', `\n${PASSWORD}\n`), /first line of the password file is not valid/],
        [written('long', PASSWORD.repeat(20)), /first line of the password file is not valid/],
        [written('latin1', Buffer.from(PASSWORD.replace('\u20ac', ''), 'latin1')), /not UTF-8/]
    ]
    for (const [file, message] of cases) {
        const result = run(['sheets', xls, '--password-file', file], PASSWORD)
        assert.equal(result.status, 2, result.stderr)
        assert.match(result.stderr, message)
    }
    const full = written('limit', PASSWORD + '\n' + 'x'.repeat(4095 - Buffer.byteLength(PASSWORD)))
    assert.equal(fs.statSync(full).size, 4096)
    assert.equal(run(['sheets', xls, '--password-file', full]).status, 0)
    assert.match(run(['sheets', xls], PASSWORD.repeat(20)).stderr, /variable XLSX_TOOLS_PASSWORD is not valid/)
})

test('a conversion that reads no workbook refuses --password-file and ignores the variable', () => {
    const csv = written('in.csv', 'a,b\n')
    const output = path.join(folder, 'from-csv.xlsx')
    const refused = run(['convert', csv, output, '--password-file', written('password', PASSWORD)])
    assert.equal(refused.status, 2)
    assert.match(refused.stderr, /use --output-password-file/)
    assert.ok(!fs.existsSync(output))
    assert.equal(run(['convert', csv, output], PASSWORD).status, 0)
})

test('--help names the two ways and says why there is no --password', () => {
    const help = run(['--help']).stdout
    assert.match(help, /--password-file <file>/)
    assert.match(help, /XLSX_TOOLS_PASSWORD/)
    assert.match(help, /There is no --password option, because/)
})

test('a plain file ignores the password', () => {
    const plain = written('plain.xls', buildXls({ sheets: [{ name: 'A', records: [cell.number(0, 0, 3)] }] }))
    assert.equal(run(['convert', plain, '-', '--to', 'csv'], 'unused').stdout, '3\r\n')
})

async function firstValues(file: string, password: string): Promise<unknown[]> {
    for await (const row of readRows(file, { password })) return row.values
    return []
}

test('convert writes an .xlsx output with the password from a file or from the variable', async () => {
    const csv = written('rows.csv', 'name\nAnn\n')
    const json = written('rows.json', '[{"name":"Ann"}]')
    const file = written('output-password', `${PASSWORD}\r\nnot this\r\n`)
    for (const [number, input] of [csv, json, xls].entries()) {
        const source = input === xls ? ['--password-file', written('source-password', PASSWORD)] : []
        for (const [way, args, variable] of [['file', ['--output-password-file', file], undefined], ['variable', [], PASSWORD], ['both', ['--output-password-file', file], 'other']] as const) {
            const output = path.join(folder, `protected-${number}-${way}.xlsx`)
            const result = run(['convert', input, output, ...source, ...args], undefined, variable)
            assert.equal(result.status, 0, `${input} ${way}: ${result.stderr}`)
            decryptFile(fs.readFileSync(output), PASSWORD)
            assert.deepEqual(await firstValues(output, PASSWORD), ['name'])
        }
    }
    const piped = path.join(folder, 'source-password-only.xlsx')
    assert.equal(run(['convert', xls, piped], PASSWORD).status, 0)
    assert.equal(fs.readFileSync(piped).toString('latin1', 0, 2), 'PK', 'the password of the source protected the output')
})

test('a CSV or JSON output, or sheets, refuses an output password and writes nothing', () => {
    const file = written('output-password', PASSWORD)
    for (const to of ['csv', 'json', 'ndjson']) {
        const output = path.join(folder, `refused.${to}`)
        for (const [args, variable, message] of [
            [['--output-password-file', file], undefined, /--output-password-file works for an \.xlsx output only/],
            [[], PASSWORD, /XLSX_TOOLS_OUTPUT_PASSWORD is set, but a CSV or JSON output cannot have a password/],
            [[], '', /XLSX_TOOLS_OUTPUT_PASSWORD is set/]
        ] as const) {
            const result = run(['convert', xls, output, '--password-file', file, ...args], undefined, variable)
            assert.equal(result.status, 2, result.stderr)
            assert.match(result.stderr, message)
            assert.equal(result.stdout, '')
            assert.ok(!fs.existsSync(output))
        }
    }
    const listed = run(['sheets', xls, '--output-password-file', file], PASSWORD)
    assert.equal(listed.status, 2)
    assert.match(listed.stderr, /writes no file/)
    assert.equal(run(['sheets', xls], PASSWORD, PASSWORD).status, 0)
})

test('a bad output password is a usage error that names its source and keeps the old file', () => {
    const csv = written('rows.csv', 'name\nAnn\n')
    const output = written('kept.xlsx', 'old')
    const cases: [string[], string | undefined, RegExp][] = [
        [[], '', /variable XLSX_TOOLS_OUTPUT_PASSWORD is not valid/],
        [[], 'VelvetSweatshop', /variable XLSX_TOOLS_OUTPUT_PASSWORD is not valid: .*fixed password of Excel/],
        [['--output-password-file', written('fixed', 'VelvetSweatshop\n')], undefined, /first line of the output password file is not valid/],
        [['--output-password-file', written('blank', '\n')], PASSWORD, /first line of the output password file is not valid/],
        [['--output-password-file', written('large', 'x'.repeat(4097))], PASSWORD, /more than 4096 bytes/],
        [['--output-password-file', path.join(folder, PASSWORD)], PASSWORD, /Cannot read the password file \(ENOENT\)/],
        [['--output-password', PASSWORD], undefined, /There is no --output-password option/],
        [[`--output-password=${PASSWORD}`], undefined, /There is no --output-password option/]
    ]
    for (const [args, variable, message] of cases) {
        const result = run(['convert', csv, output, ...args], undefined, variable)
        assert.equal(result.status, 2, result.stderr)
        assert.match(result.stderr, message)
        assert.equal(fs.readFileSync(output, 'utf8'), 'old')
    }
    assert.match(run(['--help']).stdout, /--output-password-file <file>[\s\S]*XLSX_TOOLS_OUTPUT_PASSWORD/)
})
