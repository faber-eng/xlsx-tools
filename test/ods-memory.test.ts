import { odsTemporaryFolders } from './support/own-temporary-folder'
import { after, before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { execFile, spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import * as zlib from 'zlib'
import { ODS_TYPE, odsContent } from './support/build-ods'
import { isBun } from './support/runtime'

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-ods-memory-test')
const child = path.join(compiledDirectory, 'test', 'support', 'ods-memory-child.js')
const HEAP_LIMIT_MB = 48
const PIECES_PER_WRITE = 256
let inputs = ''

interface Entry { name: string, data: Buffer, method: number, crc: number, size: number }

async function deflated(name: string, pieces: Iterable<string>): Promise<Entry> {
    const stream = zlib.createDeflateRaw({ level: 1 })
    const output: Buffer[] = []
    let crc = 0
    let size = 0
    stream.on('data', (chunk: Buffer) => output.push(chunk))
    const ended = new Promise(resolve => stream.on('end', resolve))
    let pending: string[] = []
    const flush = async (): Promise<void> => {
        const bytes = Buffer.from(pending.join(''))
        pending = []
        crc = zlib.crc32(bytes, crc)
        size += bytes.length
        if (!stream.write(bytes)) await new Promise(resolve => stream.once('drain', resolve))
    }
    for (const piece of pieces) {
        pending.push(piece)
        if (pending.length === PIECES_PER_WRITE) await flush()
    }
    await flush()
    stream.end()
    await ended
    return { name, data: Buffer.concat(output), method: 8, crc, size }
}

function zip(entries: Entry[]): Buffer {
    const body: Buffer[] = []
    const directory: Buffer[] = []
    let offset = 0
    for (const { name, data, method, crc, size } of entries) {
        const nameBytes = Buffer.from(name)
        const local = Buffer.alloc(30)
        local.writeUInt32LE(0x04034b50, 0)
        local.writeUInt16LE(20, 4)
        local.writeUInt16LE(method, 8)
        local.writeUInt32LE(crc, 14)
        local.writeUInt32LE(data.length, 18)
        local.writeUInt32LE(size, 22)
        local.writeUInt16LE(nameBytes.length, 26)
        const central = Buffer.alloc(46)
        central.writeUInt32LE(0x02014b50, 0)
        central.writeUInt16LE(20, 4)
        central.writeUInt16LE(20, 6)
        central.writeUInt16LE(method, 10)
        central.writeUInt32LE(crc, 16)
        central.writeUInt32LE(data.length, 20)
        central.writeUInt32LE(size, 24)
        central.writeUInt16LE(nameBytes.length, 28)
        central.writeUInt32LE(offset, 42)
        body.push(local, nameBytes, data)
        directory.push(central, nameBytes)
        offset += 30 + nameBytes.length + data.length
    }
    const central = Buffer.concat(directory)
    const end = Buffer.alloc(22)
    end.writeUInt32LE(0x06054b50, 0)
    end.writeUInt16LE(entries.length, 8)
    end.writeUInt16LE(entries.length, 10)
    end.writeUInt32LE(central.length, 12)
    end.writeUInt32LE(offset, 16)
    return Buffer.concat([...body, central, end])
}

async function writeInput(name: string, tables: Iterable<string>): Promise<string> {
    const marker = '<marker/>'
    const [head, tail] = odsContent(marker).split(marker)
    function* content(): Iterable<string> {
        yield head
        yield* tables
        yield tail
    }
    const type = Buffer.from(ODS_TYPE)
    const mimetype: Entry = { name: 'mimetype', data: type, method: 0, crc: zlib.crc32(type), size: type.length }
    const file = path.join(inputs, `${name}.ods`)
    fs.writeFileSync(file, zip([mimetype, await deflated('content.xml', content())]))
    return file
}

function* table(rows: number, row: (index: number) => string): Iterable<string> {
    yield '<table:table table:name="A">'
    for (let index = 0; index < rows; index++) yield row(index)
    yield '</table:table>'
}

function mixedRow(index: number): string {
    let cells = ''
    for (let column = 0; column < 5; column++) {
        cells += `<table:table-cell office:value-type="float" office:value="${index * 10 + column}"><text:p>${index}</text:p></table:table-cell>`
        cells += `<table:table-cell office:value-type="string"><text:p>a shared text of row ${index} and column ${column}</text:p></table:table-cell>`
    }
    return `<table:table-row>${cells}</table:table-row>`
}

const textRow = (index: number): string => `<table:table-row><table:table-cell><text:p>a text of the row number ${index}</text:p></table:table-cell></table:table-row>`

function* manySheets(): Iterable<string> {
    for (let index = 0; index < 4096; index++) {
        yield `<table:table table:name="a long name of the sheet ${index}">${textRow(index).repeat(20)}</table:table>`
    }
}

interface Result { rows: number, cells: number, pauses: number, sheets: number }

interface Case {
    name: string
    mode: string
    tables: () => Iterable<string>
    expected: Partial<Result>
}

const repeatedWideRow = '<table:table-row table:number-rows-repeated="30000"><table:table-cell table:number-columns-repeated="16384" office:value-type="float" office:value="1"/></table:table-row>'

const cases: Case[] = [
    { name: '262,144 rows of 10 cells', mode: 'read', tables: () => table(262144, mixedRow), expected: { rows: 262144, cells: 2621440 } },
    { name: 'one row of 16,384 cells, repeated 30,000 times', mode: 'read', tables: () => table(1, () => repeatedWideRow), expected: { rows: 30000, cells: 491520000 } },
    {
        name: '1,000,000 empty row elements', mode: 'read',
        tables: () => table(1000001, index => index === 1000000 ? textRow(index) : '<table:table-row><table:table-cell/></table:table-row>'),
        expected: { rows: 1, cells: 1 }
    },
    { name: '4,096 sheets read in a loop', mode: 'read', tables: manySheets, expected: { rows: 81920, sheets: 4096 } },
    { name: 'a caller that waits', mode: 'slow', tables: () => table(100000, mixedRow), expected: { rows: 100000, pauses: 5 } }
]

before(() => {
    if (isBun) return
    inputs = fs.mkdtempSync(path.join(os.tmpdir(), 'ods-memory-test-'))
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'test', 'support', 'ods-memory-child.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
})

after(() => {
    if (inputs !== '') fs.rmSync(inputs, { recursive: true, force: true })
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
})

function run(mode: string, file: string): Promise<{ failed: boolean, output: string, errors: string }> {
    return new Promise(resolve => {
        execFile(process.execPath, [`--max-old-space-size=${HEAP_LIMIT_MB}`, child, mode, file], { timeout: 240000 },
            (error, output, errors) => resolve({ failed: error !== null, output, errors }))
    })
}

test(`the .ods reader completes with a ${HEAP_LIMIT_MB} MB heap`, { skip: isBun, concurrency: 3 }, async t => {
    const left = odsTemporaryFolders()
    await Promise.all(cases.map((item, position) => t.test(item.name, async () => {
        const file = await writeInput(String(position), item.tables())
        const result = await run(item.mode, file)
        assert.ok(!result.failed, result.errors.substring(0, 2000))
        const actual = JSON.parse(result.output) as Result
        for (const key of Object.keys(item.expected) as (keyof Result)[]) assert.equal(actual[key], item.expected[key], key)
    })))
    assert.deepEqual(odsTemporaryFolders(), left)
})
