import { after, test } from 'node:test'
import * as assert from 'node:assert/strict'
import realFs from 'fs'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable } from 'stream'
import {
    convert, convertStream, convertToFile, createCsvWriter, createStreamProcessor, createXlsxWriter, csvToXlsx, jsonToXlsx, readRows, xlsToXlsx, xlsxToCsv, xlsxToJson
} from '../index'
import { openFileOutput } from '../src/file-output'

const workFolder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-keep-writers-'))
const TEMPORARY_NAME = /^\.xlsx-tools-[0-9a-f]{16}\.tmp$/
const HEADER = '<tr><th>A</th></tr>'
const TABLE = `<table>${HEADER}<tr><td>1</td></tr></table>`
const LINES = 20000

after(() => fs.rmSync(workFolder, { recursive: true, force: true }))

let folders = 0
function oldFile(name = 'report.out'): { folder: string, target: string } {
    const folder = path.join(workFolder, `case-${++folders}`)
    fs.mkdirSync(folder)
    const target = path.join(folder, name)
    fs.writeFileSync(target, 'old')
    return { folder, target }
}

function assertOldFileAlone(folder: string, target: string): void {
    assert.deepEqual(fs.readdirSync(folder), [path.basename(target)])
    assert.equal(fs.readFileSync(target, 'utf8'), 'old')
}

function temporaryFiles(folder: string): string[] {
    return fs.readdirSync(folder).filter(name => TEMPORARY_NAME.test(name))
}

function longText(index: number): string {
    return `${index}-${Math.imul(index, 2654435761) >>> 0}`
}

let sourceFile: string | undefined
async function source(): Promise<string> {
    if (sourceFile !== undefined) return sourceFile
    const file = path.join(workFolder, 'source.xlsx')
    const writer = createXlsxWriter(file)
    for (let index = 0; index < LINES; index++) await writer.writeRows([{ cells: [{ value: longText(index) }, { value: index }] }])
    await writer.end()
    sourceFile = file
    return file
}

function brokenStream(line: (index: number) => string, start = ''): Readable {
    return Readable.from((function* () {
        yield start
        for (let index = 0; index < LINES; index++) yield line(index)
        throw new Error('the source broke')
    })())
}

const row = (index: number) => ({ cells: [{ value: longText(index) }] })

const failing: [string, (target: string) => Promise<unknown>][] = [
    ['createXlsxWriter with a bad row', async target => {
        const writer = createXlsxWriter(target, { maxRows: 5000 })
        for (let index = 0; index <= 5000; index++) await writer.writeRows([row(index)])
    }],
    ['createXlsxWriter with an abort', async target => {
        const writer = createXlsxWriter(target)
        for (let index = 0; index < 5000; index++) await writer.writeRows([row(index)])
        await writer.abort(new Error('stop'))
        throw new Error('stop')
    }],
    ['createXlsxWriter with an abort before the first row', async target => { await createXlsxWriter(target).abort(); throw new Error('stop') }],
    ['createCsvWriter with a bad value', async target => {
        const writer = createCsvWriter(target)
        for (let index = 0; index < LINES; index++) await writer.addRow([longText(index)])
        await writer.addRow([{} as unknown as string])
    }],
    ['createCsvWriter with an abort', async target => { const writer = createCsvWriter(target); await writer.addRow(['a']); await writer.abort(); throw new Error('stop') }],
    ['createStreamProcessor with a cell limit', async target => {
        const processor = createStreamProcessor(target, { maxHtmlCells: 3000 })
        processor.writeHeader(HEADER)
        for (let index = 0; index < 5000; index++) processor.writeRow(`<tr><td>${longText(index)}</td></tr>`)
    }],
    ['createStreamProcessor with an abort', async target => { const processor = createStreamProcessor(target); processor.writeHeader(HEADER); await processor.abort(); throw new Error('stop') }],
    ['csvToXlsx with a broken source', target => csvToXlsx(brokenStream(index => `${longText(index)},b\n`), target)],
    ['jsonToXlsx with a broken source', target => jsonToXlsx(brokenStream(index => `{"a":"${longText(index)}"},`, '['), target)],
    ['xlsxToCsv with an output limit', async target => xlsxToCsv(await source(), target, { maxOutputBytes: 200000 })],
    ['xlsxToJson with an output limit', async target => xlsxToJson(await source(), target, { maxOutputBytes: 200000 })],
    ['xlsToXlsx with a cell limit', async target => xlsToXlsx(await source(), target, { maxCells: 30000 })],
    ['convert with a bad option', target => convert(TABLE, target, { maxColumnWidth: -1 })],
    ['convertToFile with a bad option', target => convertToFile(TABLE, target, { maxColumnWidth: -1 })],
    ['convertStream with an error in onChunk', target => convertStream(TABLE, target, { chunkSize: 1, onChunk: () => { throw new Error('stop') } })],
    ['createStreamProcessor with a bad option', async target => createStreamProcessor(target, { maxColumnWidth: -1 }).writeHeader(HEADER)]
]

for (const [name, run] of failing) {
    test(`${name} keeps the old file`, async () => {
        const { folder, target } = oldFile()
        await assert.rejects(run(target))
        assertOldFileAlone(folder, target)
        fs.unlinkSync(target)
        await assert.rejects(run(target))
        assert.deepEqual(fs.readdirSync(folder), [])
    })
}

const complete: [string, (target: string) => Promise<unknown>][] = [
    ['createXlsxWriter', async target => { const writer = createXlsxWriter(target); await writer.writeRows([row(1)]); await writer.end() }],
    ['createCsvWriter', async target => { const writer = createCsvWriter(target); await writer.addRow(['a']); await writer.end() }],
    ['createStreamProcessor', async target => { const processor = createStreamProcessor(target); processor.writeHeader(HEADER); await processor.finalize() }],
    ['csvToXlsx', target => csvToXlsx(Readable.from(['a,b\n1,2\n']), target)],
    ['jsonToXlsx', target => jsonToXlsx(Readable.from(['[{"a":1}]']), target)],
    ['xlsxToCsv', async target => xlsxToCsv(await source(), target)],
    ['xlsxToJson', async target => xlsxToJson(await source(), target)],
    ['xlsToXlsx', async target => xlsToXlsx(await source(), target)],
    ['convert', target => convert(TABLE, target)],
    ['convertStream', target => convertStream(TABLE, target)]
]

for (const [name, run] of complete) {
    test(`${name} replaces the old file with one rename`, async () => {
        const { folder, target } = oldFile()
        const original = realFs.promises.rename
        const renamed: string[] = []
        realFs.promises.rename = async (from, to) => {
            assert.equal(fs.readFileSync(target, 'utf8'), 'old')
            renamed.push(path.basename(String(from)))
            await original(from, to)
        }
        try {
            await run(target)
        } finally {
            realFs.promises.rename = original
        }
        assert.equal(renamed.length, 1)
        assert.match(renamed[0], TEMPORARY_NAME)
        assert.deepEqual(fs.readdirSync(folder), [path.basename(target)])
        assert.notEqual(fs.readFileSync(target, 'utf8'), 'old')
    })
}

test('createStreamProcessor writes each part before the call returns, and an error removes the temporary file at once', () => {
    const { folder, target } = oldFile()
    const processor = createStreamProcessor(target, { maxHtmlCells: 30000 })
    processor.writeHeader(HEADER)
    const size = () => fs.statSync(path.join(folder, temporaryFiles(folder)[0])).size
    for (let index = 0; index < 20000; index++) processor.writeRow(`<tr><td>${longText(index)}</td></tr>`)
    assert.ok(size() > 50000, `${size()} bytes on the disk`)
    assert.throws(() => { for (let index = 0; index < 20000; index++) processor.writeRow('<tr><td>x</td></tr>') }, { code: 'LIMIT' })
    assertOldFileAlone(folder, target)
})

test('an abort during the end of a writer waits and gives one clear result', async () => {
    const makers: [string, (target: string) => Promise<{ end: () => Promise<unknown>, abort: (error?: Error) => Promise<void> }>][] = [
        ['createXlsxWriter', async target => { const writer = createXlsxWriter(target); await writer.writeRows([row(1)]); return writer }],
        ['createCsvWriter', async target => { const writer = createCsvWriter(target); await writer.addRow(['a']); return writer }]
    ]
    for (const [name, make] of makers) {
        for (let delay = 0; delay < 12; delay++) {
            const { folder, target } = oldFile()
            const writer = await make(target)
            const ended = writer.end().then(() => true, () => false)
            for (let turn = 0; turn < delay; turn++) await new Promise(resolve => setImmediate(resolve))
            await writer.abort(new Error('stop'))
            const text = fs.readFileSync(target, 'utf8')
            assert.deepEqual(fs.readdirSync(folder), [path.basename(target)], `${name}, ${delay} turns`)
            assert.equal(await ended, text !== 'old', `${name}, ${delay} turns`)
        }
    }
})

test('an abort after end() does nothing', async () => {
    const { target } = oldFile()
    const writer = createXlsxWriter(target)
    await writer.writeRows([row(1)])
    await writer.end()
    const bytes = fs.readFileSync(target)
    await writer.abort()
    assert.ok(fs.readFileSync(target).equals(bytes))
})

test('a writer can replace the file that a loop reads', async () => {
    const { target } = oldFile('data.xlsx')
    fs.copyFileSync(await source(), target)
    const writer = createXlsxWriter(target)
    let expected = 0
    for await (const { values } of readRows(target)) {
        await writer.writeRows([{ cells: values.map(value => ({ value: value as string })) }])
        expected++
    }
    await writer.end()
    let rows = 0
    for await (const { values } of readRows(target)) if (values.length > 0) rows++
    assert.equal(expected, LINES)
    assert.equal(rows, LINES)
})

test('a missing folder fails when the writer opens the output', () => {
    const target = path.join(workFolder, 'missing', 'report.xlsx')
    assert.throws(() => createXlsxWriter(target), { code: 'ENOENT' })
    assert.throws(() => createCsvWriter(target), { code: 'ENOENT' })
})

test('sync writes to a device go directly to it', async () => {
    const device = process.platform === 'win32' ? '\\\\.\\NUL' : '/dev/null'
    for (const stop of [false, true]) {
        const sink = openFileOutput(device, { syncWrites: true })
        sink.write(Buffer.from('new'))
        await (stop ? sink.abort() : sink.close())
        assert.throws(() => sink.write(Buffer.from('late')), /closed/)
    }
    assert.ok(fs.statSync(device).isCharacterDevice())
})
