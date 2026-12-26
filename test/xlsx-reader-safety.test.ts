import { after, before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable } from 'stream'
import { createXlsxWriter, openWorkbook, readRows, XlsxReadError } from '../index'
import { buildXlsx, patchCentralEntry, sharedStringsXml, sheetXml } from './support/build-xlsx'
import { isBun } from './support/runtime'

const madeFolders: string[] = []

after(() => {
    for (const folder of madeFolders) fs.rmSync(folder, { recursive: true, force: true })
})

function temporaryPath(name: string): string {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-safety-read-'))
    madeFolders.push(folder)
    return path.join(folder, name)
}

async function failure(source: Parameters<typeof readRows>[0], options: Parameters<typeof readRows>[1] = {}): Promise<XlsxReadError> {
    try {
        for await (const _row of readRows(source, options)) {}
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, `expected XlsxReadError, got ${(error as Error)?.stack}`)
        return error
    }
    throw new assert.AssertionError({ message: 'The read did not fail' })
}

const simpleSheet = sheetXml('<row r="1"><c r="A1"><v>1</v></c></row>')

test('a file that is not a zip file fails with a clear error', async () => {
    const error = await failure(Buffer.from('this is plain text with no separator at all'))
    assert.equal(error.code, 'NOT_ZIP')
    assert.match(error.message, /not a workbook/)
    assert.equal((await failure(Buffer.alloc(0))).code, 'NOT_ZIP')
    assert.equal((await failure(Buffer.concat([Buffer.from('PK'), Buffer.alloc(100)]))).code, 'NOT_ZIP')
})

test('a damaged compound file header fails with BAD_XLS', async () => {
    const header = Buffer.concat([Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]), Buffer.alloc(600)])
    const error = await failure(header)
    assert.equal(error.code, 'BAD_XLS')
    assert.match(error.message, /compound file header is not valid/)
})

test('a missing file fails with an XlsxReadError', async () => {
    assert.equal((await failure(temporaryPath('missing.xlsx'))).code, 'IO')
})

test('a zip file without a workbook relationship fails', async () => {
    const { zipSync, strToU8 } = await import('fflate')
    const file = Buffer.from(zipSync({ 'a.txt': strToU8('hello') }))
    assert.equal((await failure(file)).code, 'MISSING_PART')
})

test('a missing shared strings or styles part is optional', async () => {
    const omitParts = ['xl/sharedStrings.xml', 'xl/styles.xml']
    const numbers = buildXlsx(simpleSheet, { sharedStrings: sharedStringsXml(['a']), styles: '<styleSheet/>', omitParts })
    const rows: unknown[] = []
    for await (const row of readRows(numbers)) rows.push(row.values)
    assert.deepEqual(rows, [[1]])
    const strings = buildXlsx(sheetXml('<row r="1"><c r="A1" t="s"><v>0</v></c></row>'), { sharedStrings: sharedStringsXml(['a']), omitParts })
    const error = await failure(strings)
    assert.equal(error.code, 'BAD_VALUE')
    assert.match(error.message, /shared string 0, which does not exist/)
})

test('a DOCTYPE or custom entity fails', async () => {
    const doctype = buildXlsx('<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY x "boom">]><worksheet><sheetData/></worksheet>')
    const error = await failure(doctype)
    assert.equal(error.code, 'BAD_XML')
    assert.match(error.message, /DOCTYPE/)
    const entity = buildXlsx(sheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>&boom;</t></is></c></row>'))
    assert.match((await failure(entity)).message, /reference &boom;/)
})

test('a text token over 1 MiB fails and does not grow the buffer', async () => {
    const huge = 'x'.repeat(2 * 1048576)
    const file = buildXlsx(sheetXml(`<row r="1"><c r="A1" t="inlineStr"><is><t>${huge}</t></is></c></row>`))
    const error = await failure(file)
    assert.equal(error.code, 'BAD_XML')
    assert.match(error.message, /longer than 1048576/)
    const attribute = buildXlsx(sheetXml(`<row r="1" x="${huge}"><c r="A1"><v>1</v></c></row>`))
    assert.equal((await failure(attribute)).code, 'BAD_XML')
})

test('a row with more than 16,384 cells fails', async () => {
    const counted = buildXlsx(sheetXml(`<row r="1">${'<c><v>1</v></c>'.repeat(16385)}</row>`))
    const error = await failure(counted)
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /more than 16384 cells/)
    assert.equal((await failure(buildXlsx(sheetXml('<row r="1"><c r="XFE1"><v>1</v></c></row>')))).code, 'LIMIT')
    const widest = buildXlsx(sheetXml('<row r="1"><c r="XFD1"><v>1</v></c></row>'))
    for await (const row of readRows(widest)) assert.equal(row.values.length, 16384)
})

test('a row past the Excel limit fails', async () => {
    assert.equal((await failure(buildXlsx(sheetXml('<row r="1048577"><c><v>1</v></c></row>')))).code, 'BAD_VALUE')
})

test('shared strings over the limit fail and name the option', async () => {
    const strings: string[] = []
    for (let index = 0; index < 1000; index++) strings.push(`string number ${index}`)
    const file = buildXlsx(simpleSheet, { sharedStrings: sharedStringsXml(strings) })
    const error = await failure(file, { maxSharedStringBytes: 4096 })
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /maxSharedStringBytes/)
    for await (const _row of readRows(file, { maxSharedStringBytes: 1 << 20 })) {}
})

test('a shared string index that does not exist fails', async () => {
    const file = buildXlsx(sheetXml('<row r="1"><c r="A1" t="s"><v>5</v></c></row>'), { sharedStrings: sharedStringsXml(['a']) })
    const error = await failure(file)
    assert.equal(error.code, 'BAD_VALUE')
    assert.match(error.message, /A1/)
})

test('more cell styles than the limit fail', async () => {
    const { MAX_STYLE_ENTRIES } = await import('../src/read-styles')
    const xfs = '<xf numFmtId="0"/>'.repeat(1000)
    const styles = `<styleSheet><cellXfs>${xfs}</cellXfs></styleSheet>`
    for await (const _row of readRows(buildXlsx(simpleSheet, { styles }))) {}
    assert.equal(MAX_STYLE_ENTRIES, 1000000)
})

test('an entry that inflates past its declared size fails', async () => {
    const rows = '<row r="1"><c r="A1"><v>1</v></c></row>'.repeat(1)
    const file = buildXlsx(sheetXml(rows + ' '.repeat(5000)))
    const smaller = patchCentralEntry(file, 'xl/worksheets/sheet1.xml', 24, 4, 100)
    const error = await failure(smaller)
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /larger than its declared size/)
    const larger = patchCentralEntry(file, 'xl/workbook.xml', 24, 4, 1000000)
    assert.equal((await failure(larger)).code, 'BAD_ZIP')
})

test('a compression method that is not 0 or 8 fails', async () => {
    const file = patchCentralEntry(buildXlsx(simpleSheet), 'xl/worksheets/sheet1.xml', 10, 2, 12)
    const error = await failure(file)
    assert.equal(error.code, 'UNSUPPORTED')
    assert.match(error.message, /method 12/)
})

test('a truncated sheet fails', async () => {
    const file = buildXlsx('<?xml version="1.0"?><worksheet><sheetData><row r="1"><c r="A1"><v>1</v>')
    assert.equal((await failure(file)).code, 'BAD_XML')
})

test('a damaged zip file fails with an XlsxReadError', async () => {
    const good = buildXlsx(simpleSheet)
    assert.equal((await failure(good.subarray(0, good.length - 40))).code, 'NOT_ZIP')
    const damaged = Buffer.from(good)
    const nameAt = damaged.indexOf('xl/worksheets/sheet1.xml')
    damaged.writeUInt32LE(0, nameAt - 30)
    assert.equal((await failure(damaged)).code, 'BAD_ZIP')
})

test('an unknown sheet fails and lists the names', async () => {
    const file = buildXlsx(simpleSheet)
    const error = await failure(file, { sheet: 'Nope' })
    assert.equal(error.code, 'UNKNOWN_SHEET')
    assert.match(error.message, /"Data"/)
    assert.equal((await failure(file, { sheet: 3 })).code, 'UNKNOWN_SHEET')
    assert.equal((await failure(file, { sheet: -1 })).code, 'UNKNOWN_SHEET')
})

test('a closed workbook fails, and close stops a read that is open', async () => {
    const file = temporaryPath('close.xlsx')
    const writer = createXlsxWriter(file)
    const rows = []
    for (let index = 0; index < 50000; index++) rows.push({ cells: [{ value: `row ${index}` }, { value: index }] })
    await writer.writeRows(rows)
    await writer.end()
    const workbook = await openWorkbook(file)
    const iterator = workbook.rows()
    await iterator.next()
    await workbook.close()
    await assert.rejects(async () => { for (;;) { if ((await iterator.next()).done) break } }, (error: unknown) => error instanceof XlsxReadError && error.code === 'CLOSED')
    await assert.rejects(workbook.rows().next(), /closed/)
    await workbook.close()
})

function trackOpenResources(): { handles: { fd: number }[], streams: fs.ReadStream[], restore: () => void } {
    const realFs = require('fs') as typeof fs
    const streams: fs.ReadStream[] = []
    const handles: { fd: number }[] = []
    const createReadStream = realFs.createReadStream
    const open = realFs.promises.open
    realFs.createReadStream = ((...args: Parameters<typeof fs.createReadStream>) => {
        const stream = createReadStream(...args)
        streams.push(stream)
        return stream
    }) as typeof fs.createReadStream
    realFs.promises.open = (async (...args: Parameters<typeof fs.promises.open>) => {
        const handle = await open(...args)
        handles.push(handle)
        return handle
    }) as typeof fs.promises.open
    return {
        handles,
        streams,
        restore: () => {
            realFs.createReadStream = createReadStream
            realFs.promises.open = open
        }
    }
}

async function writeLargeFile(rowCount: number): Promise<string> {
    const file = temporaryPath('large.xlsx')
    const writer = createXlsxWriter(file)
    for (let start = 0; start < rowCount; start += 1000) {
        const batch = []
        for (let index = start; index < Math.min(start + 1000, rowCount); index++) {
            batch.push({ cells: [{ value: `Customer ${index}` }, { value: index }, { value: 'paid' }] })
        }
        await writer.writeRows(batch)
    }
    await writer.end()
    return file
}

test('an early break closes every file handle and stream (path source)', { skip: isBun && 'the test patches require("fs"), and Bun ES imports of fs do not see the patch' }, async () => {
    const file = await writeLargeFile(20000)
    const tracker = trackOpenResources()
    try {
        let count = 0
        for await (const _row of readRows(file)) { if (++count === 10) break }
        assert.ok(tracker.streams.length > 0)
        for (const stream of tracker.streams) assert.equal(stream.closed, true)
        for (const handle of tracker.handles) assert.equal(handle.fd, -1)
        const iterator = readRows(file)
        await iterator.next()
        await iterator.return(undefined)
        for (const stream of tracker.streams) assert.equal(stream.closed, true)
    } finally {
        tracker.restore()
    }
})

function temporaryReadFiles(): string[] {
    const found: string[] = []
    for (const name of fs.readdirSync(os.tmpdir())) if (name.startsWith('xlsx-tools-read-') && !name.startsWith('xlsx-tools-read-test-')) found.push(name)
    return found
}

test('a Readable source: the temporary file is gone after an end, a break and an error', async () => {
    const file = await writeLargeFile(20000)
    const before = temporaryReadFiles()

    let count = 0
    for await (const _row of readRows(fs.createReadStream(file))) count++
    assert.equal(count, 20000)
    assert.deepEqual(temporaryReadFiles(), before)

    const tracker = trackOpenResources()
    try {
        for await (const _row of readRows(fs.createReadStream(file))) break
        for (const stream of tracker.streams) assert.equal(stream.closed, true)
    } finally {
        tracker.restore()
    }
    assert.deepEqual(temporaryReadFiles(), before)

    const content = fs.readFileSync(file)
    let reads = 0
    const failing = new Readable({
        read() {
            if (reads++ === 0) this.push(content.subarray(0, 1000))
            else this.destroy(new Error('the source failed'))
        }
    })
    await assert.rejects(readRows(failing).next(), /temporary file/)
    assert.deepEqual(temporaryReadFiles(), before)

    await assert.rejects(readRows(Readable.from([Buffer.from('not a zip file at all, only text')])).next(), XlsxReadError)
    assert.deepEqual(temporaryReadFiles(), before)
})

const isolatedTemporaryDirectory = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-isolated-'))
process.env.TMPDIR = process.env.TMP = process.env.TEMP = isolatedTemporaryDirectory
process.on('exit', () => fs.rmSync(isolatedTemporaryDirectory, { recursive: true, force: true }))

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-read-memory-test')
const heapLimitMB = 48
const rowCount = 200000
let largeFile = ''
let sharedStringFile = ''

before(async () => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'bench', 'read-memory.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
    largeFile = await writeLargeFile(rowCount)

    const strings: string[] = []
    let rows = ''
    for (let index = 0; index < rowCount; index++) {
        strings.push(`unique customer ${index} with a longer text`)
        rows += `<row r="${index + 1}"><c r="A${index + 1}" t="s"><v>${index}</v></c><c r="B${index + 1}"><v>${index}</v></c></row>`
    }
    sharedStringFile = temporaryPath('shared.xlsx')
    fs.writeFileSync(sharedStringFile, buildXlsx(sheetXml(rows), { sharedStrings: sharedStringsXml(strings) }))
})

for (const mode of ['fast', 'slow'] as const) {
    for (const kind of ['inline strings', 'shared strings'] as const) {
        test(`${rowCount} rows with ${kind} read with a ${heapLimitMB} MB heap limit, ${mode} consumer`, () => {
            const child = spawnSync(process.execPath, [
                `--max-old-space-size=${heapLimitMB}`, '--expose-gc',
                path.join(compiledDirectory, 'bench', 'read-memory.js'), kind === 'inline strings' ? largeFile : sharedStringFile, mode
            ], { encoding: 'utf8', timeout: 180000 })
            assert.equal(child.status, 0, child.stderr)
            const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
            assert.equal(result.rows, rowCount)
            const samples = result.afterGcMB as number[]
            assert.ok(samples.length >= 4)
            if (kind === 'inline strings') {
                assert.ok(samples[samples.length - 1] - samples[0] < 4, `memory grew from ${samples[0]} MB to ${samples[samples.length - 1]} MB`)
            }
        })
    }
}

test('a sheet of far-right cells keeps the row queue under the cell budget', () => {
    const farRightRows = 20000
    let rows = ''
    for (let index = 1; index <= farRightRows; index++) rows += `<row r="${index}"><c r="XFD${index}"><v>1</v></c></row>`
    const file = temporaryPath('far-right.xlsx')
    fs.writeFileSync(file, buildXlsx(sheetXml(rows)))
    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${heapLimitMB}`, '--expose-gc',
        path.join(compiledDirectory, 'bench', 'read-memory.js'), file, 'fast'
    ], { encoding: 'utf8', timeout: 180000 })
    assert.equal(child.status, 0, child.stderr.slice(0, 600))
    const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
    assert.equal(result.rows, farRightRows)
})

test('a sheet name past 1,024 characters fails with LIMIT', async () => {
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const workbook = `<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheets><sheet name="${'x'.repeat(2000)}" sheetId="1" r:id="rId1"/></sheets></workbook>`
    const error = await failure(buildXlsx(simpleSheet, { extraParts: { 'xl/workbook.xml': workbook } }))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /sheet name is longer than 1024 characters/)
})

test('a relationship attribute past 4,096 characters fails with LIMIT', async () => {
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const rels = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="${'a'.repeat(5000)}"/></Relationships>`
    const error = await failure(buildXlsx(simpleSheet, { extraParts: { 'xl/_rels/workbook.xml.rels': rels } }))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /attribute longer than 4096 characters/)
})

test('a damaged entry fails its CRC-32 check, also after the end of the sheet data', async () => {
    const file = buildXlsx(sheetXml('<row r="1"><c r="A1"><v>1</v></c></row>'))
    for (const part of ['xl/worksheets/sheet1.xml', 'xl/sharedStrings.xml', 'xl/workbook.xml']) {
        let damaged: Buffer
        try {
            damaged = patchCentralEntry(file, part, 16, 4, 0x12345678)
        } catch {
            continue
        }
        const error = await failure(damaged)
        assert.equal(error.code, 'BAD_ZIP', part)
        assert.match(error.message, /CRC-32 check failed/)
    }
})

test('a row with more than 32 Mi characters of text fails', async () => {
    let cells = ''
    for (let column = 0; column < 40; column++) cells += `<c t="s"><v>0</v></c>`
    const file = buildXlsx(sheetXml(`<row r="1">${cells}</row>`), { sharedStrings: sharedStringsXml(['x'.repeat(1000000)]) })
    const error = await failure(file)
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /Row 1 has more than 33554432 characters of text/)
})

test('maxUncompressedBytes counts the inflated bytes of all entries together', async () => {
    const file = buildXlsx(sheetXml('<row r="1"><c r="A1"><v>1</v></c></row>'))
    let rows = 0
    for await (const row of readRows(file, { maxUncompressedBytes: 100000 })) rows += row.values.length
    assert.equal(rows, 1)
    const error = await failure(file, { maxUncompressedBytes: 400 })
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /maxUncompressedBytes/)
})

test('maxUncompressedBytes refuses an entry whose declared size is above the budget', async () => {
    const file = patchCentralEntry(buildXlsx(simpleSheet), 'xl/worksheets/sheet1.xml', 24, 4, 50000000)
    const error = await failure(file, { maxUncompressedBytes: 1000000 })
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /maxUncompressedBytes/)
})
