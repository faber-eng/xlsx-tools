import { after, before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable } from 'stream'
import { openWorkbook, readRows, XlsxReadError } from '../index'
import { FileRandomAccess } from '../src/random-access'
import type { ReadRowsOptions, XlsxSource } from '../index'
import { XlsSheetRows } from '../src/xls-sheet-rows'
import { BIFF_MAX_RECORD_BYTES } from '../src/biff-records'
import { biffRecord, bofRecord, buildCfb, buildWorkbookStream, buildXls, cell, cfbLayout, EOF_RECORD, patchUint32, sstRecords } from './support/build-xls'
import type { XlsSpec } from './support/build-xls'

const isolatedTemporaryDirectory = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-isolated-'))
process.env.TMPDIR = process.env.TMP = process.env.TEMP = isolatedTemporaryDirectory
process.on('exit', () => fs.rmSync(isolatedTemporaryDirectory, { recursive: true, force: true }))

const fixtures = path.join(__dirname, 'fixtures', 'read')

function temporaryDirectory(): string {
    return fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-xls-safety-'))
}

function temporaryReadFiles(): string[] {
    return fs.readdirSync(os.tmpdir()).filter(name => name.startsWith('xlsx-tools-read-')).sort()
}

async function failure(source: XlsxSource, options: ReadRowsOptions = {}): Promise<XlsxReadError> {
    try {
        for await (const _row of readRows(source, options)) {}
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, `expected XlsxReadError, got ${(error as Error)?.stack}`)
        return error
    }
    throw new assert.AssertionError({ message: 'The read did not fail' })
}

function xls(records: Buffer[], spec: Partial<XlsSpec> = {}): Buffer {
    return buildXls({ sheets: [{ name: 'Data', records }], ...spec })
}

function numberRows(count: number): Buffer[] {
    const records: Buffer[] = []
    for (let row = 0; row < count; row++) records.push(cell.number(row, 0, row))
    return records
}

function patchUint16(file: Buffer, offset: number, value: number): Buffer {
    const copy = Buffer.from(file)
    copy.writeUInt16LE(value, offset)
    return copy
}

function patchFat(file: Buffer, sector: number, value: number): Buffer {
    const layout = cfbLayout(file)
    return patchUint32(file, (layout.fatSectors[0] + 1) * layout.sectorSize + sector * 4, value)
}

function directoryEntryOffset(file: Buffer, entry: number): number {
    const layout = cfbLayout(file)
    return (layout.directoryStart + 1) * layout.sectorSize + entry * 128
}

const damaged: { name: string, file: Buffer, code: string }[] = []

function damagedCase(name: string, file: Buffer, code: string, message: RegExp, options: ReadRowsOptions = {}): void {
    damaged.push({ name, file, code })
    test(name, async () => {
        const error = await failure(file, options)
        assert.equal(error.code, code, error.message)
        assert.match(error.message, message)
    })
}

const base = xls(numberRows(600))
const baseStream = buildWorkbookStream({ sheets: [{ name: 'Data', records: numberRows(600) }] })

damagedCase('a damaged FILEPASS record fails with BAD_XLS', xls([cell.number(0, 0, 1)], { filePass: Buffer.alloc(54) }), 'BAD_XLS', /FILEPASS record/)

damagedCase('XOR obfuscation fails with UNSUPPORTED', xls([cell.number(0, 0, 1)], { filePass: Buffer.alloc(6) }), 'UNSUPPORTED', /XOR obfuscation.*Save the file again in Excel/)

test('an encrypted file without a password fails with ENCRYPTED', async () => {
    const encrypted = await failure(path.join(fixtures, 'excel-password.xlsx'))
    assert.equal(encrypted.code, 'ENCRYPTED')
    assert.match(encrypted.message, /Give it with the option "password"/)
    const real = await failure(path.join(fixtures, 'excel-password.xls'))
    assert.equal(real.code, 'ENCRYPTED')
    assert.match(real.message, /Give it with the option "password"/)
})

damagedCase('a compound file without a Workbook stream fails with MISSING_PART',
    buildCfb([{ name: 'SummaryInformation', data: Buffer.alloc(5000) }]), 'MISSING_PART', /no Workbook stream/)

damagedCase('a BIFF5 Book stream fails with UNSUPPORTED', buildCfb([{ name: 'Book', data: Buffer.alloc(5000) }]), 'UNSUPPORTED', /BIFF5/)

damagedCase('a BIFF5 BOF version in a Workbook stream fails with UNSUPPORTED', xls([cell.number(0, 0, 1)], { biffVersion: 0x0500 }), 'UNSUPPORTED', /BIFF5/)

test('a raw BIFF2 to BIFF4 file fails with UNSUPPORTED', async () => {
    for (const id of [0x0009, 0x0209, 0x0409]) {
        const file = Buffer.concat([Buffer.from([id & 0xff, id >> 8, 6, 0, 0, 0, 0x10, 0, 0, 0]), Buffer.alloc(100)])
        const error = await failure(file)
        assert.equal(error.code, 'UNSUPPORTED')
        assert.match(error.message, /Excel 2\.x, 3\.x or 4\.x/)
    }
})

test('an XML file that is not SpreadsheetML fails with UNSUPPORTED', async () => {
    const error = await failure(Buffer.from('<?xml version="1.0"?><data><item/></data>'))
    assert.equal(error.code, 'UNSUPPORTED')
    assert.match(error.message, /not a SpreadsheetML 2003 workbook/)
    assert.match(error.message, /save it as \.xlsx/)
})

damagedCase('a compound file below 512 bytes fails with BAD_XLS',
    Buffer.concat([Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]), Buffer.alloc(100)]), 'BAD_XLS', /too small/)

test('a bad byte order mark or sector size fails with BAD_XLS', async () => {
    const byteOrder = await failure(patchUint16(base, 28, 0xfeff))
    assert.equal(byteOrder.code, 'BAD_XLS')
    assert.match(byteOrder.message, /byte order mark/)
    const sectorSize = await failure(patchUint16(base, 30, 10))
    assert.equal(sectorSize.code, 'BAD_XLS')
    assert.match(sectorSize.message, /sector size/)
    assert.match((await failure(patchUint16(base, 32, 7))).message, /mini sector size/)
    assert.match((await failure(patchUint32(base, 56, 1000))).message, /mini stream cutoff/)
})

damagedCase('a FAT chain loop fails with BAD_XLS', patchFat(base, 4, 3), 'BAD_XLS', /loop in the Workbook chain/)

test('a DIFAT chain loop fails with BAD_XLS', async () => {
    const big = buildCfb([{ name: 'Workbook', data: Buffer.alloc(200000) }])
    const lastSector = (big.length - 512) / 512 - 1
    let file = patchUint32(big, 44, 300)
    file = patchUint32(file, 68, lastSector)
    file = patchUint32(file, 72, 5)
    for (let index = 0; index < 109; index++) file = patchUint32(file, 76 + index * 4, 0)
    file = patchUint32(file, (lastSector + 1) * 512 + 508, lastSector)
    const error = await failure(file)
    assert.equal(error.code, 'BAD_XLS')
    assert.match(error.message, /loop in the DIFAT chain/)
    damaged.push({ name: 'difat', file, code: 'BAD_XLS' })
})

damagedCase('a directory chain loop fails with BAD_XLS', patchFat(base, cfbLayout(base).directoryStart, cfbLayout(base).directoryStart), 'BAD_XLS', /loop in the directory chain/)

damagedCase('a directory tree loop fails with BAD_XLS', patchUint32(base, directoryEntryOffset(base, 1) + 72, 1), 'BAD_XLS', /loop in the directory chain/)

damagedCase('a sector number past the end of the file fails with BAD_XLS', patchFat(base, 6, 0x00abcdef), 'BAD_XLS', /sector 11259375, which is outside the file/)

damagedCase('a special sector value inside a chain fails with BAD_XLS', patchFat(base, 6, 0xfffffffd), 'BAD_XLS', /sector 0xFFFFFFFD/)

damagedCase('a FAT sector count above the file fails with BAD_XLS', patchUint32(base, 44, 5000), 'BAD_XLS', /declares 5000 FAT sectors/)

damagedCase('more than 65536 FAT sectors fails with LIMIT', patchUint32(base, 44, 70000), 'LIMIT', /more than 65536 FAT sectors/)

test('more than 65536 directory entries fails with LIMIT', async () => {
    const big = buildCfb([{ name: 'Workbook', data: Buffer.alloc(9000000) }], { version: 4 })
    const file = patchUint32(big, 48, 4)
    const error = await failure(file)
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /more than 65536 directory entries/)
})

damagedCase('a stream size larger than the file fails with BAD_XLS', patchUint32(base, directoryEntryOffset(base, 1) + 120, 0x7fffffff), 'BAD_XLS', /more than the file can hold/)

damagedCase('a chain shorter than the stream size fails with BAD_XLS', patchFat(base, 8, 0xfffffffe), 'BAD_XLS', /ends before its declared size/)

damagedCase('a truncated file fails with BAD_XLS', base.subarray(0, 512 + 512 * 8 + 100), 'BAD_XLS', /more than the file can hold|outside the file|ends inside sector/)

function withWorkbook(stream: Buffer): Buffer {
    return buildCfb([{ name: 'Workbook', data: stream }], { minimumStreamSize: 0 })
}

test('a MiniFAT sector count above the MiniFAT chain reads the mini stream', async () => {
    const small = withWorkbook(buildWorkbookStream({ sheets: [{ name: 'Data', records: [cell.number(0, 0, 7)] }] }))
    assert.ok(small.readUInt32LE(64) > 0)
    for (const declared of [17, 0xffffffff]) {
        const rows: unknown[] = []
        for await (const row of readRows(patchUint32(small, 64, declared))) rows.push(row.values)
        assert.deepEqual(rows, [[7]])
    }
})

damagedCase('a record longer than 8224 bytes fails with BAD_XLS', xls([cell.number(0, 0, 1), biffRecord(0x00ab, Buffer.alloc(BIFF_MAX_RECORD_BYTES + 1))]), 'BAD_XLS', /longer than 8224 bytes/)

damagedCase('a truncated record fails with BAD_XLS', withWorkbook(baseStream.subarray(0, baseStream.length - 2)), 'BAD_XLS', /ends inside a record/)

damagedCase('a short MULRK fails with BAD_XLS', xls([biffRecord(0x00bd, Buffer.alloc(11))]), 'BAD_XLS', /record 0x00BD at byte \d+ of the Workbook stream is too short/)

function counts(total: number): Buffer {
    const buffer = Buffer.alloc(8)
    buffer.writeUInt32LE(total, 0)
    buffer.writeUInt32LE(total, 4)
    return buffer
}

damagedCase('an SST that ends inside a string fails with BAD_XLS',
    xls([cell.number(0, 0, 1)], { sst: [biffRecord(0x00fc, Buffer.concat([counts(1), Buffer.from([10, 0, 0]), Buffer.from('abc')]))] }),
    'BAD_XLS', /shared string table ends inside a string/)

test('a huge cbExtRst fails with BAD_XLS and allocates nothing', async () => {
    const header = Buffer.alloc(7)
    header.writeUInt16LE(1, 0)
    header.writeUInt8(0x04, 2)
    header.writeUInt32LE(0xfffffff0, 3)
    const file = xls([cell.number(0, 0, 1)], { sst: [biffRecord(0x00fc, Buffer.concat([counts(1), header, Buffer.from('a')]))] })
    const before = process.memoryUsage().arrayBuffers
    const error = await failure(file)
    assert.equal(error.code, 'BAD_XLS')
    assert.match(error.message, /shared string table ends inside a string/)
    assert.ok(process.memoryUsage().arrayBuffers - before < 2000000)
    damaged.push({ name: 'huge cbExtRst', file, code: 'BAD_XLS' })
})

test('a huge declared SST count allocates nothing', async () => {
    const strings = Buffer.concat([Buffer.from([2, 0, 0]), Buffer.from('ab'), Buffer.from([2, 0, 0]), Buffer.from('cd')])
    const sst = biffRecord(0x00fc, Buffer.concat([counts(0xffffffff), strings]))
    const file = xls([cell.labelSst(0, 0, 1)], { sst: [sst] })
    const before = process.memoryUsage().arrayBuffers
    const rows: unknown[] = []
    for await (const row of readRows(file)) rows.push(row.values)
    assert.deepEqual(rows, [['cd']])
    assert.ok(process.memoryUsage().arrayBuffers - before < 2000000)
})

function offsetOfRecord(stream: Buffer, id: number, occurrence = 0): number {
    let seen = 0
    for (let position = 0; position + 4 <= stream.length; position += 4 + stream.readUInt16LE(position + 2)) {
        if (stream.readUInt16LE(position) === id && seen++ === occurrence) return position
    }
    throw new Error('record not found')
}

damagedCase('a sheet offset outside the stream fails with BAD_XLS',
    withWorkbook(patchUint32(baseStream, offsetOfRecord(baseStream, 0x0085) + 4, 0x00ffffff)), 'BAD_XLS', /starts at byte 16777215, outside the Workbook stream/)

damagedCase('a sheet without EOF fails with BAD_XLS', withWorkbook(baseStream.subarray(0, baseStream.length - 4)), 'BAD_XLS', /ends before its EOF record/)

test('a sheet whose first record is not BOF fails with BAD_XLS', async () => {
    const stream = buildWorkbookStream({ sheets: [{ name: 'Data', records: [cell.number(0, 0, 1)] }] })
    const sheetStart = offsetOfRecord(stream, 0x0809, 1)
    const patched = Buffer.from(stream)
    patched.writeUInt16LE(0x0203, sheetStart)
    const error = await failure(withWorkbook(patched))
    assert.equal(error.code, 'BAD_XLS')
    assert.match(error.message, /does not start with a BOF record/)
})

const nested: Buffer[] = []
for (let level = 0; level < 17; level++) nested.push(bofRecord(0x0020))
damagedCase('substreams nested deeper than 16 fail with BAD_XLS', xls(nested), 'BAD_XLS', /nested more than 16 levels deep/)

damagedCase('a cell past column 256 fails with BAD_XLS', xls([cell.number(0, 256, 1)]), 'BAD_XLS', /Row 1 has a cell in column 257, past the \.xls limit of 256 columns/)

test('a cell for a row after the sort window fails with UNSUPPORTED', async () => {
    const records = numberRows(1100)
    records.push(cell.number(0, 1, 1))
    const file = xls(records)
    const error = await failure(file)
    assert.equal(error.code, 'UNSUPPORTED')
    assert.match(error.message, /has a cell in row 1 after row \d+\. The reader sorts 1024 rows at most/)
    damaged.push({ name: 'order', file, code: 'UNSUPPORTED' })
    const inside = numberRows(1024)
    inside.push(cell.number(0, 1, 1))
    const rows: unknown[] = []
    for await (const row of readRows(xls(inside))) rows.push(row.values)
    assert.equal(rows.length, 1024)
    assert.deepEqual(rows[0], [0, 1])
})

function conversion(): ConstructorParameters<typeof XlsSheetRows>[0] {
    return { text: undefined, strings: undefined, dateStyles: undefined, date1904: false, dateTimeZone: 'utc', blankRows: false }
}

function feed(handler: XlsSheetRows, record: Buffer, offset: number): number {
    handler.record(record.readUInt16LE(0), record, 4, record.length - 4, offset)
    return offset + record.length
}

test('a sort window over the text limit flushes and stays bounded', () => {
    const handler = new XlsSheetRows(conversion(), 'Data')
    let offset = feed(handler, bofRecord(0x0010), 0)
    const text = 'x'.repeat(7000)
    let flushedAt = -1
    for (let row = 0; row < 1000; row++) {
        for (let column = 0; column < 6; column++) offset = feed(handler, cell.label(row, column, text), offset)
        if (flushedAt === -1 && handler.queueNumbers.length > 0) flushedAt = row
    }
    assert.ok(flushedAt > 700 && flushedAt < 800, `the first flush came at row ${flushedAt}`)
    for (let row = 0; row < handler.queueNumbers.length; row++) assert.equal(handler.queueNumbers[row], row + 1)
    feed(handler, EOF_RECORD, offset)
    assert.equal(handler.queueNumbers.length, 1000)
})

test('a row of 256 cells with the longest texts stays under the row text limit', async () => {
    const strings: string[] = []
    const cells: Buffer[] = []
    for (let column = 0; column < 256; column++) {
        strings.push(String.fromCharCode(97 + (column % 26)).repeat(65535))
        cells.push(cell.labelSst(0, column, column))
    }
    const rows: number[] = []
    for await (const row of readRows(xls(cells, { sst: sstRecords(strings) }))) {
        let total = 0
        for (const value of row.values) total += (value as string).length
        rows.push(total)
    }
    assert.deepEqual(rows, [256 * 65535])
    assert.ok(256 * 65535 < 33554432)
})

test('more than 1,000,000 XF records fail with LIMIT', async () => {
    const records = Buffer.alloc(8 * 1000001)
    for (let index = 0; index < 1000001; index++) {
        records.writeUInt16LE(0x00e0, index * 8)
        records.writeUInt16LE(4, index * 8 + 2)
    }
    const error = await failure(xls([cell.number(0, 0, 1)], { xfFormats: [], extraGlobals: [records] }))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /more than 1000000 cell styles/)
})

test('more than 4096 sheets fail with LIMIT', async () => {
    const sheets = []
    for (let index = 0; index < 4097; index++) sheets.push({ name: `S${index}`, records: [] })
    const error = await failure(buildXls({ sheets }))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /more than 4096 sheets/)
})

damagedCase('a non-finite NUMBER fails with BAD_VALUE', xls([cell.number(0, 0, 1), cell.number(0, 1, Infinity)]), 'BAD_VALUE', /Cell B1 is not valid: the number is not finite/)

damagedCase('a LABELSST index that does not exist fails with BAD_VALUE', xls([cell.labelSst(0, 0, 5)]), 'BAD_VALUE', /Cell A1 is not valid: it points to the shared string 5, which does not exist/)

test('maxUncompressedBytes refuses a Workbook stream above the budget at open', async () => {
    await assert.rejects(openWorkbook(base, { maxUncompressedBytes: 100 }), (error: XlsxReadError) =>
        error.code === 'LIMIT' && /maxUncompressedBytes/.test(error.message))
})

test('maxUncompressedBytes counts the bytes of all sheet reads together', async () => {
    const size = baseStream.length
    const workbook = await openWorkbook(base, { maxUncompressedBytes: Math.floor(size * 3.5) })
    try {
        let rows = 0
        for await (const _row of workbook.rows()) rows++
        assert.equal(rows, 600)
        await assert.rejects(async () => { for await (const _row of workbook.rows()) {} }, (error: XlsxReadError) =>
            error.code === 'LIMIT' && /maxUncompressedBytes/.test(error.message))
    } finally {
        await workbook.close()
    }
})

test('a closed .xls workbook fails, and close stops a read that is open', async () => {
    const directory = temporaryDirectory()
    const target = path.join(directory, 'long.xls')
    fs.writeFileSync(target, xls(numberRows(20000)))
    const closedFirst = await openWorkbook(target)
    await closedFirst.close()
    await closedFirst.close()
    await assert.rejects(closedFirst.rows().next(), (error: XlsxReadError) => error.code === 'CLOSED')

    const workbook = await openWorkbook(target)
    const generator = workbook.rows()
    let rows = 0
    await assert.rejects(async () => {
        for await (const _row of generator) {
            rows++
            if (rows === 1) await workbook.close()
        }
    }, (error: XlsxReadError) => error.code === 'CLOSED')
    assert.ok(rows < 20000)
    fs.rmSync(directory, { recursive: true, force: true })
})

test('an early break closes the file handle (path source)', async () => {
    const directory = temporaryDirectory()
    const target = path.join(directory, 'break.xls')
    fs.writeFileSync(target, xls(numberRows(5000)))
    const original = fs.promises.open
    let opens = 0
    let closes = 0
    ;(fs.promises as { open: unknown }).open = async (...args: Parameters<typeof original>) => {
        opens++
        const handle = await original(...args)
        const close = handle.close.bind(handle)
        handle.close = async () => {
            closes++
            return close()
        }
        return handle
    }
    try {
        for await (const _row of readRows(target)) break
        assert.ok(opens >= 1)
        assert.equal(closes, opens)
    } finally {
        ;(fs.promises as { open: unknown }).open = original
        fs.rmSync(directory, { recursive: true, force: true })
    }
})

test('a Readable .xls source: the temporary file is gone after an end, a break and an error', async () => {
    const before = temporaryReadFiles()
    const file = xls(numberRows(3000))
    const pieces = (): Readable => Readable.from([file.subarray(0, 1000), file.subarray(1000)])
    for await (const _row of readRows(pieces())) {}
    assert.deepEqual(temporaryReadFiles(), before)
    for await (const _row of readRows(pieces())) break
    assert.deepEqual(temporaryReadFiles(), before)
    let reads = 0
    const failing = new Readable({
        read() {
            if (reads++ === 0) this.push(file.subarray(0, 1000))
            else this.destroy(new Error('the source failed'))
        }
    })
    await assert.rejects(readRows(failing).next(), /temporary file/)
    assert.deepEqual(temporaryReadFiles(), before)
    await assert.rejects(readRows(Readable.from([base.subarray(0, 700)])).next(), XlsxReadError)
    assert.deepEqual(temporaryReadFiles(), before)
    await assert.rejects(readRows(Readable.from([Buffer.from('plain text, not a workbook')])).next(), XlsxReadError)
    assert.deepEqual(temporaryReadFiles(), before)
})

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-read-xls-memory-test')
const heapLimitMB = 48
const sheetCount = 4
const rowsPerSheet = 65536
let memoryDirectory = ''
let textFile = ''
let sharedStringFile = ''

function sheetBlocks(withSharedStrings: boolean): Buffer {
    const blocks: Buffer[] = []
    for (let start = 0; start < rowsPerSheet; start += 32) {
        const records: Buffer[] = []
        for (let row = start; row < start + 32; row++) records.push(cell.row(row))
        for (let row = start; row < start + 32; row++) {
            records.push(withSharedStrings ? cell.labelSst(row, 0, row) : cell.label(row, 0, `customer ${row} with a longer text to fill the row`))
            records.push(cell.number(row, 1, row * 13.37))
            records.push(cell.rk(row, 2, ((row << 2) | 2) >>> 0))
        }
        records.push(cell.dbcell())
        blocks.push(Buffer.concat(records))
    }
    return Buffer.concat(blocks)
}

before(() => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'bench', 'read-xls-memory.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
    const directory = temporaryDirectory()
    memoryDirectory = directory
    const sheets = []
    for (let index = 0; index < sheetCount; index++) sheets.push({ name: `Sheet${index + 1}`, records: [sheetBlocks(false)] })
    textFile = path.join(directory, 'text.xls')
    fs.writeFileSync(textFile, buildXls({ sheets }))
    const strings: string[] = []
    for (let index = 0; index < rowsPerSheet; index++) strings.push(`unique customer ${index} with a longer text`)
    const sharedSheets = []
    for (let index = 0; index < sheetCount; index++) sharedSheets.push({ name: `Sheet${index + 1}`, records: [sheetBlocks(true)] })
    sharedStringFile = path.join(directory, 'shared.xls')
    fs.writeFileSync(sharedStringFile, buildXls({ sheets: sharedSheets, sst: sstRecords(strings) }))
})

after(() => {
    if (memoryDirectory !== '') fs.rmSync(memoryDirectory, { recursive: true, force: true })
})

for (const mode of ['fast', 'slow'] as const) {
    test(`${sheetCount * rowsPerSheet} rows of .xls read with a ${heapLimitMB} MB heap limit, ${mode} consumer`, () => {
        for (const file of [textFile, sharedStringFile]) {
            const child = spawnSync(process.execPath, [
                `--max-old-space-size=${heapLimitMB}`, '--expose-gc',
                path.join(compiledDirectory, 'bench', 'read-xls-memory.js'), file, mode
            ], { encoding: 'utf8', timeout: 240000 })
            assert.equal(child.status, 0, child.stderr)
            const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
            assert.equal(result.rows, sheetCount * rowsPerSheet)
            const samples = result.afterGcMB as number[]
            assert.ok(samples.length >= 8)
            if (file === textFile) {
                assert.ok(samples[samples.length - 1] - samples[0] < 4, `memory grew from ${samples[0]} MB to ${samples[samples.length - 1]} MB`)
            }
        }
    })
}

test('every damaged-file test also passes with the file as a Readable', async () => {
    assert.ok(damaged.length >= 25)
    const before = temporaryReadFiles()
    const directory = temporaryDirectory()
    for (const item of damaged) {
        const chunks: Buffer[] = []
        for (let start = 0; start < item.file.length; start += 5000) chunks.push(item.file.subarray(start, start + 5000))
        const streamError = await failure(Readable.from(chunks))
        assert.equal(streamError.code, item.code, item.name)
        const target = path.join(directory, 'damaged.xls')
        fs.writeFileSync(target, item.file)
        assert.equal((await failure(target)).code, item.code, item.name)
        assert.equal((await failure(new Uint8Array(item.file))).code, item.code, item.name)
    }
    assert.deepEqual(temporaryReadFiles(), before)
    fs.rmSync(directory, { recursive: true, force: true })
})

async function capturingTemporaryDirectories<T>(run: (directories: string[]) => Promise<T>): Promise<T> {
    const original = fs.promises.mkdtemp
    const directories: string[] = []
    ;(fs.promises as { mkdtemp: unknown }).mkdtemp = async (...args: Parameters<typeof original>) => {
        const directory = await original(...args)
        directories.push(directory)
        return directory
    }
    try {
        return await run(directories)
    } finally {
        ;(fs.promises as { mkdtemp: unknown }).mkdtemp = original
    }
}

test('a failing file close still removes the temporary file of a Readable source', async () => {
    await capturingTemporaryDirectories(async directories => {
        const workbook = await openWorkbook(Readable.from([xls(numberRows(100))]))
        assert.equal(directories.length, 1)
        assert.ok(fs.existsSync(directories[0]))
        const original = FileRandomAccess.prototype.close
        FileRandomAccess.prototype.close = async function (this: FileRandomAccess) {
            await original.call(this)
            throw new Error('close failed')
        }
        try {
            await assert.rejects(workbook.close(), /close failed/)
        } finally {
            FileRandomAccess.prototype.close = original
        }
        assert.equal(fs.existsSync(directories[0]), false)
    })
})

test('maxSourceBytes stops the copy of a Readable, removes the temporary file and throws LIMIT', async () => {
    await capturingTemporaryDirectories(async directories => {
        let produced = 0
        const endless = new Readable({
            read() {
                produced += 16384
                this.push(Buffer.alloc(16384, 1))
            }
        })
        await assert.rejects(openWorkbook(endless, { maxSourceBytes: 100000 }), (error: XlsxReadError) => {
            assert.equal(error.code, 'LIMIT')
            assert.match(error.message, /larger than 100000 bytes.*maxSourceBytes/)
            return true
        })
        assert.ok(produced < 1000000, `the source produced ${produced} bytes`)
        assert.equal(directories.length, 1)
        assert.equal(fs.existsSync(directories[0]), false)

        const file = xls(numberRows(100))
        await assert.rejects(openWorkbook(Readable.from([file]), { maxSourceBytes: file.length - 1 }), { code: 'LIMIT' })
        await assert.rejects(openWorkbook(file, { maxSourceBytes: file.length - 1 }), { code: 'LIMIT' })
        const workbook = await openWorkbook(Readable.from([file]), { maxSourceBytes: file.length })
        await workbook.close()
        assert.equal(directories.length, 3)
        for (const directory of directories) assert.equal(fs.existsSync(directory), false)
        await assert.rejects(openWorkbook(file, { maxSourceBytes: -1 }), TypeError)
    })
})
