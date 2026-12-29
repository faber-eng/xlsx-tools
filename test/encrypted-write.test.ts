import './support/own-temporary-folder'
import { after, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { createHash } from 'crypto'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Writable } from 'stream'
import { inspect } from 'util'
import { unzipSync } from 'fflate'
import {
    convert, convertStream, convertToBuffer, convertToFile, createStreamProcessor, createXlsxWriter, csvToXlsx, jsonToXlsx, openTemplate, openWorkbook,
    readRows, WorkbookLimitError, xlsToXlsx, XlsxReadError, XlsxWriter, XlsxWriterOptions
} from '../index'
import { BufferSink } from '../src/byte-sink'
import { CompoundFile } from '../src/cfb-reader'
import { ENCRYPTED_LIMITS, EncryptingSink } from '../src/encrypted-sink'
import { EncryptedSource } from '../src/encrypted-source'
import { BufferRandomAccess } from '../src/random-access'
import { SpoolCipher } from '../src/spool-cipher'
import { buildImageFixtures, gradientBytes } from './support/encrypted-write-helpers'
import { buildEncryptedXls } from './support/build-encrypted-xls'
import { collect, simpleTemplate } from './support/build-template'
import { isBun } from './support/runtime'
import { buildXls, cell } from './support/build-xls'
import { CollectingWritable } from './support/convert-helpers'
import { decryptFile } from './support/decrypt-encrypted'

const PASSWORD = 'Zq9 unique \u00e4 \u20ac \ud83d\udd11 password'
const SPOOL = /^xlsx-tools-encrypt-/
const OUTPUT_TEMPORARY = /^\.xlsx-tools-[0-9a-f]{16}\.tmp$/
const TABLE = '<table><tr><th>A</th></tr><tr><td>1</td></tr></table>'
const workFolder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-encrypted-write-'))
const unhandled: unknown[] = []
const onUnhandled = (reason: unknown): void => { unhandled.push(reason) }
process.on('unhandledRejection', onUnhandled)

after(() => {
    process.off('unhandledRejection', onUnhandled)
    fs.rmSync(workFolder, { recursive: true, force: true })
})

let folders = 0
function newFolder(): string {
    const folder = path.join(workFolder, `case-${++folders}`)
    fs.mkdirSync(folder)
    return folder
}

function spools(folder = os.tmpdir()): string[] {
    return fs.readdirSync(folder).filter(name => SPOOL.test(name))
}

async function inTemporaryFolder<T>(run: (folder: string) => Promise<T>): Promise<T> {
    const folder = newFolder()
    const saved = { TMPDIR: process.env.TMPDIR, TEMP: process.env.TEMP, TMP: process.env.TMP }
    process.env.TMPDIR = process.env.TEMP = process.env.TMP = folder
    try {
        return await run(folder)
    } finally {
        for (const [name, value] of Object.entries(saved)) {
            if (value === undefined) delete process.env[name]
            else process.env[name] = value
        }
    }
}

async function rowsOf(file: string | Buffer, password: string | undefined = PASSWORD, sheet = 0): Promise<unknown[][]> {
    const rows: unknown[][] = []
    for await (const row of readRows(file, { password, sheet })) rows.push(row.values)
    return rows
}

/** Reads the file with the reader of the library and with the decryption of the tests. Gives the plain package. */
async function bothReaders(file: Buffer, password = PASSWORD): Promise<Buffer> {
    const independent = decryptFile(file, password).plain
    const access = new BufferRandomAccess(file)
    const source = await EncryptedSource.open(access, await CompoundFile.open(access), password)
    try {
        assert.equal(source.size, independent.length)
        assert.ok((await source.read(0, source.size)).equals(independent), 'the reader and the test decryption give other bytes')
    } finally {
        await source.close()
    }
    return independent
}

async function sealed(plain: Buffer, chunkBytes = 100000): Promise<Buffer> {
    const output = new BufferSink()
    const sink = new EncryptingSink(() => output, PASSWORD, undefined)
    for (let at = 0; at < plain.length; at += chunkBytes) {
        sink.write(plain.subarray(at, at + chunkBytes))
        await sink.flushed()
    }
    await sink.close()
    return output.toBuffer()
}

function partsOf(packageBytes: Buffer): Record<string, string> {
    const parts: Record<string, string> = {}
    for (const [name, bytes] of Object.entries(unzipSync(packageBytes))) parts[name] = createHash('sha256').update(bytes).digest('hex')
    return parts
}

test('a package of each border size comes back, through both readers', async () => {
    for (const size of [1, 15, 16, 17, 4079, 4080, 4081, 4087, 4088, 4089, 4095, 4096, 4097, 8192, 65535, 65536, 65537, 200000]) {
        const plain = gradientBytes(size)
        const file = await sealed(plain, size < 100 ? 1 : 1000)
        const decrypted = decryptFile(file, PASSWORD)
        assert.ok(decrypted.plain.equals(plain), `size ${size}`)
        assert.equal(decrypted.directoryEntries, 11)
        assert.equal(decrypted.spinCount, 100000)
        if (size >= 22) assert.ok((await bothReaders(file)).equals(plain), `size ${size}`)
    }
    assert.deepEqual(spools(), [])
})

test('the streams of a file are the streams of the design', async () => {
    const { streams, infoXml, packageKey } = decryptFile(await sealed(gradientBytes(100)), PASSWORD)
    assert.deepEqual([...streams.keys()].sort(), [
        '\x06DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace', '\x06DataSpaces/DataSpaceMap',
        '\x06DataSpaces/TransformInfo/StrongEncryptionTransform/\x06Primary', '\x06DataSpaces/Version', 'EncryptedPackage', 'EncryptionInfo'
    ])
    const hex = (name: string): string => (streams.get(name) as Buffer).toString('hex')
    const utf16 = (text: string): string => Buffer.from(text, 'utf16le').toString('hex')
    assert.equal(hex('\x06DataSpaces/Version'), '3c000000' + utf16('Microsoft.Container.DataSpaces') + '010000000100000001000000')
    assert.equal(hex('\x06DataSpaces/DataSpaceMap'), '08000000' + '01000000' + '68000000' + '01000000' + '00000000' +
        '20000000' + utf16('EncryptedPackage') + '32000000' + utf16('StrongEncryptionDataSpace') + '0000')
    assert.equal(hex('\x06DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace'), '08000000' + '01000000' + '32000000' + utf16('StrongEncryptionTransform') + '0000')
    assert.equal(hex('\x06DataSpaces/TransformInfo/StrongEncryptionTransform/\x06Primary'), '58000000' + '01000000' +
        '4c000000' + utf16('{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}') + '4e000000' + utf16('Microsoft.Container.EncryptionTransform') + '0000' +
        '010000000100000001000000' + '00000000' + '10000000' + '00000000' + '04000000')
    assert.ok(infoXml.startsWith('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption"'))
    assert.ok(!infoXml.slice(60).includes('\n'))
    assert.equal(packageKey.length, 32)
})

test('each file has new random values', async () => {
    const plain = gradientBytes(5000)
    const first = decryptFile(await sealed(plain), PASSWORD)
    const second = decryptFile(await sealed(plain), PASSWORD)
    assert.ok(!first.packageKey.equals(second.packageKey))
    assert.ok(!first.keySalt.equals(second.keySalt))
    assert.ok(!first.passwordSalt.equals(second.passwordSalt))
    assert.ok(!(first.streams.get('EncryptedPackage') as Buffer).equals(second.streams.get('EncryptedPackage') as Buffer))
})

test('random sizes and random chunks with a fixed seed come back', async () => {
    let seed = 7
    const next = (limit: number): number => (seed = (seed * 48271) % 2147483647) % limit
    for (let round = 0; round < 12; round++) {
        const plain = gradientBytes(22 + next(150000))
        assert.ok((await bothReaders(await sealed(plain, 1 + next(70000)))).equals(plain), `round ${round}, size ${plain.length}`)
    }
})

test('109 and 110 FAT sectors, and 2 DIFAT sectors', async () => {
    const cases: [number, number, number][] = [[13835, 109, 0], [13836, 110, 1], [30300, 239, 2]]
    for (const [packageSectors, fatSectors, difatSectors] of cases) {
        const plain = gradientBytes(packageSectors * 512 - 16)
        const file = await sealed(plain)
        const decrypted = decryptFile(file, PASSWORD)
        assert.deepEqual([decrypted.fatSectors, decrypted.difatSectors], [fatSectors, difatSectors], `${packageSectors} sectors`)
        assert.ok(decrypted.plain.equals(plain))
        assert.ok((await bothReaders(file)).equals(plain))
    }
})

test('a password export of rows, pictures and a chart has the parts of the plain export', async () => {
    const images = buildImageFixtures()
    const build = async (options: XlsxWriterOptions): Promise<Buffer> => {
        const output = new CollectingWritable()
        const writer = createXlsxWriter(output, options)
        await writer.writeObjects([{ month: 'Jan', total: 5 }, { month: 'Feb', total: 7 }])
        for (let index = 0; index < 400; index++) {
            await writer.writeRows([{ cells: [{ value: index }, { value: '', image: { source: images.small, alt: `picture number ${index}` } }] }])
        }
        await writer.addImage(images.large, { cell: 'D2' })
        await writer.addChart({ type: 'column', cell: 'F2', categories: 'A', series: [{ values: 'B' }], title: 'Totals' })
        const result = await writer.end()
        assert.equal(result.images, 401)
        return output.bytes
    }
    const plain = await build({})
    const protectedFile = await build({ password: PASSWORD })
    const parts = partsOf(await bothReaders(protectedFile))
    assert.ok(Object.keys(parts).includes('xl/media/image2.png'))
    assert.deepEqual(parts, partsOf(plain))
    assert.deepEqual(spools(), [])
})

function filesUnder(folder: string): Buffer[] {
    const files: Buffer[] = []
    for (const entry of fs.readdirSync(folder, { withFileTypes: true })) {
        const full = path.join(folder, entry.name)
        if (entry.isDirectory()) files.push(...filesUnder(full))
        else files.push(fs.readFileSync(full))
    }
    return files
}

test('no temporary file of a password export holds a text, a picture or the package', async () => {
    const images = buildImageFixtures()
    const secrets = ['Confidential salary', 'Confidential chart title', 'Confidential alt text', 'xl/worksheets/sheet1.xml']
    const search = async (password: string | undefined): Promise<{ found: string[], spool: number }> => {
        const tempDir = newFolder()
        const writer = createXlsxWriter(path.join(newFolder(), 'out.xlsx'), { password, tempDir })
        await writer.writeObjects([{ name: 'Confidential salary', total: 1 }])
        await writer.addChart({ type: 'column', cell: 'F2', categories: 'A', series: [{ values: 'B' }], title: 'Confidential chart title' })
        const source = images.large
        for (let index = 0; index < 300; index++) await writer.writeRows([{ cells: [{ value: 'Confidential salary' }, { value: '', image: { source, alt: 'Confidential alt text' } }] }])
        for (let index = 0; index < 20000; index++) await writer.writeRows([{ cells: [{ value: index }, { value: `Confidential salary ${Math.imul(index, 2654435761)}` }] }])
        const files = filesUnder(tempDir)
        const found = secrets.filter(secret => files.some(file => file.includes(secret)))
        if (files.some(file => file.includes(source.subarray(100, 164)))) found.push('picture')
        const spool = spools(tempDir).length === 0 ? 0 : fs.statSync(path.join(tempDir, spools(tempDir)[0], 'package')).size
        await writer.end()
        assert.deepEqual(fs.readdirSync(tempDir), [])
        return { found, spool }
    }
    assert.deepEqual((await search(undefined)).found, ['Confidential alt text', 'picture'])
    const plainOutput = newFolder()
    const writer = createXlsxWriter(path.join(plainOutput, 'out.xlsx'))
    await writer.writeObjects([{ name: 'Confidential salary' }])
    await writer.addChart({ type: 'column', cell: 'F2', categories: 'A', series: [{ values: 'A' }], title: 'Confidential chart title' })
    await writer.end()
    const parts = Object.values(unzipSync(fs.readFileSync(path.join(plainOutput, 'out.xlsx')))).map(part => Buffer.from(part))
    assert.deepEqual(secrets.slice(0, 2).filter(secret => parts.some(part => part.includes(secret))), secrets.slice(0, 2))
    const protectedExport = await search(PASSWORD)
    assert.deepEqual(protectedExport.found, [])
    assert.ok(protectedExport.spool >= 65536, `the package spool has ${protectedExport.spool} bytes`)
})

test('a refused picture and the next picture at the same place get two start values', async () => {
    const images = buildImageFixtures()
    const starts: string[] = []
    const real = SpoolCipher.prototype.newStart
    SpoolCipher.prototype.newStart = function (this: SpoolCipher): Buffer {
        const start = real.call(this)
        starts.push(start.toString('hex'))
        return start
    }
    try {
        const output = new CollectingWritable()
        const writer = createXlsxWriter(output, { password: PASSWORD, maxImageBytes: images.small.length + 10 })
        async function* tooLarge(): AsyncGenerator<Buffer> {
            yield images.small
            yield images.small
        }
        await writer.addImage(tooLarge(), { cell: 'A1' })
        await writer.addImage(images.small, { cell: 'A2' })
        const result = await writer.end()
        assert.deepEqual([result.images, result.skippedImages], [1, 1])
        const media = unzipSync(await bothReaders(output.bytes))['xl/media/image1.png']
        assert.ok(Buffer.from(media).equals(images.small))
    } finally {
        SpoolCipher.prototype.newStart = real
    }
    assert.equal(starts.length, 3, 'two pictures and one drawing')
    assert.equal(new Set(starts).size, 3)
})

test('a read at an offset starts at the right counter, also with a carry over all 16 bytes', () => {
    const cipher = new SpoolCipher()
    for (const start of [cipher.newStart(), Buffer.alloc(16, 0xff), Buffer.from('000000000000000000000000fffffffe', 'hex')]) {
        const whole = cipher.cipherAt(start, 0).update(Buffer.alloc(9000))
        for (const offset of [1, 15, 16, 17, 31, 32, 4095, 4096, 4097, 8191]) {
            assert.ok(cipher.cipherAt(start, offset).update(Buffer.alloc(100)).equals(whole.subarray(offset, offset + 100)), `offset ${offset}`)
        }
    }
})

test('each convert function and the stream processor make a file with the password', async () => {
    await inTemporaryFolder(async temporary => {
        const folder = newFolder()
        const toFile = path.join(folder, 'file.xlsx')
        const streamed = path.join(folder, 'stream.xlsx')
        await convert(TABLE, path.join(folder, 'convert.xlsx'), { password: PASSWORD })
        await convertToFile(TABLE, toFile, { password: PASSWORD })
        await convertStream(TABLE, streamed, { password: PASSWORD })
        const results = [
            fs.readFileSync(path.join(folder, 'convert.xlsx')), fs.readFileSync(toFile), fs.readFileSync(streamed),
            await convertToBuffer(TABLE, { password: PASSWORD }),
            await convert(TABLE, undefined, { password: PASSWORD }) as Buffer,
            await convertStream(TABLE, undefined, { password: PASSWORD }) as Buffer
        ]
        for (const output of [path.join(folder, 'processor.xlsx'), undefined]) {
            const processor = createStreamProcessor(output, { password: PASSWORD })
            processor.writeHeader('<tr><th>A</th></tr>')
            processor.writeRow('<tr><td>1</td></tr>')
            const result = await processor.finalize()
            results.push(typeof result === 'string' ? fs.readFileSync(result) : result)
        }
        for (const file of results) {
            await bothReaders(file)
            assert.deepEqual(await rowsOf(file), [['A'], ['1']])
        }
        assert.deepEqual(fs.readdirSync(temporary), [])
        assert.deepEqual(fs.readdirSync(folder).sort(), ['convert.xlsx', 'file.xlsx', 'processor.xlsx', 'stream.xlsx'])
    })
})

test('csvToXlsx and jsonToXlsx with sheetOverflow put all sheets into one file with the password', async () => {
    const folder = newFolder()
    const csv = path.join(folder, 'csv.xlsx')
    const json = path.join(folder, 'json.xlsx')
    await csvToXlsx(Buffer.from('n\n1\n2\n3\n4\n5\n'), csv, { password: PASSWORD, maxRows: 3, sheetOverflow: 'newSheet' })
    await jsonToXlsx(Buffer.from('[{"n":1},{"n":2},{"n":3}]'), json, { password: PASSWORD, maxRows: 3, sheetOverflow: 'newSheet' })
    for (const [file, sheets] of [[csv, 3], [json, 2]] as const) {
        const workbook = await openWorkbook(file, { password: PASSWORD })
        assert.equal(workbook.sheets.length, sheets)
        await workbook.close()
        await bothReaders(fs.readFileSync(file))
    }
    assert.deepEqual(await rowsOf(csv, PASSWORD, 2), [['n'], [5]])
})

test('xlsToXlsx gives a password to the new file only with outputPassword', async () => {
    const plain = buildXls({ sheets: [{ name: 'A', records: [cell.number(0, 0, 3)] }] })
    const locked = buildEncryptedXls({ sheets: [{ name: 'A', records: [cell.number(0, 0, 3)] }] }, 'source secret', { kind: 'cryptoapi' }).file
    const folder = newFolder()
    let number = 0
    for (const [source, sourcePassword] of [[plain, undefined], [locked, 'source secret']] as const) {
        for (const outputPassword of [undefined, PASSWORD]) {
            const file = path.join(folder, `${++number}.xlsx`)
            await xlsToXlsx(source, file, { sourcePassword, outputPassword, header: false })
            const bytes = fs.readFileSync(file)
            assert.equal(bytes.toString('hex', 0, 2), outputPassword === undefined ? '504b' : 'd0cf')
            assert.deepEqual(await rowsOf(bytes, outputPassword), [[3]])
            if (outputPassword !== undefined) await bothReaders(bytes)
        }
    }
    const target = path.join(folder, 'refused.xlsx')
    await assert.rejects(xlsToXlsx(plain, target, { password: PASSWORD } as object), (error: Error) =>
        error instanceof TypeError && error.message.includes('sourcePassword') && error.message.includes('outputPassword') && !error.message.includes(PASSWORD))
    assert.ok(!fs.existsSync(target))
})

test('a filled template gets the password of createWriter only', async () => {
    const source = await sealed(await simpleTemplate())
    const template = await openTemplate(source, { password: PASSWORD })
    for (const password of [undefined, 'other password']) {
        const output = collect()
        const writer = template.createWriter(output.stream, { password })
        await writer.writeObjects([{ date: 1, item: 'a', qty: 2 }])
        await writer.end()
        const bytes = output.buffer()
        assert.equal(bytes.toString('hex', 0, 2), password === undefined ? '504b' : 'd0cf')
        const rows = await rowsOf(bytes, password)
        assert.deepEqual(rows[rows.length - 2].slice(0, 3), [1, 'a', 2])
        if (password !== undefined) await bothReaders(bytes, password)
    }
    await template.close()
    assert.deepEqual(spools(), [])
})

test('two writers at the same time do not mix their files', async () => {
    const folder = newFolder()
    const files = [path.join(folder, 'one.xlsx'), path.join(folder, 'two.xlsx')]
    const passwords = ['first password', 'second password']
    const writers = files.map((file, index) => createXlsxWriter(file, { password: passwords[index] }))
    for (let row = 0; row < 3000; row++) {
        for (let index = 0; index < 2; index++) await writers[index].writeRows([{ cells: [{ value: row * 2 + index }, { value: `writer ${index} row ${row}` }] }])
    }
    await Promise.all(writers.map(writer => writer.end()))
    for (let index = 0; index < 2; index++) {
        const rows = await rowsOf(files[index], passwords[index])
        assert.equal(rows.length, 3000)
        assert.equal(rows[2999][1], `writer ${index} row 2999`)
        await assert.rejects(rowsOf(files[index], passwords[1 - index]), (error: XlsxReadError) => error.code === 'WRONG_PASSWORD')
    }
})

class SlowWritable extends CollectingWritable {
    constructor(private readonly failAt = 0) {
        super({ highWaterMark: 1 } as object)
    }

    _write(chunk: Buffer, encoding: BufferEncoding, callback: (error?: Error | null) => void): void {
        setTimeout(() => {
            if (this.chunks.length + 1 === this.failAt) callback(new Error('the destination broke'))
            else super._write(chunk, encoding, callback)
        }, 2)
    }
}

async function writeNumbers(writer: XlsxWriter, rows = 20000): Promise<void> {
    for (let start = 0; start < rows; start += 1000) {
        const batch = []
        for (let row = start; row < start + 1000; row++) batch.push({ cells: [{ value: row }, { value: `text ${Math.imul(row, 2654435761)}` }] })
        await writer.writeRows(batch)
    }
}

test('a slow destination gets the whole file, and the first byte only at the end', async () => {
    const chunks: Buffer[] = []
    const output = new Writable({
        highWaterMark: 1,
        write(chunk, _encoding, callback) {
            chunks.push(chunk)
            setTimeout(callback, 2)
        }
    })
    const writer = createXlsxWriter(output, { password: PASSWORD })
    await writeNumbers(writer)
    assert.equal(chunks.length, 0)
    await writer.end()
    assert.equal((await rowsOf(Buffer.concat(chunks))).length, 20000)
    await bothReaders(Buffer.concat(chunks))
})

test('a destination that fails in the middle of the close stops the export', async () => {
    const tempDir = newFolder()
    const output = new SlowWritable(5)
    const writer = createXlsxWriter(output, { password: PASSWORD, tempDir })
    await writeNumbers(writer)
    await assert.rejects(writer.end(), /the destination broke/)
    assert.ok(output.destroyed)
    assert.deepEqual(fs.readdirSync(tempDir), [])
})

function oldFile(): { folder: string, target: string, tempDir: string } {
    const folder = newFolder()
    const target = path.join(folder, 'report.xlsx')
    fs.writeFileSync(target, 'old')
    return { folder, target, tempDir: newFolder() }
}

function assertOldFileAlone({ folder, target, tempDir }: { folder: string, target: string, tempDir: string }): void {
    assert.deepEqual(fs.readdirSync(folder), ['report.xlsx'])
    assert.equal(fs.readFileSync(target, 'utf8'), 'old')
    assert.deepEqual(fs.readdirSync(tempDir), [])
}

type SinkMethods = { readSpool(position: number, length: number): Promise<Buffer>, spoolBuffer(): void }
const sinkMethods = EncryptingSink.prototype as unknown as SinkMethods

async function withReplaced<T, K extends keyof T>(target: T, name: K, value: T[K], run: () => Promise<void>): Promise<void> {
    const real = target[name]
    target[name] = value
    try {
        await run()
    } finally {
        target[name] = real
    }
}

test('abort at each step keeps the old file and leaves no temporary file', async () => {
    const steps: [string, (writer: XlsxWriter) => Promise<void>][] = [
        ['before the first row', writer => writer.abort()],
        ['after rows', async writer => {
            await writeNumbers(writer)
            await writer.abort(new Error('stop'))
        }],
        ['while end waits for the key', async writer => {
            await writer.writeRows([{ cells: [{ value: 1 }] }])
            const ended = assert.rejects(writer.end())
            await new Promise(resolve => setImmediate(resolve))
            await writer.abort()
            await ended
        }]
    ]
    for (const [name, step] of steps) {
        const files = oldFile()
        await step(createXlsxWriter(files.target, { password: PASSWORD, tempDir: files.tempDir }))
        assertOldFileAlone(files)
        assert.equal(unhandled.length, 0, name)
    }

    const files = oldFile()
    const writer = createXlsxWriter(files.target, { password: PASSWORD, tempDir: files.tempDir })
    await writeNumbers(writer)
    const real = sinkMethods.readSpool
    let reads = 0
    let aborted: Promise<void> | undefined
    await withReplaced(sinkMethods, 'readSpool', function (this: unknown, position: number, length: number) {
        if (++reads === 3) aborted = writer.abort(new Error('stop in the copy'))
        return real.call(this as SinkMethods, position, length)
    }, async () => {
        await assert.rejects(writer.end(), /stop in the copy/)
    })
    await aborted
    assert.ok(reads >= 3)
    assertOldFileAlone(files)
})

test('a full disk in the spool or in the output keeps the old file', async context => {
    const full = (): never => { throw Object.assign(new Error('ENOSPC: no space left on device'), { code: 'ENOSPC' }) }

    const inSpool = oldFile()
    const writer = createXlsxWriter(inSpool.target, { password: PASSWORD, tempDir: inSpool.tempDir })
    await withReplaced(sinkMethods, 'spoolBuffer', full, async () => {
        await assert.rejects(async () => {
            await writeNumbers(writer)
            await writer.end()
        }, /ENOSPC/)
    })
    assertOldFileAlone(inSpool)

    const inRead = oldFile()
    const second = createXlsxWriter(inRead.target, { password: PASSWORD, tempDir: inRead.tempDir })
    await writeNumbers(second)
    await withReplaced(sinkMethods, 'readSpool', async () => full(), async () => {
        await assert.rejects(second.end(), /ENOSPC/)
    })
    assertOldFileAlone(inRead)

    if (isBun) {
        context.diagnostic('Bun binds fs.writev at the import, so no error can come into the output')
        return
    }
    const inOutput = oldFile()
    const third = createXlsxWriter(inOutput.target, { password: PASSWORD, tempDir: inOutput.tempDir })
    await writeNumbers(third)
    const nodeFs = require('fs') as { writev: unknown }
    await withReplaced(nodeFs, 'writev', (_descriptor: number, _chunks: unknown, done: (error: Error) => void) => {
        setImmediate(done, Object.assign(new Error('ENOSPC: no space left on device'), { code: 'ENOSPC' }))
    }, async () => {
        await assert.rejects(third.end(), /ENOSPC/)
    })
    assertOldFileAlone(inOutput)
})

test('a temporary folder that is missing fails before the output opens', () => {
    const files = oldFile()
    assert.throws(() => createXlsxWriter(files.target, { password: PASSWORD, tempDir: path.join(files.tempDir, 'missing') }), /ENOENT/)
    assertOldFileAlone(files)
})

test('an output folder that is missing leaves no spool', () => {
    const tempDir = newFolder()
    assert.throws(() => createXlsxWriter(path.join(tempDir, 'missing', 'a.xlsx'), { password: PASSWORD, tempDir }), /does not exist/)
    assert.deepEqual(fs.readdirSync(tempDir), [])
})

test('the package limit stops the export one byte past it', async () => {
    const tempDir = newFolder()
    const target = path.join(newFolder(), 'limit.xlsx')
    const write = async (): Promise<void> => {
        const writer = createXlsxWriter(target, { password: PASSWORD, tempDir })
        await writeNumbers(writer, 2000)
        await writer.end()
    }
    await write()
    const size = decryptFile(fs.readFileSync(target), PASSWORD).plain.length
    const before = fs.readFileSync(target)
    assert.equal(ENCRYPTED_LIMITS.maxPackageBytes, 2097152000)
    try {
        ENCRYPTED_LIMITS.maxPackageBytes = size - 1
        await assert.rejects(write(), (error: WorkbookLimitError) => error instanceof WorkbookLimitError && error.code === 'LIMIT')
        assert.ok(fs.readFileSync(target).equals(before))
        ENCRYPTED_LIMITS.maxPackageBytes = size
        await write()
        ENCRYPTED_LIMITS.maxPackageBytes = size + 1
        await write()
    } finally {
        ENCRYPTED_LIMITS.maxPackageBytes = 2097152000
    }
    assert.deepEqual(fs.readdirSync(tempDir), [])
})

const badPasswords: unknown[] = ['VelvetSweatshop', null, '', 5, 'x'.repeat(256), '\ud800']

test('each writer refuses a bad password with a TypeError before the output opens', async () => {
    await inTemporaryFolder(async temporary => {
        const files = oldFile()
        const template = await openTemplate(await simpleTemplate())
        const xls = buildXls({ sheets: [{ name: 'A', records: [cell.number(0, 0, 3)] }] })
        for (const value of badPasswords) {
            const password = value as string
            const writers: [string, () => unknown][] = [
                ['createXlsxWriter', () => createXlsxWriter(files.target, { password })],
                ['csvToXlsx', () => csvToXlsx(Buffer.from('a\n'), files.target, { password })],
                ['jsonToXlsx', () => jsonToXlsx(Buffer.from('[{"a":1}]'), files.target, { password })],
                ['xlsToXlsx', () => xlsToXlsx(xls, files.target, { outputPassword: password })],
                ['convert', () => convert(TABLE, files.target, { password })],
                ['convertToFile', () => convertToFile(TABLE, files.target, { password })],
                ['convertToBuffer', () => convertToBuffer(TABLE, { password })],
                ['convertStream', () => convertStream(TABLE, files.target, { password })],
                ['createStreamProcessor', () => createStreamProcessor(files.target, { password })],
                ['createWriter', () => template.createWriter(files.target, { password })]
            ]
            for (const [name, write] of writers) {
                await assert.rejects(async () => { await write() }, (error: Error) => {
                    assert.ok(error instanceof TypeError, `${name} with ${inspect(value)}: ${error}`)
                    if (typeof value === 'string' && value.length > 1) assert.ok(!error.message.includes(value), name)
                    return true
                })
            }
        }
        await template.close()
        assert.equal(fs.readFileSync(files.target, 'utf8'), 'old')
        assert.deepEqual(fs.readdirSync(files.folder), ['report.xlsx'])
        assert.deepEqual(fs.readdirSync(temporary), [])
    })
})

test('undefined is no password', async () => {
    const output = new CollectingWritable()
    const writer = createXlsxWriter(output, { password: undefined })
    await writer.writeRows([{ cells: [{ value: 1 }] }])
    await writer.end()
    assert.equal(output.bytes.toString('latin1', 0, 2), 'PK')
})

test('a password of 255 units and one of 1 unit open the file', async () => {
    for (const password of ['k', 'x'.repeat(255)]) {
        const file = await convertToBuffer(TABLE, { password })
        await bothReaders(file, password)
    }
})

test('the password is in no error, log, output or temporary file', async () => {
    const seen: string[] = []
    const encrypted: Buffer[] = []
    const tempDir = newFolder()
    const output = new CollectingWritable()
    const writer = createXlsxWriter(output, { password: PASSWORD, tempDir, logger: message => seen.push(message), maxRows: 20500 })
    await writeNumbers(writer)
    encrypted.push(...filesUnder(tempDir))
    assert.ok(encrypted.some(bytes => bytes.length > 0))
    try {
        await writeNumbers(writer, 1000)
        assert.fail('the row limit did not stop the export')
    } catch (error) {
        seen.push(inspect(error, { showHidden: true, depth: 8 }), String((error as Error).stack))
    }
    const success = new CollectingWritable()
    const second = createXlsxWriter(success, { password: PASSWORD, logger: message => seen.push(message) })
    await writeNumbers(second, 1000)
    seen.push(inspect(await second.end()))
    encrypted.push(success.bytes)
    seen.push(inspect(second, { depth: 3 }))
    const template = await openTemplate(await simpleTemplate())
    const filler = template.createWriter(new CollectingWritable(), { password: PASSWORD })
    seen.push(inspect(filler, { showHidden: true, depth: 8 }))
    await filler.abort()
    await template.close()
    for (const text of seen) assert.ok(!text.includes('Zq9 u'), text)
    // Encrypted bytes are random, so three letters can occur in them by chance. Ten cannot.
    for (const bytes of encrypted) {
        assert.ok(!bytes.includes(Buffer.from('Zq9 unique', 'utf8')))
        assert.ok(!bytes.includes(Buffer.from('Zq9 unique', 'utf16le')))
    }
})

test('a key derivation that fails gives its error at end and no unhandled rejection', async context => {
    const crypto = require('crypto') as { hash: unknown }
    const files = oldFile()
    let failed = false
    await withReplaced(crypto, 'hash', () => {
        failed = true
        throw new Error('the hash failed')
    }, async () => {
        const writer = createXlsxWriter(files.target, { password: PASSWORD, tempDir: files.tempDir })
        await new Promise(resolve => setTimeout(resolve, 20))
        if (!failed) {
            context.skip('this runtime binds the hash function at the import')
            await writer.abort()
            return
        }
        await writer.writeRows([{ cells: [{ value: 1 }] }])
        await assert.rejects(writer.end(), /the hash failed/)
    })
    assertOldFileAlone(files)
    assert.equal(unhandled.length, 0)
})

test('abort during the key derivation stops it, and a writer without end stays quiet', async () => {
    const crypto = require('crypto') as { hash: (...values: unknown[]) => unknown }
    const real = crypto.hash
    let rounds = 0
    const files = oldFile()
    await withReplaced(crypto, 'hash', (...values: unknown[]) => {
        rounds++
        return real(...values)
    }, async () => {
        const writer = createXlsxWriter(files.target, { password: PASSWORD, tempDir: files.tempDir })
        await writer.abort()
        const atAbort = rounds
        await new Promise(resolve => setTimeout(resolve, 100))
        assert.equal(rounds, atAbort)
        assert.ok(rounds < 100000)
    })
    assertOldFileAlone(files)

    const left = oldFile()
    const forgotten = createXlsxWriter(left.target, { password: PASSWORD, tempDir: left.tempDir })
    await forgotten.writeRows([{ cells: [{ value: 1 }] }])
    await new Promise(resolve => setTimeout(resolve, 500))
    assert.equal(unhandled.length, 0)
    await forgotten.abort()
    assertOldFileAlone(left)
})

test('a stream processor that fails removes its temporary files before it returns', () => {
    const files = oldFile()
    inSync(files.tempDir, () => {
        const processor = createStreamProcessor(files.target, { password: PASSWORD, maxHtmlCells: 1 })
        processor.writeHeader('<tr><th>A</th></tr>')
        assert.throws(() => processor.writeRow('<tr><td>1</td></tr>'))
        assert.deepEqual(fs.readdirSync(files.tempDir), [])
        assert.deepEqual(fs.readdirSync(files.folder), ['report.xlsx'])
    })
})

function inSync(temporary: string, run: () => void): void {
    const saved = { TMPDIR: process.env.TMPDIR, TEMP: process.env.TEMP, TMP: process.env.TMP }
    process.env.TMPDIR = process.env.TEMP = process.env.TMP = temporary
    try {
        run()
    } finally {
        for (const [name, value] of Object.entries(saved)) {
            if (value === undefined) delete process.env[name]
            else process.env[name] = value
        }
    }
}

test('the decryption of the tests can fail', async () => {
    const file = await sealed(gradientBytes(10000))
    assert.throws(() => decryptFile(file, 'wrong'), /wrong password/)
    const changed = Buffer.from(file)
    changed[file.length - 5000] ^= 1
    assert.throws(() => decryptFile(changed, PASSWORD))
})

test('addSheet refuses each password value before the sheet starts', async () => {
    for (const value of ['secret', '', null, 5]) {
        const output = new CollectingWritable()
        const writer = createXlsxWriter(output, { password: PASSWORD })
        await writer.writeRows([{ cells: [{ value: 1 }] }])
        await assert.rejects(writer.addSheet('Second', { password: value } as object), {
            name: 'TypeError', message: 'The password belongs to the workbook. Give it to createXlsxWriter. To protect this sheet from changes, use protection.password.'
        })
        assert.equal(output.chunks.length, 0)
    }
    const writer = createXlsxWriter(new CollectingWritable())
    await writer.addSheet('First', { password: undefined } as object)
    await writer.end()
    assert.deepEqual(spools(), [])
})

test('the temporary package is private to the user', { skip: process.platform === 'win32' && 'Windows has no file mode' }, async () => {
    const tempDir = newFolder()
    const writer = createXlsxWriter(new CollectingWritable(), { password: PASSWORD, tempDir })
    await writeNumbers(writer, 1000)
    const folders = fs.readdirSync(tempDir)
    assert.equal(folders.length, 1)
    const folder = path.join(tempDir, folders[0])
    assert.equal(fs.statSync(folder).mode & 0o777, 0o700)
    assert.equal(fs.statSync(path.join(folder, 'package')).mode & 0o777, 0o600)
    await writer.end()
    assert.deepEqual(fs.readdirSync(tempDir), [])
})

test('the cipher of the temporary files gives no cipher after its key is cleared', () => {
    const cipher = new SpoolCipher()
    const start = cipher.newStart()
    cipher.cipherAt(start, 0)
    cipher.clear()
    assert.throws(() => cipher.cipherAt(start, 0), /closed/)
})
