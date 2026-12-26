import './support/own-temporary-folder'
import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable, Writable } from 'stream'
import { inspect } from 'util'
import { zipSync, strToU8, unzipSync } from 'fflate'
import { openTemplate, openWorkbook, readObjects, readRows, xlsToXlsx, xlsxToCsv, xlsxToJson } from '../index'
import { XlsxReadError } from '../src/xlsx-read-error'
import type { XlsxSource } from '../src/xlsx-reader'
import { CompoundFile } from '../src/cfb-reader'
import { EncryptedSource } from '../src/encrypted-source'
import { BufferRandomAccess } from '../src/random-access'
import { buildAgile, buildStandard, encrypted, encryptedFile } from './support/build-encrypted'
import { buildCfb, buildXls, cell } from './support/build-xls'
import { buildXlsx, patchCentralEntry, sheetXml, sharedStringsXml } from './support/build-xlsx'
import { buildOds, odsTable } from './support/build-ods'
import { collect, fullTemplate, simpleTemplate } from './support/build-template'
import { cpuTimed } from './support/cpu-time'

const PASSWORD = 'p\u00e4ss \u20ac \u{1F600}'
const FIXED = 'VelvetSweatshop'
/** Bun runs all test files in one process, and the folders of other tests can start with the same words. */
const LIBRARY_FOLDER = /^xlsx-tools-(read|ods|text|images|drawings)-[A-Za-z0-9]{6}$/

function libraryFolders(directory = os.tmpdir()): string[] {
    return fs.readdirSync(directory).filter(name => LIBRARY_FOLDER.test(name))
}

/** Rows with text that does not compress well, so the package has more than one block of 64 KiB. */
function largeSheet(rows: number): Buffer {
    let xml = ''
    let seed = 1
    for (let row = 1; row <= rows; row++) {
        let text = ''
        for (let index = 0; index < 40; index++) {
            seed = (seed * 48271) % 2147483647
            text += String.fromCharCode(97 + seed % 26)
        }
        xml += `<row r="${row}"><c r="A${row}"><v>${row}</v></c><c r="B${row}" t="inlineStr"><is><t>${text}</t></is></c></row>`
    }
    return buildXlsx(sheetXml(xml))
}

const SMALL = buildXlsx(sheetXml('<row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2"><c r="A2"><v>5</v></c></row>'), { sharedStrings: sharedStringsXml(['name']) })
const SMALL_ROWS = [['name'], [5]]
const LARGE = largeSheet(12000)
const LARGE_FILE = encrypted(LARGE, PASSWORD, { spinCount: 100 })

let plainRows: unknown[][] | undefined

async function largeRows(): Promise<unknown[][]> {
    plainRows ??= await valuesOf(LARGE)
    return plainRows
}

async function valuesOf(source: XlsxSource, password?: string): Promise<unknown[][]> {
    return (await readRows(source, { password }).toArray()).map(row => row.values)
}

function file(bytes: Buffer, name = 'secret.xlsx'): string {
    const target = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'encrypted-read-')), name)
    fs.writeFileSync(target, bytes)
    return target
}

async function failure(run: () => unknown): Promise<XlsxReadError> {
    try {
        await run()
    } catch (error) {
        return error as XlsxReadError
    }
    assert.fail('no error')
}

async function codeOf(run: () => unknown): Promise<string> {
    return (await failure(run)).code
}

function sources(bytes: Buffer): [string, () => XlsxSource][] {
    const target = file(bytes)
    return [['path', () => target], ['buffer', () => Buffer.from(bytes)], ['stream', () => Readable.from([bytes])]]
}

test('a file of LibreOffice with standard encryption opens with its password', async () => {
    const source = path.join(__dirname, 'fixtures', 'read', 'password', 'libreoffice-password.xlsx')
    const workbook = await openWorkbook(source, { password: 'p\u00e4ss \u20ac' })
    try {
        assert.equal(workbook.format, 'xlsx')
        assert.deepEqual(workbook.sheets.map(sheet => [sheet.name, sheet.state]), [['Types', 'visible'], ['Hidden', 'hidden'], ['Second', 'visible']])
        assert.deepEqual((await workbook.rows('Second').toArray()).map(row => row.values), [['real']])
        assert.equal((await workbook.rows().toArray())[1].values[0], 1.5)
    } finally {
        await workbook.close()
    }
    assert.equal(await codeOf(() => openWorkbook(source)), 'ENCRYPTED')
    assert.equal(await codeOf(() => openWorkbook(source, { password: 'pass' })), 'WRONG_PASSWORD')
})

test('a file of Excel with agile encryption opens with its password', async () => {
    const source = path.join(__dirname, 'fixtures', 'read', 'excel-password.xlsx')
    assert.deepEqual((await valuesOf(source, 'secret'))[0], ['secret'])
    assert.equal(await codeOf(() => valuesOf(source, 'Secret')), 'WRONG_PASSWORD')
})

test('a file of Excel with a protected structure and no password to open opens without a password', async () => {
    const source = path.join(__dirname, 'fixtures', 'read', 'password', 'excel-structure.xlsx')
    for (const password of [undefined, 'another password']) {
        const rows = await readRows(source, { password }).toArray()
        assert.deepEqual(rows.map(row => row.values), [['No password to open'], [42.5]])
    }
})

test('close() between the check of a block and its use gives CLOSED and never wrong bytes', async () => {
    const plain = Buffer.alloc(200000, 7)
    const bytes = encrypted(plain, 'a', { spinCount: 1 })
    for (let ticks = 0; ticks < 40; ticks++) {
        const access = new BufferRandomAccess(bytes)
        const source = await EncryptedSource.open(access, await CompoundFile.open(access), 'a')
        const reading = source.read(0, 150000).then(data => data.equals(plain.subarray(0, 150000)) ? 'right' : 'wrong', error => error.code)
        for (let tick = 0; tick < ticks; tick++) await undefined
        await source.close()
        assert.ok(['right', 'CLOSED'].includes(await reading), `${ticks} ticks: ${await reading}`)
    }
})

test('agile and standard files open from a path, a Buffer and a stream', async () => {
    const builds: [string, Buffer][] = []
    for (const hash of ['SHA1', 'SHA256', 'SHA384', 'SHA512']) builds.push([hash, encrypted(SMALL, PASSWORD, { hash, spinCount: 100 })])
    for (const keyBits of [128, 192, 256]) {
        builds.push([`agile ${keyBits}`, encrypted(SMALL, PASSWORD, { keyBits, spinCount: 100 })])
        builds.push([`standard ${keyBits}`, encryptedFile(buildStandard(PASSWORD, { keyBits, plain: SMALL }))])
    }
    builds.push(['version 4 compound file', encrypted(SMALL, PASSWORD, { spinCount: 100 }, { version: 4 })])
    for (const [name, bytes] of builds) {
        for (const [kind, source] of sources(bytes)) assert.deepEqual(await valuesOf(source(), PASSWORD), SMALL_ROWS, `${name} from a ${kind}`)
    }
    assert.deepEqual(libraryFolders(), [])
})

test('a large package reads the same rows as the plain file, from each source', async () => {
    assert.ok(LARGE.length > 3 * 65536, String(LARGE.length))
    const standard = encryptedFile(buildStandard(PASSWORD, { plain: LARGE }))
    for (const bytes of [LARGE_FILE, standard]) {
        for (const [kind, source] of sources(bytes)) assert.deepEqual(await valuesOf(source(), PASSWORD), await largeRows(), kind)
    }
})

test('the source gives the plain bytes of any range', async () => {
    const plain = Buffer.from(Array.from({ length: 200000 }, (_, index) => (index * 31 + (index >> 9)) & 255))
    for (const bytes of [encrypted(plain, 'a', { spinCount: 1 }), encryptedFile(buildStandard('a', { plain }))]) {
        const access = new BufferRandomAccess(bytes)
        const source = await EncryptedSource.open(access, await CompoundFile.open(access), 'a')
        assert.equal(source.size, plain.length)
        const reader = await source.openReader()
        for (const [position, length] of [[0, 30], [4090, 12], [65535, 2], [65536, 65536], [1, 199999], [199999, 1], [131000, 70], [0, 0]]) {
            const expected = plain.subarray(position, position + length)
            assert.ok((await source.read(position, length)).equals(expected), `read ${position} ${length}`)
            assert.ok((await reader.read(position, length)).equals(expected), `reader ${position} ${length}`)
            const pieces: Buffer[] = []
            if (length > 0) for await (const piece of source.stream(position, position + length - 1)) pieces.push(piece as Buffer)
            assert.ok(Buffer.concat(pieces).equals(expected), `stream ${position} ${length}`)
        }
        assert.equal(await codeOf(() => source.read(199999, 2)), 'BAD_ZIP')
        assert.equal(await codeOf(() => reader.read(300000, 10)), 'BAD_ZIP')
        assert.equal(await codeOf(async () => { for await (const _ of source.stream(199990, 500000)); }), 'BAD_ZIP')
        assert.ok((await reader.read(199999, 1)).equals(plain.subarray(199999)), 'a position past the end does not break the source')
        await source.close()
        assert.equal(await codeOf(() => source.read(0, 1)), 'CLOSED')
        assert.equal(await codeOf(() => reader.read(0, 1)), 'CLOSED')
        const key = (source as unknown as { packageKey: { key: Buffer } }).packageKey.key
        assert.ok(key.every(byte => byte === 0), 'the key is cleared')
    }
})

test('streams of 4,095, 4,096 and 4,097 bytes, in the mini stream and in sectors', async () => {
    for (const streamBytes of [4095, 4096, 4097]) {
        const streams = buildAgile('a', { plain: SMALL, spinCount: 1, streamBytes })
        assert.equal(streams.pkg.length, streamBytes)
        for (const [kind, source] of sources(encryptedFile(streams))) assert.deepEqual(await valuesOf(source(), 'a'), SMALL_ROWS, `${streamBytes} from a ${kind}`)
        const changed = Buffer.from(streams.pkg)
        changed[streamBytes - 1] ^= 1
        assert.equal(await codeOf(() => valuesOf(encryptedFile({ info: streams.info, pkg: changed }), 'a')), 'BAD_ZIP', String(streamBytes))
    }
})

test('sectors in jumping order and in reverse order give the same rows', async () => {
    for (const options of [{ interleaveSectors: true }, { reverseSectors: true }, { interleaveSectors: true, version: 4 as const }]) {
        const bytes = encrypted(LARGE, 'a', { spinCount: 1 }, options)
        for (const [kind, source] of sources(bytes)) assert.deepEqual(await valuesOf(source(), 'a'), await largeRows(), `${JSON.stringify(options)} from a ${kind}`)
    }
    const access = new BufferRandomAccess(encrypted(LARGE, 'a', { spinCount: 1 }, { interleaveSectors: true }))
    const source = await EncryptedSource.open(access, await CompoundFile.open(access), 'a')
    assert.equal((source as unknown as { bytes: object }).bytes.constructor.name, 'SectorList')
    await source.close()
})

test('a compound file with a chain that ends too early or a stream that is larger than the file is refused', async () => {
    const bytes = encrypted(LARGE, 'a', { spinCount: 1 })
    assert.equal(await codeOf(() => valuesOf(bytes.subarray(0, bytes.length - 5000), 'a')), 'BAD_XLS')
    for (const name of ['EncryptionInfo', 'EncryptedPackage']) {
        const streams = [{ name, data: Buffer.alloc(8000) }]
        assert.equal(await codeOf(() => openWorkbook(buildCfb(streams), { password: 'a' })), 'BAD_ZIP', `${name} alone`)
    }
    const streams = buildAgile('a', { plain: SMALL, spinCount: 1 })
    const huge = Buffer.concat([streams.info, Buffer.alloc(65537 - streams.info.length, 32)])
    assert.equal(await codeOf(() => openWorkbook(encryptedFile({ info: huge, pkg: streams.pkg }), { password: 'a' })), 'LIMIT')
})

test('no password, a wrong password and the fixed password of Excel', async () => {
    for (const bytes of [encrypted(SMALL, 'right', { spinCount: 100 }), encryptedFile(buildStandard('right', { plain: SMALL }))]) {
        for (const [kind, source] of sources(bytes)) {
            const none = await failure(() => valuesOf(source()))
            assert.equal(none.code, 'ENCRYPTED', kind)
            assert.equal(none.message, 'The file has a password. Give it with the option "password".')
            const wrong = await failure(() => valuesOf(source(), 'wrong'))
            assert.equal(wrong.code, 'WRONG_PASSWORD', kind)
            assert.equal(wrong.message, 'The password is wrong.')
        }
    }
    for (const bytes of [encrypted(SMALL, FIXED, { spinCount: 100000, hash: 'SHA1' }), encryptedFile(buildStandard(FIXED, { plain: SMALL }))]) {
        assert.deepEqual(await valuesOf(bytes), SMALL_ROWS)
        assert.deepEqual(await valuesOf(bytes, 'another'), SMALL_ROWS)
    }
    assert.deepEqual(libraryFolders(), [])
})

test('a password of 255 units works, and a password that is not valid fails before the source is read', async () => {
    const longest = 'x'.repeat(255)
    assert.deepEqual(await valuesOf(encrypted(SMALL, longest, { spinCount: 10 }), longest), SMALL_ROWS)
    for (const password of ['', 'x'.repeat(256), '\ud800', 5 as unknown as string, null as unknown as string]) {
        let reads = 0
        const stream = new Readable({ read() { reads++; this.push(null) } })
        const openers: (() => unknown)[] = [
            () => openWorkbook(stream, { password }),
            () => openTemplate(stream, { password }),
            () => readRows(stream, { password }).toArray(),
            () => readObjects(stream, { password }).toArray(),
            () => xlsxToCsv(stream, collect().stream, { password }),
            () => xlsxToJson(stream, collect().stream, { password }),
            () => xlsToXlsx(stream, collect().stream, { sourcePassword: password }),
            () => openWorkbook(path.join(os.tmpdir(), 'no-such-file.xlsx'), { password })
        ]
        for (const open of openers) await assert.rejects(async () => open(), TypeError)
        assert.equal(reads, 0)
        assert.equal(stream.readableDidRead, false)
    }
    assert.deepEqual(libraryFolders(), [])
})

test('a file without encryption ignores the password', async () => {
    for (const [kind, source] of sources(SMALL)) assert.deepEqual(await valuesOf(source(), 'unused'), SMALL_ROWS, kind)
    assert.deepEqual(await valuesOf(buildXls({ sheets: [{ name: 'A', records: [cell.number(0, 0, 7)] }] }), 'unused'), [[7]])
    assert.deepEqual(await valuesOf(Buffer.from('a\tb\n'), 'unused'), [['a', 'b']])
})

test('a change of one byte in any part of an agile file gives no row', async () => {
    const streams = buildAgile('a', { plain: LARGE, spinCount: 1 })
    const length = streams.pkg.length
    for (const at of [0, 7, 8, 9, 4103, 4104, 65543, 65544, Math.floor(length / 2), length - 17, length - 1]) {
        const pkg = Buffer.from(streams.pkg)
        pkg[at] ^= 1
        let rows = 0
        const error = await failure(async () => {
            for await (const _row of readRows(encryptedFile({ info: streams.info, pkg }), { password: 'a' })) rows++
        })
        assert.equal(error.code, 'BAD_ZIP', `byte ${at}: ${error.message}`)
        assert.equal(rows, 0)
    }
    assert.equal(await codeOf(() => valuesOf(encryptedFile({ info: streams.info, pkg: streams.pkg.subarray(0, length - 16) }), 'a')), 'BAD_ZIP')
    const xml = streams.info.toString('latin1')
    for (const name of ['encryptedHmacKey', 'encryptedHmacValue', 'encryptedKeyValue']) {
        const at = xml.indexOf(`${name}="`) + name.length + 2
        const info = Buffer.from(streams.info)
        info[at] = info[at] === 65 ? 66 : 65
        assert.equal(await codeOf(() => valuesOf(encryptedFile({ info, pkg: streams.pkg }), 'a')), 'BAD_ZIP', name)
    }
})

async function readAcrossChange(source: XlsxSource, change: () => void): Promise<{ rows: unknown[][], code: string | undefined }> {
    const workbook = await openWorkbook(source, { password: PASSWORD })
    change()
    const rows: unknown[][] = []
    try {
        for await (const row of workbook.rows()) rows.push(row.values)
        return { rows, code: undefined }
    } catch (error) {
        return { rows, code: (error as XlsxReadError).code }
    } finally {
        await workbook.close()
    }
}

function assertOldRowsOrDamage(result: { rows: unknown[][], code: string | undefined }, expected: unknown[][]): void {
    assert.deepEqual(result.rows, expected.slice(0, result.rows.length))
    if (result.code === undefined) assert.equal(result.rows.length, expected.length)
    else assert.equal(result.code, 'BAD_ZIP')
}

test('a Buffer that the caller changes after the open gives no new row', async () => {
    const buffer = Buffer.from(LARGE_FILE)
    const result = await readAcrossChange(buffer, () => {
        for (let at = buffer.length >> 1; at < buffer.length; at += 1000) buffer[at] ^= 1
    })
    assert.equal(result.code, 'BAD_ZIP')
    assertOldRowsOrDamage(result, await largeRows())
})

test('a file that another program changes or cuts after the open gives no new row', async () => {
    for (const change of ['overwrite', 'cut']) {
        const target = file(LARGE_FILE)
        const result = await readAcrossChange(target, () => {
            if (change === 'cut') {
                fs.truncateSync(target, LARGE_FILE.length >> 1)
            } else {
                const bytes = Buffer.from(LARGE_FILE)
                for (let at = bytes.length >> 1; at < bytes.length; at += 1000) bytes[at] ^= 1
                fs.writeFileSync(target, bytes)
            }
        })
        assert.equal(result.code, 'BAD_ZIP', change)
        assertOldRowsOrDamage(result, await largeRows())
    }
})

test('a file that is replaced by a rename after the open still gives the old rows', async () => {
    const target = file(LARGE_FILE)
    const other = file(encrypted(SMALL, PASSWORD, { spinCount: 1 }), 'other.xlsx')
    const result = await readAcrossChange(target, () => {
        fs.renameSync(target, `${target}.old`)
        fs.renameSync(other, target)
    })
    assert.deepEqual(result, { rows: await largeRows(), code: undefined })
})

test('two rows() loops at the same time give the same rows', async () => {
    for (const [kind, source] of sources(LARGE_FILE)) {
        const workbook = await openWorkbook(source(), { password: PASSWORD })
        const read = async (): Promise<unknown[][]> => (await workbook.rows().toArray()).map(row => row.values)
        const [first, second] = await Promise.all([read(), read()])
        await workbook.close()
        assert.deepEqual(first, await largeRows(), kind)
        assert.deepEqual(second, await largeRows(), kind)
    }
    assert.deepEqual(libraryFolders(), [])
})

test('close() during a loop stops it with CLOSED and removes the temporary file', async () => {
    for (const [kind, source] of sources(LARGE_FILE)) {
        const workbook = await openWorkbook(source(), { password: PASSWORD })
        let rows = 0
        let closing: Promise<void> | undefined
        const error = await failure(async () => {
            for await (const _row of workbook.rows()) {
                if (++rows === 10) closing = workbook.close()
            }
        })
        await closing
        await workbook.close()
        assert.equal(error.code, 'CLOSED', `${kind}: ${error.message}`)
        assert.equal(await codeOf(() => workbook.rows().toArray()), 'CLOSED', kind)
        assert.deepEqual(libraryFolders(), [], kind)
    }
})

test('a stream source keeps only encrypted bytes on the disk, and a break, an error and return() delete them', async () => {
    const workbook = await openWorkbook(Readable.from([LARGE_FILE]), { password: PASSWORD })
    const folders = libraryFolders()
    assert.equal(folders.length, 1)
    const directory = path.join(os.tmpdir(), folders[0])
    for await (const _row of workbook.rows()) break
    assert.deepEqual(fs.readdirSync(directory), ['source'])
    assert.ok(fs.readFileSync(path.join(directory, 'source')).equals(LARGE_FILE))
    await workbook.close()
    assert.deepEqual(libraryFolders(), [])

    for await (const _row of readRows(Readable.from([LARGE_FILE]), { password: PASSWORD })) break
    assert.deepEqual(libraryFolders(), [])
    const iterator = readRows(Readable.from([LARGE_FILE]), { password: PASSWORD })[Symbol.asyncIterator]()
    const first = iterator.next()
    const stopped = iterator.return?.()
    await first
    await stopped
    assert.deepEqual(libraryFolders(), [])
    const changed = Buffer.from(LARGE_FILE)
    changed[changed.length - 700] ^= 1
    assert.equal(await codeOf(() => valuesOf(Readable.from([changed]), PASSWORD)), 'BAD_ZIP')
    assert.deepEqual(libraryFolders(), [])
    const failing = new Readable({ read() { this.destroy(new Error('gone')) } })
    assert.equal(await codeOf(() => valuesOf(failing, PASSWORD)), 'IO')
    assert.deepEqual(libraryFolders(), [])
})

test('reading and filling work with a temporary folder that is missing, not a folder or read-only, and put nothing there', async () => {
    const template = encrypted(await simpleTemplate(), 'a', { spinCount: 1 })
    const reading = file(LARGE_FILE)
    const templatePath = file(template, 'template.xlsx')
    const base = fs.mkdtempSync(path.join(os.tmpdir(), 'encrypted-read-'))
    const empty = fs.mkdtempSync(path.join(base, 'empty-'))
    const readOnly = fs.mkdtempSync(path.join(base, 'read-only-'))
    fs.chmodSync(readOnly, 0o500)
    fs.writeFileSync(path.join(base, 'a-file'), '')
    const saved = ['TMPDIR', 'TEMP', 'TMP'].map(name => [name, process.env[name]] as const)
    const expected = await largeRows()
    try {
        for (const folder of [empty, readOnly, path.join(base, 'missing'), path.join(base, 'a-file')]) {
            for (const [name] of saved) process.env[name] = folder
            assert.deepEqual(await valuesOf(reading, PASSWORD), expected)
            assert.deepEqual(await valuesOf(Buffer.from(LARGE_FILE), PASSWORD), expected)
            for (const source of [templatePath, template]) {
                const opened = await openTemplate(source, { password: 'a' })
                const target = collect()
                const writer = opened.createWriter(target.stream)
                await writer.writeObjects([{ item: 'Ann', qty: 1 }])
                await writer.end()
                await opened.close()
                assert.ok(target.buffer().length > 0)
            }
        }
    } finally {
        for (const [name, value] of saved) process.env[name] = value
        fs.chmodSync(readOnly, 0o700)
    }
    assert.deepEqual(fs.readdirSync(empty), [])
    assert.deepEqual(fs.readdirSync(readOnly), [])
    assert.ok(!fs.existsSync(path.join(base, 'missing')))
})

async function filled(source: XlsxSource, password: string | undefined, fill: (template: Awaited<ReturnType<typeof openTemplate>>, output: Writable) => Promise<void>): Promise<Buffer> {
    const template = await openTemplate(source, { password })
    const target = collect()
    try {
        await fill(template, target.stream)
    } finally {
        await template.close()
    }
    return target.buffer()
}

test('a template with a password fills like the plain template, and the output is not encrypted', async () => {
    const plain = fullTemplate()
    const locked = encrypted(plain, PASSWORD, { spinCount: 100 })
    const fill = async (template: Awaited<ReturnType<typeof openTemplate>>, output: Writable): Promise<void> => {
        const writer = template.createWriter(output, { values: { customer: 'May' } })
        await writer.writeObjects([{ item: 'Ann', qty: 2 }, { item: 'Bo', qty: 1 }])
        await writer.end()
    }
    const expected = await filled(plain, undefined, fill)
    for (const [kind, source] of sources(locked)) {
        const output = await filled(source(), PASSWORD, fill)
        assert.equal(output.toString('latin1', 0, 2), 'PK', kind)
        assert.deepEqual(await valuesOf(output), await valuesOf(expected), kind)
    }
    assert.equal(await codeOf(() => openTemplate(locked)), 'ENCRYPTED')
    assert.equal(await codeOf(() => openTemplate(locked, { password: 'no' })), 'WRONG_PASSWORD')
    assert.equal(await codeOf(() => openTemplate(locked, { password: PASSWORD, maxSourceBytes: 100 })), 'LIMIT')
    assert.equal(await codeOf(() => openTemplate(locked, { password: PASSWORD, maxUncompressedBytes: 100 })), 'LIMIT')
    assert.equal(await codeOf(() => openTemplate(buildXls({ sheets: [{ name: 'A', records: [] }] }), { password: 'a' })), 'UNSUPPORTED')
    assert.equal(await codeOf(() => openTemplate(encrypted(Buffer.alloc(100, 1), 'a', { spinCount: 1 }), { password: 'a' })), 'NOT_ZIP')
    const closed = await openTemplate(locked, { password: PASSWORD })
    await closed.close()
    assert.equal(await codeOf(() => closed.createWriter(collect().stream)), 'CLOSED')
    assert.deepEqual(libraryFolders(), [])
})

test('close() of a template during a fill stops the writer', async () => {
    const template = await openTemplate(encrypted(await simpleTemplate(), 'a', { spinCount: 1 }), { password: 'a' })
    const writer = template.createWriter(collect().stream)
    await writer.writeObjects([{ item: 'Ann', qty: 1 }])
    await template.close()
    assert.equal(await codeOf(async () => {
        await writer.writeObjects([{ item: 'Bo', qty: 2 }])
        await writer.end()
    }), 'CLOSED')
})

test('a template with 20,000 small entries opens and fills in limited processor time', async () => {
    const parts = unzipSync(await simpleTemplate())
    for (let index = Object.keys(parts).length; index < 20000; index++) parts[`customXml/item${index}.xml`] = strToU8('<a/>')
    const plain = Buffer.from(zipSync(parts, { level: 0 }))
    const fill = async (template: Awaited<ReturnType<typeof openTemplate>>, output: Writable): Promise<void> => {
        const writer = template.createWriter(output)
        await writer.writeObjects([{ item: 'Ann', qty: 1 }])
        await writer.end()
    }
    const locked = file(encrypted(plain, 'a', { spinCount: 1 }))
    const unlocked = file(plain)
    const before = await cpuTimed(() => filled(unlocked, undefined, fill))
    const after = await cpuTimed(() => filled(locked, 'a', fill))
    assert.equal(after.result.length, before.result.length)
    assert.ok(after.milliseconds < before.milliseconds * 3 + 3000, `${after.milliseconds} ms against ${before.milliseconds} ms`)
})

test('an encrypted package in an encrypted package is not opened', async () => {
    const nested = encrypted(encrypted(SMALL, 'a', { spinCount: 1 }), 'a', { spinCount: 1 })
    assert.equal(await codeOf(() => openWorkbook(nested, { password: 'a' })), 'NOT_ZIP')
})

test('an encrypted .ods file is refused before the .ods reader can write a temporary file', async () => {
    let tables = ''
    for (let index = 0; index < 500; index++) tables += odsTable(`S${index}`)
    const bytes = encrypted(buildOds(tables), 'a', { spinCount: 1 })
    for (const [kind, source] of sources(bytes)) {
        const error = await failure(() => openWorkbook(source(), { password: 'a' }))
        assert.equal(error.code, 'UNSUPPORTED', kind)
        assert.match(error.message, /holds an \.ods file/)
        assert.deepEqual(libraryFolders(), [], kind)
    }
})

test('the limits of the zip reader count the decrypted package', async () => {
    const bomb = buildXlsx(sheetXml('<row r="1"><c r="A1"><v>1</v></c></row>' + '<a></a>'.repeat(700000)))
    const bytes = encrypted(bomb, 'a', { spinCount: 1 })
    assert.equal(await codeOf(() => readRows(bytes, { password: 'a', maxUncompressedBytes: 100000 }).toArray()), 'LIMIT')
    assert.equal(await codeOf(() => readRows(bytes, { password: 'a', maxSourceBytes: bytes.length - 1 }).toArray()), 'LIMIT')
    assert.deepEqual(await readRows(bytes, { password: 'a', maxSourceBytes: bytes.length }).toArray(), [{ number: 1, values: [1] }])
    assert.equal(await codeOf(() => readRows(Readable.from([bytes]), { password: 'a', maxSourceBytes: 100 }).toArray()), 'LIMIT')
    assert.deepEqual(libraryFolders(), [])
})

test('an encrypted zip entry and an encrypted .ods file do not promise the option', async () => {
    const entry = patchCentralEntry(SMALL, 'xl/workbook.xml', 8, 2, 1)
    const ods = buildOds('', { content: null, extraParts: { 'encrypted-package': 'x' } })
    for (const source of [entry, encrypted(entry, 'a', { spinCount: 1 }), ods]) {
        const error = await failure(() => openWorkbook(source, { password: 'a' }))
        assert.equal(error.code, 'ENCRYPTED')
        assert.match(error.message, /with or without a password/)
    }
})

test('the conversions and readObjects take the password', async () => {
    const plain = buildXlsx(sheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>name</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Ann</t></is></c></row>'))
    const bytes = encrypted(plain, 'a', { spinCount: 1 })
    assert.deepEqual(await readObjects(bytes, { password: 'a' }).toArray(), [{ name: 'Ann' }])
    const csv = collect()
    await xlsxToCsv(bytes, csv.stream, { password: 'a' })
    assert.equal(csv.buffer().toString(), 'name\r\nAnn\r\n')
    const json = collect()
    await xlsxToJson(bytes, json.stream, { password: 'a' })
    assert.deepEqual(JSON.parse(json.buffer().toString()), [{ name: 'Ann' }])
    const output = collect()
    await xlsToXlsx(bytes, output.stream, { sourcePassword: 'a' })
    assert.equal(output.buffer().toString('latin1', 0, 2), 'PK')
    assert.deepEqual(await valuesOf(output.buffer()), [['name'], ['Ann']])
    assert.equal(await codeOf(() => xlsxToCsv(bytes, collect().stream)), 'ENCRYPTED')
})

test('xlsToXlsx refuses the option password, which could mean the source or the output', async () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'encrypted-read-'))
    try {
        const output = path.join(folder, 'output.xlsx')
        const locked = encrypted(SMALL, 'a', { spinCount: 1 })
        for (const password of ['a', '', null]) {
            for (const source of [SMALL, locked]) {
                await assert.rejects(xlsToXlsx(source, output, { password } as object), error => {
                    assert.ok(error instanceof TypeError)
                    assert.match(error.message, /"sourcePassword"/)
                    return true
                })
            }
        }
        await assert.rejects(xlsToXlsx(SMALL, output, { sourcePassword: '' }), /sourcePassword must be a string/)
        const error = await failure(() => xlsToXlsx(locked, output))
        assert.equal(error.code, 'ENCRYPTED')
        assert.match(error.message, /option "sourcePassword"/)
        assert.deepEqual(fs.readdirSync(folder), [])
    } finally {
        fs.rmSync(folder, { recursive: true, force: true })
    }
})

test('no error and no log shows the password', async () => {
    const password = 'Zq9-unique-\u00e4-password'
    const streams = buildAgile(password, { plain: SMALL, spinCount: 1 })
    const damaged = Buffer.from(streams.pkg)
    damaged[20] ^= 1
    const good = encryptedFile(streams)
    const logged: unknown[] = []
    const methods = ['log', 'info', 'warn', 'error', 'debug'] as const
    const saved = methods.map(method => console[method])
    for (const method of methods) console[method] = (...values: unknown[]) => { logged.push(values) }
    const errors: unknown[] = []
    try {
        const attempts: (() => unknown)[] = [
            () => openWorkbook(good, { password: password + 'x' }),
            () => openWorkbook(encryptedFile({ info: streams.info, pkg: damaged }), { password }),
            () => openWorkbook(good, { password: password.repeat(30) }),
            () => openWorkbook(encrypted(Buffer.alloc(100), password, { spinCount: 1 }), { password }),
            () => openTemplate(good, { password }),
            () => openWorkbook(good, { password, maxUncompressedBytes: 1 }),
            () => readRows(good, { password, sheet: 'none' }).toArray()
        ]
        for (const attempt of attempts) errors.push(await failure(attempt))
    } finally {
        for (let index = 0; index < methods.length; index++) console[methods[index]] = saved[index]
    }
    const shown = inspect([errors, logged], { depth: 10, showHidden: true })
    assert.ok(!shown.includes('Zq9-unique'), shown)
    assert.deepEqual(libraryFolders(), [])
})
