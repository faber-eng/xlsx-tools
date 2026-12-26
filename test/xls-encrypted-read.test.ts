import './support/own-temporary-folder'
import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable } from 'stream'
import { inspect } from 'util'
import { openTemplate, openWorkbook, readObjects, readRows, xlsToXlsx, xlsxToCsv } from '../index'
import { XlsxReadError } from '../src/xlsx-read-error'
import type { XlsxSource } from '../src/xlsx-reader'
import { XlsDecryptor } from '../src/xls-decryptor'
import { parseFilePass, unlockXls } from '../src/xls-encryption'
import { biffRecord, buildXls, cell, sstRecords, XlsSpec } from './support/build-xls'
import { buildEncryptedXls, EncryptedXls, filePassBody, XlsEncryptionOptions } from './support/build-encrypted-xls'
import { collect } from './support/build-template'

const PASSWORD = 'p\u00e4ss \u20ac \u{1F600}'
const FIXED = 'VelvetSweatshop'
const KINDS: [string, XlsEncryptionOptions][] = [
    ['RC4 1.1', { kind: 'rc4' }],
    ['CryptoAPI 40', { kind: 'cryptoapi', keyBits: 40 }],
    ['CryptoAPI 56', { kind: 'cryptoapi', keyBits: 56 }],
    ['CryptoAPI 128', { kind: 'cryptoapi', keyBits: 128 }]
]
const PLAIN_KINDS = [404, 405, 406, 312, 225]
const fixtures = path.join(__dirname, 'fixtures', 'read')

function plainKindRecords(): Buffer[] {
    return PLAIN_KINDS.map((id, index) => biffRecord(id, Buffer.alloc(30 + index * 7, 0x41 + index)))
}

function sheetRecords(rows: number, seed: number): Buffer[] {
    const records: Buffer[] = []
    for (let row = 0; row < rows; row++) {
        records.push(cell.number(row, 0, row + seed), cell.labelSst(row, 1, row % 5), cell.label(row, 2, `s${seed}-${row}`))
        if (row % 97 === 0) records.push(...plainKindRecords())
    }
    return records
}

function spec(rows = 200): XlsSpec {
    return {
        sheets: [
            { name: 'First', records: sheetRecords(rows, 1) },
            { name: 'Second', records: sheetRecords(Math.ceil(rows / 2), 2) },
            { name: 'Third', records: sheetRecords(7, 3) }
        ],
        sst: sstRecords(['alpha', 'beta', 'gamma \u00fc', 'delta '.repeat(300), 'epsilon'], { maxRecordBytes: 600 }),
        extraGlobals: plainKindRecords()
    }
}

const SPEC = spec()
const LARGE_SPEC = spec(4000)

async function valuesOf(source: XlsxSource, password?: string, sheet?: number): Promise<unknown[][]> {
    return (await readRows(source, { password, sheet }).toArray()).map(row => row.values)
}

async function sheetsOf(source: XlsxSource, password?: string): Promise<unknown[][][]> {
    const workbook = await openWorkbook(source, { password })
    try {
        const all: unknown[][][] = []
        for (let index = 0; index < workbook.sheets.length; index++) all.push((await workbook.rows(index).toArray()).map(row => row.values))
        return all
    } finally {
        await workbook.close()
    }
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

function file(bytes: Buffer): string {
    const target = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xls-encrypted-')), 'secret.xls')
    fs.writeFileSync(target, bytes)
    return target
}

function sources(bytes: Buffer): [string, () => XlsxSource][] {
    const target = file(bytes)
    return [['path', () => target], ['buffer', () => Buffer.from(bytes)], ['stream', () => Readable.from([bytes])]]
}

function libraryFolders(): string[] {
    return fs.readdirSync(os.tmpdir()).filter(name => /^xlsx-tools-read-[A-Za-z0-9]{6}$/.test(name))
}

test('the fixtures of Excel and LibreOffice open', async () => {
    const excel = path.join(fixtures, 'excel-password.xls')
    assert.deepEqual(await valuesOf(excel, 'secret'), [['secret']])
    assert.equal(await codeOf(() => valuesOf(excel)), 'ENCRYPTED')
    assert.equal(await codeOf(() => valuesOf(excel, 'Secret')), 'WRONG_PASSWORD')

    const structure = path.join(fixtures, 'password', 'excel-structure.xls')
    for (const password of [undefined, 'another password']) {
        assert.deepEqual(await valuesOf(structure, password), [['No password to open'], [42.5]])
    }

    const office = path.join(fixtures, 'password', 'libreoffice-password.xls')
    assert.ok((await sheetsOf(office, 'p\u00e4ss \u20ac')).flat().length > 0)
    assert.equal(await codeOf(() => valuesOf(office)), 'ENCRYPTED')
    assert.equal(await codeOf(() => valuesOf(office, 'pass')), 'WRONG_PASSWORD')
})

test('the LibreOffice fixture holds the same values as the other LibreOffice files with a password', async () => {
    const office = path.join(fixtures, 'password', 'libreoffice-password.xls')
    const modern = path.join(fixtures, 'password', 'libreoffice-password.xlsx')
    const password = 'p\u00e4ss \u20ac'
    const fromXls = await sheetsOf(office, password)
    const fromXlsx = await sheetsOf(modern, password)
    assert.equal(fromXls.length, fromXlsx.length)
    assert.deepEqual(fromXls[fromXls.length - 1], fromXlsx[fromXlsx.length - 1])
})

test('each kind of RC4 gives the rows of the plain file from each source', async () => {
    const expected = await sheetsOf(buildXls(SPEC))
    assert.equal(expected[0].length, 200)
    for (const [name, options] of KINDS) {
        const built = buildEncryptedXls(SPEC, PASSWORD, options)
        assert.ok(!built.stream.equals(built.plain))
        for (const [kind, source] of sources(built.file)) assert.deepEqual(await sheetsOf(source(), PASSWORD), expected, `${name} from a ${kind}`)
    }
    assert.deepEqual(libraryFolders(), [])
})

test('the fixed password of Excel opens both kinds, also after another password', async () => {
    const expected = await sheetsOf(buildXls(SPEC))
    for (const [name, options] of KINDS) {
        const built = buildEncryptedXls(SPEC, FIXED, options)
        for (const password of [undefined, FIXED, 'another']) assert.deepEqual(await sheetsOf(built.file, password), expected, `${name} ${password}`)
    }
})

test('small files with the Workbook stream in the mini stream or in version 4 sectors open', async () => {
    const small: XlsSpec = { sheets: [{ name: 'A', records: [cell.number(0, 0, 7), cell.label(1, 0, 'x')] }] }
    for (const [name, options] of KINDS) {
        for (const cfb of [{ minimumStreamSize: 0 }, { version: 4 as const }, { reverseSectors: true }, { interleaveSectors: true }]) {
            assert.deepEqual(await valuesOf(buildEncryptedXls(small, 'a', options, cfb).file, 'a'), [[7], ['x']], `${name} ${JSON.stringify(cfb)}`)
        }
    }
})

function decryptInBlocks(built: EncryptedXls, password: string, from: number, size: number): Buffer {
    const keys = unlockXls(parseFilePass(built.filePass), password)
    const decryptor = new XlsDecryptor(keys, built.encryptedFrom, from)
    const out = Buffer.from(built.stream.subarray(from))
    for (let at = 0; at < out.length; at += size) decryptor.decrypt(out.subarray(at, at + size))
    decryptor.clear()
    keys.clear()
    return out
}

test('blocks of any size decrypt to the plain stream, with the plain records and headers across a border of 1,024 bytes', () => {
    for (const [name, options] of KINDS) {
        const built = buildEncryptedXls(SPEC, 'a', options)
        const starts: number[] = []
        const ids = new Set<number>()
        for (let at = 0; at + 4 <= built.plain.length; at += 4 + built.plain.readUInt16LE(at + 2)) {
            starts.push(at)
            ids.add(built.plain.readUInt16LE(at))
        }
        for (const id of [...PLAIN_KINDS, 47, 133, 2057]) assert.ok(ids.has(id), `record ${id}`)
        assert.ok(starts.some(at => at >= built.encryptedFrom && at % 1024 > 1020), 'no header crosses a border')
        for (const size of [1, 7, 1023, 1024, 1025, 65536]) {
            assert.ok(decryptInBlocks(built, 'a', 0, size).equals(built.plain), `${name}, blocks of ${size}`)
        }
        for (const from of [starts[Math.floor(starts.length / 2)], starts[starts.length - 3]]) {
            assert.ok(decryptInBlocks(built, 'a', from, 7).equals(built.plain.subarray(from)), `${name}, from ${from}`)
        }
    }
})

test('a jump to each sheet in reverse order gives its rows', async () => {
    const expected = await sheetsOf(buildXls(SPEC))
    for (const [name, options] of KINDS) {
        const workbook = await openWorkbook(buildEncryptedXls(SPEC, 'a', options).file, { password: 'a' })
        for (let index = workbook.sheets.length - 1; index >= 0; index--) {
            assert.deepEqual((await workbook.rows(index).toArray()).map(row => row.values), expected[index], `${name} sheet ${index}`)
        }
        await workbook.close()
    }
})

test('two rows() loops at the same time give the same rows', async () => {
    const expected = await sheetsOf(buildXls(LARGE_SPEC))
    for (const [kind, source] of sources(buildEncryptedXls(LARGE_SPEC, 'a', { kind: 'cryptoapi' }).file)) {
        const workbook = await openWorkbook(source(), { password: 'a' })
        const read = async (sheet: number): Promise<unknown[][]> => (await workbook.rows(sheet).toArray()).map(row => row.values)
        const [first, second, other] = await Promise.all([read(0), read(0), read(1)])
        await workbook.close()
        assert.deepEqual(first, expected[0], kind)
        assert.deepEqual(second, expected[0], kind)
        assert.deepEqual(other, expected[1], kind)
    }
    assert.deepEqual(libraryFolders(), [])
})

test('the Buffer of the caller does not change', async () => {
    for (const [, options] of KINDS) {
        for (const rows of [20, 4000]) {
            const built = buildEncryptedXls(spec(rows), 'a', options)
            const buffer = Buffer.from(built.file)
            await sheetsOf(buffer, 'a')
            await sheetsOf(new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.length) as Buffer, 'a')
            assert.ok(buffer.equals(built.file))
        }
    }
})

test('close() during a loop never gives wrong rows', async () => {
    const expected = (await sheetsOf(buildXls(LARGE_SPEC)))[0]
    const bytes = buildEncryptedXls(LARGE_SPEC, 'a', { kind: 'rc4' }).file
    const target = file(bytes)
    let closed = 0
    for (const source of [() => bytes, () => target]) {
        for (const after of [0, 1, 700]) {
            for (let ticks = 0; ticks < 40; ticks++) {
                const workbook = await openWorkbook(source(), { password: 'a' })
                const rows: unknown[][] = []
                let closing: Promise<void> | undefined
                const close = async (): Promise<void> => {
                    for (let tick = 0; tick < ticks; tick++) await undefined
                    await workbook.close()
                }
                let code: string | undefined
                try {
                    if (after === 0) closing = close()
                    for await (const row of workbook.rows()) {
                        rows.push(row.values)
                        if (rows.length === after) closing = close()
                    }
                } catch (error) {
                    code = (error as XlsxReadError).code
                }
                await closing
                await workbook.close()
                const label = `after ${after}, ${ticks} ticks: ${code}`
                if (code === undefined) assert.equal(rows.length, expected.length, label)
                else assert.ok(code === 'CLOSED' || code === 'IO', label)
                if (code !== undefined) closed++
                assert.deepEqual(rows, expected.slice(0, rows.length), label)
                assert.equal(await codeOf(() => workbook.rows().toArray()), 'CLOSED', label)
            }
        }
    }
    assert.ok(closed > 0)
})

test('close() clears the key', async () => {
    const workbook = await openWorkbook(buildEncryptedXls(SPEC, 'a', { kind: 'rc4' }).file, { password: 'a' })
    const inner = (workbook as unknown as { inner: { globals: { encryption: { keys: { input: Buffer } } } } }).inner
    assert.ok(inner.globals.encryption.keys.input.some(byte => byte !== 0))
    await workbook.close()
    assert.ok(inner.globals.encryption.keys.input.every(byte => byte === 0))
})

test('a password that is not valid fails for an .xls file, and a plain file ignores the password', async () => {
    const built = buildEncryptedXls(SPEC, 'x'.repeat(255), { kind: 'rc4' })
    assert.equal((await valuesOf(built.file, 'x'.repeat(255))).length, 200)
    for (const password of ['', 'x'.repeat(256), '\ud800']) await assert.rejects(valuesOf(built.file, password), TypeError)
    assert.equal((await valuesOf(buildXls(SPEC), 'unused')).length, 200)
})

function withFilePass(body: Buffer): Buffer {
    return buildXls({ filePass: body, sheets: [{ name: 'A', records: [] }] })
}

test('a FILEPASS record with a wrong length or a value that the reader does not know', async () => {
    const legacy = filePassBody('a', { kind: 'rc4' }).body
    const modern = filePassBody('a', { kind: 'cryptoapi' }).body
    const changed = (body: Buffer, at: number, value: number, bytes = 4): Buffer => {
        const copy = Buffer.from(body)
        copy.writeUIntLE(value, at, bytes)
        return copy
    }
    const cases: [string, Buffer, string][] = []
    for (const body of [legacy, modern]) {
        for (const length of [0, 1, 5, 6, 13, body.length - 1]) cases.push([`cut to ${length}`, body.subarray(0, length), 'BAD_XLS'])
        cases.push(['one byte more', Buffer.concat([body, Buffer.alloc(1)]), 'BAD_XLS'])
    }
    cases.push(['XOR', Buffer.from('000011112222', 'hex'), 'UNSUPPORTED'])
    cases.push(['XOR with 7 bytes', Buffer.alloc(7), 'BAD_XLS'])
    cases.push(['type 2', changed(legacy, 0, 2, 2), 'BAD_XLS'])
    cases.push(['version 1.2', changed(legacy, 4, 2, 2), 'UNSUPPORTED'])
    cases.push(['version 5.2', changed(modern, 2, 5, 2), 'UNSUPPORTED'])
    cases.push(['header size 0', changed(modern, 10, 0), 'BAD_XLS'])
    cases.push(['header size 2^32-1', changed(modern, 10, 0xffffffff), 'BAD_XLS'])
    cases.push(['AES flag', changed(modern, 14, 0x24), 'UNSUPPORTED'])
    cases.push(['no CryptoAPI flag', changed(modern, 14, 0), 'UNSUPPORTED'])
    cases.push(['external flag', changed(modern, 14, 0x14), 'UNSUPPORTED'])
    cases.push(['AES algorithm', changed(modern, 22, 0x660e), 'UNSUPPORTED'])
    cases.push(['MD5 hash', changed(modern, 26, 0x8003), 'UNSUPPORTED'])
    for (const bits of [32, 41, 136, 0xffffffff]) cases.push([`key of ${bits} bits`, changed(modern, 30, bits), 'UNSUPPORTED'])
    const salt = 14 + modern.readUInt32LE(10)
    cases.push(['salt size 17', changed(modern, salt, 17), 'BAD_XLS'])
    cases.push(['hash size 19', changed(modern, salt + 36, 19), 'BAD_XLS'])
    for (const [name, body, code] of cases) assert.equal(await codeOf(() => openWorkbook(withFilePass(body), { password: 'a' })), code, name)
    assert.equal(await codeOf(() => openWorkbook(withFilePass(changed(modern, 30, 0)), { password: 'a' })), 'WRONG_PASSWORD', 'a key size of 0 means 40 bits')
    const twice = buildXls({ filePass: legacy, extraGlobals: [biffRecord(47, legacy)], sheets: [{ name: 'A', records: [] }] })
    assert.equal(await codeOf(() => openWorkbook(twice, { password: 'a' })), 'BAD_XLS')
})

test('a damaged encrypted stream ends in an XlsxReadError', async () => {
    const built = buildEncryptedXls(SPEC, 'a', { kind: 'rc4' })
    const bytes = Buffer.from(built.file)
    bytes.fill(0x55, bytes.length - 3000)
    const error = await failure(() => sheetsOf(bytes, 'a'))
    assert.ok(error instanceof XlsxReadError, String(error))
})

test('the limit of maxUncompressedBytes counts an encrypted stream', async () => {
    const built = buildEncryptedXls(SPEC, 'a', { kind: 'rc4' })
    assert.equal(await codeOf(() => readRows(built.file, { password: 'a', maxUncompressedBytes: built.stream.length - 1 }).toArray()), 'LIMIT')
})

test('a stream source keeps only the encrypted file on the disk and deletes it', async () => {
    const built = buildEncryptedXls(LARGE_SPEC, 'a', { kind: 'rc4' })
    const workbook = await openWorkbook(Readable.from([built.file]), { password: 'a' })
    const folders = libraryFolders()
    assert.equal(folders.length, 1)
    const directory = path.join(os.tmpdir(), folders[0])
    for await (const _row of workbook.rows()) break
    assert.deepEqual(fs.readdirSync(directory), ['source'])
    assert.ok(fs.readFileSync(path.join(directory, 'source')).equals(built.file))
    await workbook.close()
    assert.equal(await codeOf(() => valuesOf(Readable.from([built.file]), 'b')), 'WRONG_PASSWORD')
    assert.deepEqual(libraryFolders(), [])
})

test('the conversions and readObjects take the password, and the output is not encrypted', async () => {
    const data: XlsSpec = { sheets: [{ name: 'A', records: [cell.label(0, 0, 'name'), cell.label(1, 0, 'Ann')] }] }
    for (const [name, options] of KINDS) {
        const bytes = buildEncryptedXls(data, 'a', options).file
        assert.deepEqual(await readObjects(bytes, { password: 'a' }).toArray(), [{ name: 'Ann' }], name)
        const csv = collect()
        await xlsxToCsv(bytes, csv.stream, { password: 'a' })
        assert.equal(csv.buffer().toString(), 'name\r\nAnn\r\n', name)
        const output = collect()
        await xlsToXlsx(bytes, output.stream, { sourcePassword: 'a' })
        assert.equal(output.buffer().toString('latin1', 0, 2), 'PK', name)
        assert.deepEqual(await valuesOf(output.buffer()), [['name'], ['Ann']], name)
        assert.equal(await codeOf(() => xlsToXlsx(bytes, collect().stream)), 'ENCRYPTED', name)
        assert.equal(await codeOf(() => xlsToXlsx(bytes, collect().stream, { sourcePassword: 'b' })), 'WRONG_PASSWORD', name)
    }
    assert.equal(await codeOf(() => openTemplate(buildEncryptedXls(data, 'a', { kind: 'rc4' }).file, { password: 'a' })), 'UNSUPPORTED')
})

test('no error and no log shows the password', async () => {
    const password = 'Zq9-unique-\u00e4-password'
    const built = buildEncryptedXls(SPEC, password, { kind: 'cryptoapi' })
    const damaged = Buffer.from(built.file)
    damaged.fill(0x55, damaged.length - 3000)
    const logged: unknown[] = []
    const methods = ['log', 'info', 'warn', 'error', 'debug'] as const
    const saved = methods.map(method => console[method])
    for (const method of methods) console[method] = (...values: unknown[]) => { logged.push(values) }
    const errors: unknown[] = []
    try {
        const attempts: (() => unknown)[] = [
            () => openWorkbook(built.file, { password: password + 'x' }),
            () => sheetsOf(damaged, password),
            () => openWorkbook(built.file, { password: password.repeat(30) }),
            () => openTemplate(built.file, { password }),
            () => openWorkbook(built.file, { password, maxUncompressedBytes: 1 }),
            () => readRows(built.file, { password, sheet: 'none' }).toArray(),
            () => openWorkbook(withFilePass(Buffer.alloc(6)), { password })
        ]
        for (const attempt of attempts) errors.push(await failure(attempt))
    } finally {
        for (let index = 0; index < methods.length; index++) console[methods[index]] = saved[index]
    }
    const shown = inspect([errors, logged], { depth: 10, showHidden: true })
    assert.ok(!shown.includes('Zq9-unique'), shown)
    assert.deepEqual(libraryFolders(), [])
})
