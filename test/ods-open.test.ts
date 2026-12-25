import { odsTemporaryFolders } from './support/own-temporary-folder'
import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable, Writable } from 'stream'
import { openWorkbook, readObjects, readRows, xlsToXlsx, xlsxToCsv, xlsxToJson } from '../index'
import { ODS_SPOOL } from '../src/ods-content'
import { XlsxReadError } from '../src/xlsx-read-error'
import type { OpenWorkbookOptions, XlsxSource } from '../src/xlsx-reader'
import { ZipArchive, ZipEntry, StreamRegistry } from '../src/zip-reader'
import { buildOds, ODS_TYPE, odsContent, odsTable } from './support/build-ods'
import { buildXlsx, patchCentralEntry, sheetXml } from './support/build-xlsx'

const row = (cells: string, attributes = ''): string => `<table:table-row${attributes}>${cells}</table:table-row>`
const cell = (content: string, attributes = ''): string => `<table:table-cell${attributes}>${content}</table:table-cell>`
const word = (text: string): string => cell(`<text:p>${text}</text:p>`, ' office:value-type="string"')
const number = (value: number, attributes = ''): string => cell(`<text:p>${value}</text:p>`, ` office:value-type="float" office:value="${value}"${attributes}`)
const date = (value: string): string => cell('<text:p>shown</text:p>', ` office:value-type="date" office:date-value="${value}"`)

const PEOPLE = row(word('name') + word('born') + word('score')) +
    row(word('Ann') + date('2020-03-04T05:06:07') + number(1.5, ' table:formula="of:=1+0.5"')) +
    row('<table:table-cell/>') +
    row(word('Bo') + date('2021-01-02') + number(2))
const HIDDEN_STYLE = '<style:style style:name="h" style:family="table"><style:table-properties table:display="false"/></style:style>'
const TABLES = odsTable('Secret', row(word('s')), ' table:style-name="h"') + odsTable('People', PEOPLE)
const FILE = buildOds('', { content: odsContent(TABLES, HIDDEN_STYLE) })
const OPEN_BYTES = ODS_TYPE.length + odsContent(TABLES, HIDDEN_STYLE).length
const ROWS = [
    [1, ['name', 'born', 'score']],
    [2, ['Ann', new Date(Date.UTC(2020, 2, 4, 5, 6, 7)), 1.5]],
    [4, ['Bo', new Date(Date.UTC(2021, 0, 2)), 2]]
]

function temporaryFile(name: string, bytes?: Buffer): string {
    const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'ods-open-')), name)
    if (bytes !== undefined) fs.writeFileSync(file, bytes)
    return file
}

function sourceFolders(): string[] {
    return fs.readdirSync(os.tmpdir()).filter(name => /^xlsx-tools-read-[^-]{6}$/.test(name))
}

function assertNoTemporaryFolders(): void {
    assert.deepEqual(sourceFolders(), [])
    assert.deepEqual(odsTemporaryFolders(), [])
}

async function collect<T>(items: AsyncIterable<T>): Promise<T[]> {
    const result: T[] = []
    for await (const item of items) result.push(item)
    return result
}

async function pairs(source: XlsxSource, options: Parameters<typeof readRows>[1] = {}): Promise<unknown[]> {
    const result: unknown[] = []
    for await (const { number: at, values } of readRows(source, { sheet: 'People', dateTimeZone: 'utc', ...options })) result.push([at, values])
    return result
}

function codeIs(code: string, message?: RegExp) {
    return (error: unknown): boolean => {
        assert.ok(error instanceof XlsxReadError, String(error))
        assert.equal(error.code, code, error.message)
        if (message !== undefined) assert.match(error.message, message)
        return true
    }
}

async function refusedByEachSource(bytes: Buffer, code: string, message: RegExp, options: OpenWorkbookOptions = {}): Promise<void> {
    for (const source of [bytes, temporaryFile('bad.ods', bytes), Readable.from([bytes])]) {
        await assert.rejects(openWorkbook(source, options), codeIs(code, message))
        assertNoTemporaryFolders()
    }
}

test('each kind of source gives the same rows', async () => {
    const padded = new Uint8Array(FILE.length + 10)
    padded.set(FILE, 5)
    const sources: XlsxSource[] = [
        FILE, padded.subarray(5, 5 + FILE.length), temporaryFile('book.ods', FILE), temporaryFile('wrong-name.xlsx', FILE),
        Readable.from([FILE.subarray(0, 1), FILE.subarray(1)])
    ]
    for (const source of sources) assert.deepEqual(await pairs(source), ROWS)
    assertNoTemporaryFolders()
})

test('the workbook gives the format, the sheets and their state', async () => {
    const workbook = await openWorkbook(Readable.from([FILE]))
    assert.equal(workbook.format, 'ods')
    assert.deepEqual(workbook.sheets, [
        { name: 'Secret', index: 0, state: 'hidden', type: 'worksheet' },
        { name: 'People', index: 1, state: 'visible', type: 'worksheet' }
    ])
    assert.equal(sourceFolders().length, 1)
    assert.deepEqual((await workbook.rows().toArray()).map(item => item.values), [['s']])
    assert.equal((await workbook.rows(1).toArray()).length, 3)
    assert.equal((await workbook.rows('People').toArray()).length, 3)
    await assert.rejects(workbook.rows('nobody').toArray(), codeIs('UNKNOWN_SHEET'))
    await assert.rejects(workbook.rows(2).toArray(), codeIs('UNKNOWN_SHEET'))
    await workbook.close()
    await workbook.close()
    assertNoTemporaryFolders()
    await assert.rejects(workbook.rows(0).toArray(), codeIs('CLOSED'))
})

const LIBREOFFICE = path.join(__dirname, 'fixtures', 'read', 'ods')

test('a file that LibreOffice wrote gives each type of value', async () => {
    const workbook = await openWorkbook(path.join(LIBREOFFICE, 'libreoffice-types.ods'))
    assert.deepEqual(workbook.sheets.map(sheet => [sheet.name, sheet.state]), [['Types', 'visible'], ['Hidden', 'hidden'], ['Second', 'visible']])
    const values = (await workbook.rows(0, { dateTimeZone: 'utc' }).toArray()).map(item => item.values)
    const dates = [
        '1900-03-01T00:00:00.000Z', '1999-12-31T00:00:00.000Z', '2026-12-25T10:30:00.000Z', '2026-12-25T23:59:59.500Z', '9999-12-31T00:00:00.000Z',
        '1899-12-31T00:00:00.000Z', '1850-01-01T00:00:00.000Z', '1899-12-30T00:00:00.000Z', '1899-12-30T12:30:15.000Z', '1900-01-01T12:00:00.000Z'
    ]
    assert.deepEqual(values, [
        [0, 0, 0], [1.5, 1.5, 1.5], [-0.002, -0.002, -0.002], [1234567890.12345, 1234567890.12345, 1234567890.12345], [1e300, 1e300, 1e300],
        ...dates.map(text => [new Date(text)]),
        [-1 / 24], [new Date('1899-12-30T00:00:00.500Z')], [new Date('1900-01-01T01:00:00.000Z')],
        [true, false], ['a   b\tc\nsecond'], [7, 7, 7], [7, 7, 7]
    ])
    assert.deepEqual((await workbook.rows('Hidden').toArray())[0].values, [42])
    assert.deepEqual((await workbook.rows('Second').toArray())[0].values, ['real'])
    await workbook.close()
})

test('a file that LibreOffice wrote keeps its spaces', async () => {
    const values = (await readRows(path.join(LIBREOFFICE, 'libreoffice-spaces.ods')).toArray()).map(item => item.values[0])
    assert.deepEqual(values, [
        'a   b', '  a  ', 'a   b', 'a   b', 'a\tb', 'a\nb', 'a\n   b', '\n  a\n', 'a\nb', 'a\tb', 'a  b c', 'a  b', '   ', 'a\u00a0\u00a0b', 'a\nb', ' a \n b '
    ])
})

test('the read options apply', async () => {
    const local = await pairs(FILE, { dateTimeZone: 'local' })
    assert.deepEqual((local[1] as [number, unknown[]])[1][1], new Date(2020, 2, 4, 5, 6, 7))
    const serial = await pairs(FILE, { dates: false })
    assert.equal(typeof (serial[1] as [number, unknown[]])[1][1], 'number')
    assert.deepEqual((await pairs(FILE, { blankRows: true }))[2], [3, []])
    assert.deepEqual(await readRows(FILE, { sheet: 1, dateTimeZone: 'utc', formulas: true }).toArray().then(rows => rows[1].values[2]), 1.5)
    await assert.rejects(pairs(FILE, { dateTimeZone: 'here' as 'utc' }), TypeError)
})

test('objects() and readObjects use the header row', async () => {
    const expected = [
        { name: 'Ann', born: new Date(Date.UTC(2020, 2, 4, 5, 6, 7)), score: 1.5 },
        { name: 'Bo', born: new Date(Date.UTC(2021, 0, 2)), score: 2 }
    ]
    assert.deepEqual(await readObjects(FILE, { sheet: 'People', dateTimeZone: 'utc' }).toArray(), expected)
    const workbook = await openWorkbook(FILE)
    assert.deepEqual(await collect(workbook.objects(1, { headerRow: 2, dates: false })).then(items => items.length), 1)
    await workbook.close()
})

test('maxCells and maxTextChars apply', async () => {
    await assert.rejects(pairs(FILE, { maxCells: 5 }), codeIs('LIMIT'))
    assert.equal((await pairs(FILE, { maxCells: 9 })).length, 3)
    await assert.rejects(pairs(FILE, { maxTextChars: 17 }), codeIs('LIMIT'))
    assert.equal((await pairs(FILE, { maxTextChars: 18 })).length, 3)
    await assert.rejects(pairs(Readable.from([FILE]), { maxCells: 1 }), codeIs('LIMIT'))
    assertNoTemporaryFolders()
})

test('maxUncompressedBytes counts the open and the rows', async () => {
    await refusedByEachSource(FILE, 'LIMIT', /maxUncompressedBytes/, { maxUncompressedBytes: OPEN_BYTES - 1 })
    await assert.rejects(pairs(FILE, { maxUncompressedBytes: OPEN_BYTES }), codeIs('LIMIT', /maxUncompressedBytes/))
    assert.equal((await pairs(FILE, { maxUncompressedBytes: OPEN_BYTES * 2 })).length, 3)
})

test('maxSourceBytes applies', async () => {
    await refusedByEachSource(FILE, 'LIMIT', /maxSourceBytes/, { maxSourceBytes: FILE.length - 1 })
    assert.equal((await pairs(FILE, { maxSourceBytes: FILE.length })).length, 3)
})

test('named errors leave no temporary folder', async () => {
    const manifest = '<m:manifest xmlns:m="urn:m"><m:file-entry m:full-path="content.xml"><m:encryption-data/></m:file-entry></m:manifest>'
    await refusedByEachSource(buildOds('', { content: Buffer.from([1, 2, 3]), stored: true, manifest }), 'ENCRYPTED', /The \.ods file is encrypted/)
    await refusedByEachSource(buildOds('', { mimetype: 'application/vnd.oasis.opendocument.text' }), 'UNSUPPORTED', /not a spreadsheet/)
    await refusedByEachSource(buildOds('', { mimetype: 'application/vnd.sun.xml.calc' }), 'UNSUPPORTED', /OpenOffice\.org 1\.x/)
    await refusedByEachSource(buildOds('', { content: null }), 'MISSING_PART', /content\.xml/)
    await refusedByEachSource(buildOds('', { content: '<a/>' }), 'BAD_XML', /root element/)
    await refusedByEachSource(patchCentralEntry(FILE, 'content.xml', 16, 4, 12345), 'BAD_ZIP', /CRC-32/)
})

test('a flat .fods file has its own message', async () => {
    const root = '<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:mimetype="application/vnd.oasis.opendocument.spreadsheet">'
    const flat = `<?xml version="1.0" encoding="UTF-8"?>\n${root}<office:body/></office:document>`
    for (const text of [flat, `\ufeff${flat}`]) await refusedByEachSource(Buffer.from(text), 'UNSUPPORTED', /flat OpenDocument file \(\.fods\)/)
    await assert.rejects(openWorkbook(Buffer.from('<document/>')), codeIs('UNSUPPORTED', /save it as \.xlsx or \.ods/))
})

test('an error in a row closes the workbook of readRows', async () => {
    const bad = buildOds(odsTable('A', row(word('a')) + row(cell('', ' office:value-type="float" office:value="x"'))))
    await assert.rejects(readRows(Readable.from([bad])).toArray(), codeIs('BAD_VALUE'))
    assertNoTemporaryFolders()
})

test('close() and a break remove the temporary files of many sheets', async () => {
    const before = ODS_SPOOL.minimumDroppedBytes
    ODS_SPOOL.minimumDroppedBytes = 0
    try {
        let tables = ''
        for (let index = 0; index < 8; index++) tables += odsTable(`S${index}`, row(number(index)))
        for (const source of [buildOds(tables), Readable.from([buildOds(tables)])]) {
            const workbook = await openWorkbook(source)
            for (let index = 7; index >= 0; index--) assert.deepEqual((await workbook.rows(index).toArray())[0].values, [index])
            assert.equal(odsTemporaryFolders().length, 1)
            await workbook.close()
            assertNoTemporaryFolders()
        }
        for await (const item of readRows(Readable.from([buildOds(tables)]), { sheet: 7 })) {
            assert.deepEqual(item.values, [7])
            break
        }
        assertNoTemporaryFolders()
    } finally {
        ODS_SPOOL.minimumDroppedBytes = before
    }
})

test('the zip is opened one time, and an .xlsx file has no new entry read', async () => {
    const open = ZipArchive.open
    const chunks = ZipArchive.prototype.chunks
    let opens = 0
    let names: string[] = []
    ZipArchive.open = source => {
        opens++
        return open.call(ZipArchive, source)
    }
    ZipArchive.prototype.chunks = function (this: ZipArchive, entry: ZipEntry, registry: StreamRegistry) {
        names.push(entry.name)
        return chunks.call(this, entry, registry)
    }
    try {
        await (await openWorkbook(FILE)).close()
        assert.equal(opens, 1)
        assert.deepEqual(names, ['mimetype', 'content.xml'])
        opens = 0
        names = []
        const xlsx = await openWorkbook(buildXlsx(sheetXml('')))
        assert.equal(xlsx.format, 'xlsx')
        await xlsx.close()
        assert.equal(opens, 1)
        assert.deepEqual(names, ['_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels'])
    } finally {
        ZipArchive.open = open
        ZipArchive.prototype.chunks = chunks
    }
})

function sink(): { stream: Writable, text: () => string } {
    const blocks: Buffer[] = []
    const stream = new Writable({
        write(block: Buffer, _encoding, callback) {
            blocks.push(block)
            callback()
        }
    })
    return { stream, text: () => Buffer.concat(blocks).toString('utf8') }
}

test('xlsxToCsv and xlsxToJson read an .ods file', async () => {
    const csv = sink()
    assert.deepEqual(await xlsxToCsv(Readable.from([FILE]), csv.stream, { sheet: 'People', dateTimeZone: 'utc', eol: '\n' }), { rows: 3, sheet: 'People' })
    assert.equal(csv.text(), 'name,born,score\nAnn,2020-03-04 05:06:07,1.5\nBo,2021-01-02,2\n')
    const json = sink()
    await xlsxToJson(FILE, json.stream, { sheet: 1, format: 'ndjson', dateTimeZone: 'utc' })
    assert.equal(json.text().split('\n')[1], '{"name":"Bo","born":"2021-01-02","score":2}')
    assertNoTemporaryFolders()
})

test('xlsToXlsx copies an .ods sheet', async () => {
    const out = temporaryFile('out.xlsx')
    await xlsToXlsx(FILE, out, { sheet: 'People', dateTimeZone: 'utc' })
    const workbook = await openWorkbook(out)
    assert.equal(workbook.sheets[0].name, 'People')
    assert.deepEqual((await workbook.rows(0, { dateTimeZone: 'utc' }).toArray()).map(item => [item.number, item.values]), ROWS)
    await workbook.close()

    const time = cell('', ' office:value-type="time" office:time-value="PT08H30M00S"')
    await xlsToXlsx(buildOds(odsTable('T', row(time))), out, { header: false, dateTimeZone: 'utc' })
    assert.deepEqual((await readRows(out).toArray())[0].values, ['1899-12-30 08:30:00'])

    await assert.rejects(xlsToXlsx(buildOds(odsTable('n'.repeat(32), row(number(1)))), out), codeIs('BAD_XML', /sheetName/))
})

function cli(args: string[], input?: Buffer): { status: number | null, stdout: string, stderr: string } {
    const root = path.join(__dirname, '..')
    const result = spawnSync(process.execPath, ['--require', require.resolve('ts-node/register/transpile-only'), path.join(root, 'cli.ts'), ...args],
        { cwd: root, input, encoding: 'utf8', timeout: 120000 })
    return { status: result.status, stdout: result.stdout, stderr: result.stderr }
}

test('the command line reads .ods and .ots files', () => {
    const file = temporaryFile('book.ods', FILE)
    assert.equal(cli(['sheets', file]).stdout, '0\tSecret\thidden\tworksheet\n1\tPeople\tvisible\tworksheet\n')
    const csv = cli(['convert', temporaryFile('book.ots', FILE), '-', '--to', 'csv', '--sheet', 'People', '--utc', '--eol', 'lf'])
    assert.equal(csv.status, 0, csv.stderr)
    assert.match(csv.stdout, /^name,born,score\nAnn,/)
    const piped = cli(['convert', '-', '-', '--from', 'ods', '--to', 'ndjson', '--sheet', '1'], FILE)
    assert.equal(piped.status, 0, piped.stderr)
    assert.equal(piped.stdout.split('\n').length, 3)
    const out = temporaryFile('out.xlsx')
    assert.equal(cli(['convert', file, out, '--sheet', 'People']).status, 0)
    assert.ok(fs.statSync(out).size > 0)
})

test('the command line does not write .ods files and refuses .fods input', () => {
    const file = temporaryFile('book.ods', FILE)
    for (const args of [['convert', file, 'out.ods'], ['convert', file, 'out.ots'], ['convert', file, '-', '--to', 'ods']]) {
        const result = cli(args)
        assert.equal(result.status, 2)
        assert.match(result.stderr, /does not write \.ods files\. Use \.xlsx, CSV or JSON/)
    }
    const flat = temporaryFile('book.fods', Buffer.from('<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>'))
    const result = cli(['convert', flat, '-', '--to', 'csv'])
    assert.equal(result.status, 1)
    assert.match(result.stderr, /flat OpenDocument file \(\.fods\).*\[UNSUPPORTED\]/)
})

test('the code for .ods files and for encrypted packages loads at the first such file, and not before', () => {
    const fixtures = path.join(__dirname, 'fixtures', 'read')
    const files = [path.join(fixtures, 'excel.xlsx'), path.join(fixtures, 'excel.xls'), path.join(fixtures, 'password', 'excel-structure.xlsx'), path.join(fixtures, 'ods', 'libreoffice-types.ods')]
    const child = spawnSync(process.execPath, [
        '-r', 'ts-node/register/transpile-only', path.join(__dirname, 'support', 'late-load-child.ts'), ...files
    ], { encoding: 'utf8', cwd: path.join(__dirname, '..'), timeout: 120000 })
    assert.equal(child.status, 0, child.stderr)
    const [start, xlsx, xls, encrypted, ods] = JSON.parse(child.stdout.trim())
    assert.deepEqual([start, xlsx, xls], [[0, 0, 0], [0, 0, 0], [0, 0, 0]])
    assert.deepEqual(encrypted, [0, 2, 1])
    assert.ok(ods[0] > 0)
})
