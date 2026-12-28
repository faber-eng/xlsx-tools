import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { openTemplate, openWorkbook, readRows, XlsxReadError } from '../index'
import { ZipArchive } from '../src/zip-reader'
import { buildOds, odsTable } from './support/build-ods'
import { buildPackage, inline, MAIN_NS, rels, REL_NS } from './support/build-template'
import { damage } from './support/damage-entry'

const SHEET = 'xl/worksheets/sheet1.xml'
const STRINGS = 'xl/sharedStrings.xml'
const TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const ENTRY_BYTES = 16 * 1024 * 1024
const LONG_TEXT = 'x'.repeat(1048577)

function rowsXml(): string {
    let rows = ''
    for (let row = 2; rows.length < ENTRY_BYTES; row++) rows += `<row r="${row}"><c r="A${row}"><v>${row}</v></c></row>`
    return rows
}

function workbook(firstRow: string, strings?: string): Buffer {
    const relationships = `<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`
    const parts: Record<string, string> = {
        'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        'xl/_rels/workbook.xml.rels': rels(strings === undefined ? relationships : `${relationships}<Relationship Id="rId2" Type="${REL_NS}/sharedStrings" Target="sharedStrings.xml"/>`),
        [SHEET]: `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>${firstRow}${strings === undefined ? rowsXml() : ''}</sheetData></worksheet>`
    }
    const overrides: Record<string, string> = { [SHEET]: `${TYPE}.worksheet+xml` }
    if (strings !== undefined) {
        parts[STRINGS] = strings
        overrides[STRINGS] = `${TYPE}.sharedStrings+xml`
    }
    return buildPackage({ parts, overrides })
}

/** Runs `read`, and gives the code of its error and the bytes that the entry gave. */
async function inflated(name: string, read: () => Promise<unknown>): Promise<{ code: string, bytes: number }> {
    const chunks = ZipArchive.prototype.chunks
    let bytes = 0
    ZipArchive.prototype.chunks = async function* (entry, registry) {
        for await (const chunk of chunks.call(this, entry, registry)) {
            if (entry.name === name) bytes += chunk.length
            yield chunk
        }
    }
    try {
        await read()
        return { code: 'ok', bytes }
    } catch (error) {
        if (!(error instanceof XlsxReadError)) throw error
        return { code: error.code, bytes }
    } finally {
        ZipArchive.prototype.chunks = chunks
    }
}

const strings = `<?xml version="1.0"?><sst xmlns="${MAIN_NS}"><si><t>${LONG_TEXT}</t></si>${'<si><t>filler text</t></si>'.repeat(ENTRY_BYTES / 26)}</sst>`
const plain = workbook(`<row r="1">${inline('A1', '{{m}}')}</row>`)
const longText = workbook(`<row r="1">${inline('A1', LONG_TEXT)}</row>`)
const odsRows = `<table:table-row><table:table-cell><text:p>${LONG_TEXT}</text:p></table:table-cell></table:table-row>` +
    '<table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row>'.repeat(ENTRY_BYTES / 95)

const cases: [string, Buffer, string, (source: Buffer) => Promise<unknown>][] = [
    ['maxCells of a read', plain, SHEET, source => readRows(source, { maxCells: 3 }).toArray()],
    ['maxTextChars of a read', plain, SHEET, source => readRows(source, { maxTextChars: 1 }).toArray()],
    ['a long text in a sheet', longText, SHEET, source => readRows(source).toArray()],
    ['a long text in the shared strings', workbook('<row r="1"><c r="A1" t="s"><v>0</v></c></row>', strings), STRINGS, source => readRows(source).toArray()],
    ['a long text in a template', longText, SHEET, source => openTemplate(source)],
    ['a long sheet name in an .ods file', buildOds(odsTable('x'.repeat(100000), odsRows)), 'content.xml', source => openWorkbook(source)]
]

for (const [name, source, entry, read] of cases) {
    test(`${name}: the limit stops the read at once, also when the rest of the entry is damaged`, async () => {
        for (const file of [source, damage(source, entry, { crc: true })]) {
            const { code, bytes } = await inflated(entry, () => read(file))
            assert.equal(code, 'LIMIT')
            assert.ok(bytes > 0 && bytes < ENTRY_BYTES / 4, `${bytes} bytes of ${entry}`)
        }
    })
}

test('a long text in an .ods file: the limit stops the read of the rows at once', async () => {
    const workbook = await openWorkbook(buildOds(odsTable('Data', odsRows)))
    try {
        const { code, bytes } = await inflated('content.xml', () => workbook.rows(0).toArray())
        assert.equal(code, 'LIMIT')
        assert.ok(bytes > 0 && bytes < ENTRY_BYTES / 4, `${bytes} bytes of content.xml`)
    } finally {
        await workbook.close()
    }
})

function openFiles(): string[] {
    return fs.readdirSync('/proc/self/fd').map(fd => {
        try {
            return fs.readlinkSync(`/proc/self/fd/${fd}`)
        } catch {
            return ''
        }
    })
}

test('after a limit, the reader closes the file', async () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-limit-'))
    const file = path.join(folder, 'large.xlsx')
    try {
        fs.writeFileSync(file, plain)
        await assert.rejects(readRows(file, { maxCells: 3 }).toArray(), { code: 'LIMIT' })
        fs.writeFileSync(file, longText)
        await assert.rejects(openTemplate(file), { code: 'LIMIT' })
        if (process.platform === 'linux') assert.ok(!openFiles().includes(fs.realpathSync(file)), 'the file is still open')
        fs.unlinkSync(file)
        assert.deepEqual(fs.readdirSync(folder), [])
    } finally {
        fs.rmSync(folder, { recursive: true, force: true })
    }
})
