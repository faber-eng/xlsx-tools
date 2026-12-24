import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { findOdsContent, OdsContent, readOdsIndex } from '../src/ods-package'
import { XlsxReadError } from '../src/xlsx-read-error'
import { BufferByteSource, StreamRegistry, ZipArchive } from '../src/zip-reader'
import { buildOds, ODS_DECLARATIONS, ODS_TYPE, odsContent, odsTable } from './support/build-ods'
import { buildXlsx, patchCentralEntry, sheetXml } from './support/build-xlsx'

async function index(file: Buffer, budget?: number): Promise<OdsContent | undefined> {
    const registry: StreamRegistry = { streams: new Set(), closed: false }
    const archive = await ZipArchive.open(new BufferByteSource(file))
    if (budget !== undefined) archive.limitInflatedBytes(budget)
    const entry = await findOdsContent(archive, registry)
    const content = entry === undefined ? undefined : await readOdsIndex(archive, entry, registry)
    assert.equal(registry.streams.size, 0)
    return content
}

async function sheetsOf(file: Buffer): Promise<string[]> {
    const content = await index(file)
    assert.ok(content !== undefined)
    const names: string[] = []
    for (const sheet of content.sheets) names.push(sheet.state === 'visible' ? sheet.name : `${sheet.name} (${sheet.state})`)
    return names
}

async function refused(file: Buffer, code: string, message: RegExp): Promise<void> {
    await assert.rejects(index(file), error => {
        assert.ok(error instanceof XlsxReadError, String(error))
        assert.equal(error.code, code, error.message)
        assert.match(error.message, message)
        return true
    })
}

test('the media type and the parts decide the format', async () => {
    const tables = odsTable('A')
    assert.deepEqual(await sheetsOf(buildOds(tables)), ['A'])
    assert.deepEqual(await sheetsOf(buildOds(tables, { mimetype: `\ufeff ${ODS_TYPE.toUpperCase()}\r\n` })), ['A'])
    assert.deepEqual(await sheetsOf(buildOds(tables, { mimetype: `${ODS_TYPE}-template` })), ['A'])
    assert.deepEqual(await sheetsOf(buildOds(tables, { mimetype: 'application/x-vnd.oasis.opendocument.spreadsheet' })), ['A'])
    assert.deepEqual(await sheetsOf(buildOds(tables, { mimetype: null, manifest: null })), ['A'])
    assert.deepEqual(await sheetsOf(buildOds(tables, { mimetype: 'x'.repeat(1025) })), ['A'])
    assert.deepEqual(await sheetsOf(buildOds(tables, { stored: true })), ['A'])
})

test('an .xlsx file is not OpenDocument, also with a bad extra entry', async () => {
    const plain = buildXlsx(sheetXml(''))
    assert.equal(await index(plain), undefined)
    const extra = buildXlsx(sheetXml(''), { extraParts: { mimetype: 'some text', 'content.xml': '<a/>' } })
    assert.equal(await index(extra), undefined)
    assert.equal(await index(patchCentralEntry(extra, 'mimetype', 16, 4, 12345)), undefined)
    assert.equal(await index(patchCentralEntry(extra, 'mimetype', 10, 2, 99)), undefined)
    assert.equal(await index(patchCentralEntry(extra, 'mimetype', 8, 2, 1)), undefined)
    assert.equal(await index(buildOds('', { mimetype: null, content: null })), undefined)
})

test('other OpenDocument types and old files have their own message', async () => {
    await refused(buildOds('', { mimetype: 'application/vnd.oasis.opendocument.text' }), 'UNSUPPORTED', /of the type "application\/vnd\.oasis\.opendocument\.text", not a spreadsheet/)
    await refused(buildOds('', { mimetype: 'application/vnd.sun.xml.calc' }), 'UNSUPPORTED', /OpenOffice\.org 1\.x file/)
    const text = odsContent('').replace(/office:spreadsheet/g, 'office:text')
    await refused(buildOds('', { mimetype: null, content: text }), 'UNSUPPORTED', /of the type "text", not a spreadsheet/)
    await refused(buildOds('', { content: null }), 'MISSING_PART', /has no content\.xml part/)
})

test('encrypted files fail with ENCRYPTED', async () => {
    const manifest = (path: string): string => `<m:manifest xmlns:m="urn:m"><m:file-entry m:full-path="styles.xml"><m:encryption-data/></m:file-entry>` +
        `<m:file-entry m:full-path="${path}"><m:encryption-data/></m:file-entry></m:manifest>`
    const noise = Buffer.from([1, 2, 3, 60, 0, 255])
    for (const mimetype of [undefined, null]) {
        await refused(buildOds('', { mimetype, content: noise, stored: true, manifest: manifest('content.xml') }), 'ENCRYPTED', /The \.ods file is encrypted/)
    }
    await refused(buildOds('', { content: noise, stored: true, manifest: manifest('other.xml') }), 'BAD_XML', /NUL character/)
    await refused(buildOds('', { content: null, extraParts: { 'encrypted-package': 'x' } }), 'ENCRYPTED', /The \.ods file is encrypted/)
    await refused(patchCentralEntry(buildOds(odsTable('A')), 'content.xml', 8, 2, 1), 'ENCRYPTED', /The \.ods file is encrypted/)
})

test('a bad manifest gives no information', async () => {
    for (const manifest of ['<!DOCTYPE manifest><a/>', '<a', '']) {
        assert.deepEqual(await sheetsOf(buildOds(odsTable('A'), { stored: true, manifest })), ['A'])
    }
})

test('the encoding must be UTF-8', async () => {
    const content = odsContent(odsTable('Größe 日本'))
    const without = content.substring(content.indexOf('?>') + 2)
    const files: (string | Buffer)[] = [
        content, `\ufeff${content}`, `\ufeff${without}`, without,
        content.replace('"UTF-8"', "'utf-8'"), content.replace('UTF-8', 'US-ASCII'), content.replace('encoding=', 'encoding = ')
    ]
    for (const file of files) assert.deepEqual(await sheetsOf(buildOds('', { content: Buffer.from(file) })), ['Größe 日本'])
    await refused(buildOds('', { content: content.replace('UTF-8', 'ISO-8859-1') }), 'UNSUPPORTED', /uses the encoding "ISO-8859-1"/)
    await refused(buildOds('', { content: Buffer.from(`\ufeff${content}`, 'utf16le') }), 'UNSUPPORTED', /uses the encoding "UTF-16"/)
})

test('the offsets of a sheet are byte offsets, also after a byte order mark', async () => {
    for (const mark of ['', '\ufeff']) {
        const second = odsTable('é', '<table:table-row/>')
        const bytes = Buffer.from(mark + odsContent(odsTable('日本') + second))
        const content = await index(buildOds('', { content: bytes }))
        const sheet = (content as OdsContent).sheets[1]
        assert.equal(bytes.toString('utf8', sheet.start, sheet.end), second)
        assert.equal((content as OdsContent).scope?.depth, 3)
    }
})

test('only the direct tables of the spreadsheet are sheets', async () => {
    const nested = '<table:table-row><table:table-cell><table:table table:name="inner"/></table:table-cell></table:table-row>'
    const tables = '<table:tracked-changes><table:table table:name="old"/></table:tracked-changes><table:calculation-settings/>' +
        odsTable('A', nested) + odsTable("'file:///C:/data/book.ods'#Sheet1") + '<table:table/>' + odsTable("'not a link'#x") + odsTable('#') +
        '<draw:table table:name="shape"/><table:dde-links><table:dde-link><table:table table:name="dde"/></table:dde-link></table:dde-links>'
    assert.deepEqual(await sheetsOf(buildOds(tables)), ['A', 'Sheet2', "'not a link'#x", '#'])
    assert.deepEqual(await sheetsOf(buildOds('')), [])
})

test('the prefixes do not matter', async () => {
    const other = odsContent(odsTable('A')).replace(/(<\/?| )table:/g, '$1x:').replace(/xmlns:table=/, 'xmlns:x=')
    assert.deepEqual(await sheetsOf(buildOds('', { content: other })), ['A'])
    const wrong = `<office:document-content ${ODS_DECLARATIONS}><office:body><office:spreadsheet><t:table xmlns:t="urn:other" table:name="A"/>` +
        '<table xmlns="urn:oasis:names:tc:opendocument:xmlns:table:1.0" table:name="B"/></office:spreadsheet></office:body></office:document-content>'
    assert.deepEqual(await sheetsOf(buildOds('', { content: wrong })), ['B'])
})

test('a table style can hide a sheet', async () => {
    const styles = '<style:style style:name="h" style:family="table"><style:background/><style:table-properties table:display="false"/></style:style>' +
        '<style:style style:name="v" style:family="table"><style:table-properties table:display="true"/></style:style>' +
        '<style:style style:name="c" style:family="table-cell"><style:table-properties table:display="false"/></style:style>'
    const tables = odsTable('A', '', ' table:style-name="h"') + odsTable('B', '', ' table:style-name="v"') + odsTable('C', '', ' table:style-name="c"') + odsTable('D')
    assert.deepEqual(await sheetsOf(buildOds('', { content: odsContent(tables, styles) })), ['A (hidden)', 'B', 'C', 'D'])
})

test('a part with a wrong structure is BAD_XML', async () => {
    const good = odsContent(odsTable('A'))
    const body = good.substring(good.indexOf('<office:body>'), good.indexOf('</office:document-content>'))
    const cases: [string, RegExp][] = [
        ['<a/>', /the root element is "a", not "office:document-content"/],
        ['', /has no office:spreadsheet element/],
        [good.replace(body, ''), /has no office:spreadsheet element/],
        [good.replace(body, '<office:body/>'), /has no office:spreadsheet element/],
        [good.replace(body, body + body), /more than one office:body element/],
        [good.replace('</office:body>', '<office:spreadsheet/></office:body>'), /more than one office:spreadsheet element/],
        [good + good.substring(good.indexOf('?>') + 2), /more than one root element/],
        [good.replace('</office:spreadsheet>', '</office:body>'), /does not name the open element/],
        [good.substring(0, good.length - 30), /ends (?:before all elements close|inside a token)/],
        [good.replace('?>', '?><!DOCTYPE a>'), /DOCTYPE/]
    ]
    for (const [content, message] of cases) await refused(buildOds('', { content }), 'BAD_XML', message)
})

test('damage wins over a content error', async () => {
    await refused(patchCentralEntry(buildOds('', { content: '<a/>' }), 'content.xml', 16, 4, 12345), 'BAD_ZIP', /CRC-32/)
    await refused(patchCentralEntry(buildOds(odsTable('A')), 'content.xml', 16, 4, 12345), 'BAD_ZIP', /CRC-32/)
})

test('the limits of sheets, names and hidden styles', async () => {
    assert.equal((await sheetsOf(buildOds(odsTable('A').repeat(4096)))).length, 4096)
    await refused(buildOds(odsTable('A').repeat(4097)), 'LIMIT', /more than 4096 sheets/)
    assert.equal((await sheetsOf(buildOds(odsTable("'file:///a'#b").repeat(5000)))).length, 0)
    assert.equal((await sheetsOf(buildOds(odsTable('é'.repeat(1024))))).length, 1)
    await refused(buildOds(odsTable('é'.repeat(1025))), 'LIMIT', /sheet name is longer than 1024/)
    const styles = (count: number, length: number): string => {
        let xml = ''
        for (let position = 0; position < count; position++) {
            xml += `<style:style style:name="${String(position).padStart(length, 's')}" style:family="table"><style:table-properties table:display="false"/></style:style>`
        }
        return odsContent(odsTable('A'), xml)
    }
    assert.equal((await sheetsOf(buildOds('', { content: styles(65536, 5) }))).length, 1)
    await refused(buildOds('', { content: styles(65537, 5) }), 'LIMIT', /more than 65536 hidden table styles/)
    await refused(buildOds('', { content: styles(4097, 1024) }), 'LIMIT', /more than 4194304 characters in the names of its hidden table styles/)
})

test('maxUncompressedBytes counts the parts that the reader inflates', async () => {
    const file = buildOds(odsTable('A'))
    const size = ODS_TYPE.length + odsContent(odsTable('A')).length
    assert.equal((await index(file, size))?.sheets.length, 1)
    await assert.rejects(index(file, size - 1), /maxUncompressedBytes limit/)
})
