import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import * as path from 'node:path'
import { openTemplate, readRows, XlsxReadError } from '../index'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { buildPackage, CT, fullTemplate, inline, MAIN_NS, rels, REL_NS } from './support/build-template'
import { singleSheetPackage } from './support/malformed-sheets'
import { BufferByteSource, StreamRegistry, ZipArchive } from '../src/zip-reader'
import { StrictUtf8Decoder } from '../src/strict-utf8'
import { utf8Problem } from './support/strict-xml'

const NOT_UTF8 = 'the part has bytes that are not UTF-8'
const BAD_CHARACTER = 'the part has a character that XML does not allow'
const SHEET = 'xl/worksheets/sheet1.xml'
const WORKBOOK = 'xl/workbook.xml'
const CHUNK = 65536
const EMOJI = [0xf0, 0x9f, 0x98, 0x80]

function bytes(...parts: (string | number[])[]): Buffer {
    return Buffer.concat(parts.map(part => (typeof part === 'string' ? Buffer.from(part, 'utf8') : Buffer.from(part))))
}

function withSharedStrings(): Buffer {
    const files = unzipSync(fullTemplate({
        extraParts: { 'xl/sharedStrings.xml': `<?xml version="1.0"?><sst xmlns="${MAIN_NS}" count="1" uniqueCount="1"><si><t>plain</t></si></sst>` },
        extraOverrides: { 'xl/sharedStrings.xml': `${CT}.spreadsheetml.sharedStrings+xml` }
    }))
    const relationships = strFromU8(files['xl/_rels/workbook.xml.rels'])
    files['xl/_rels/workbook.xml.rels'] = strToU8(relationships.replace('</Relationships>', `<Relationship Id="rId9" Type="${REL_NS}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`))
    return Buffer.from(zipSync(files))
}

function replacePart(source: Buffer, part: string, change: (content: Buffer) => Buffer): Buffer {
    const files = unzipSync(source)
    files[part] = new Uint8Array(change(Buffer.from(files[part])))
    return Buffer.from(zipSync(files))
}

function insertBefore(marker: string, inserted: Buffer): (content: Buffer) => Buffer {
    return content => {
        const at = content.indexOf(marker)
        assert.ok(at >= 0, `${marker} is not in the part`)
        return Buffer.concat([content.subarray(0, at), inserted, content.subarray(at)])
    }
}

function replaceText(from: string, to: Buffer): (content: Buffer) => Buffer {
    return content => {
        const at = content.indexOf(from)
        assert.ok(at >= 0, `${from} is not in the part`)
        return Buffer.concat([content.subarray(0, at), to, content.subarray(at + from.length)])
    }
}

async function openMessage(source: Buffer): Promise<string> {
    try {
        const template = await openTemplate(source)
        await template.close()
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, String(error))
        assert.equal(error.code, 'BAD_XML')
        return error.message
    }
    return 'opened'
}

async function fillAndReadBack(source: Buffer): Promise<unknown[][]> {
    const directory = mkdtempSync(path.join(tmpdir(), 'template-utf8-'))
    try {
        const target = path.join(directory, 'out.xlsx')
        const template = await openTemplate(source)
        try {
            const writer = template.createWriter(target)
            await writer.writeObjects([{ m: 'ü😀' }])
            await writer.end()
        } finally {
            await template.close()
        }
        const rows: unknown[][] = []
        for await (const row of readRows(target)) rows.push([...row.values])
        return rows
    } finally {
        rmSync(directory, { recursive: true, force: true })
    }
}

const SHEET_HEAD = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1">`
const SHEET_TAIL = '</row></sheetData></worksheet>'
const MARKER_CELL = inline('A1', '{{m}}')
const SECOND_ROW = `</row><row r="2">${inline('A2', '{{m}}')}</row></sheetData></worksheet>`

function sheetPackage(sheet: Buffer): Buffer {
    return replacePart(singleSheetPackage('<worksheet/>'), SHEET, () => sheet)
}

function sheetOf(...parts: (string | number[])[]): Buffer {
    return sheetPackage(bytes(...parts))
}

test('the fuzz input with bytes that are not UTF-8 in a row attribute is BAD_XML', async () => {
    const source = sheetOf(`<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1" `, [0x63, 0x75, 0x73, 0xcb, 0xb4, 0xa8, 0xff, 0xcb, 0x4e, 0x85], `tomHeight="1">${MARKER_CELL}${SHEET_TAIL}`)
    assert.equal(await openMessage(source), `${SHEET} is not valid XML: ${NOT_UTF8}`)
})

test('the fuzz input with bytes that are not UTF-8 in a sheet attribute of the workbook is BAD_XML', async () => {
    const source = replacePart(fullTemplate(), WORKBOOK, replaceText('sheetId="1"', bytes('sheetId', [0x82, 0xd4, 0xb0, 0xde], 'R="1"')))
    assert.equal(await openMessage(source), `${WORKBOOK} is not valid XML: ${NOT_UTF8}`)
})

test('the reviewer inputs with C0 characters are BAD_XML with the character text', async () => {
    const sheet = sheetOf(`<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/rel`, [0, 1, 0, 0], `nships"><sheetData><row r="1">${MARKER_CELL}${SHEET_TAIL}`)
    assert.equal(await openMessage(sheet), `${SHEET} is not valid XML: ${BAD_CHARACTER}`)
    const namespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const workbook = replacePart(fullTemplate(), WORKBOOK, replaceText(`xmlns="${namespace}"`, bytes('xmlns="http://sche', [4, 0], 's.openxmlformats.org/spreadsheetml/2006/main"')))
    assert.equal(await openMessage(workbook), `${WORKBOOK} is not valid XML: ${BAD_CHARACTER}`)
})

const PART_CLASSES: [string, string, string, () => Buffer][] = [
    ['worksheet', SHEET, '</t>', fullTemplate],
    ['workbook', WORKBOOK, '</definedName>', fullTemplate],
    ['relationships', 'xl/_rels/workbook.xml.rels', '</Relationships>', fullTemplate],
    ['sheet relationships', 'xl/worksheets/_rels/sheet1.xml.rels', '</Relationships>', fullTemplate],
    ['content types', '[Content_Types].xml', '</Types>', fullTemplate],
    ['styles', 'xl/styles.xml', '</styleSheet>', fullTemplate],
    ['shared strings', 'xl/sharedStrings.xml', '</t>', withSharedStrings],
    ['table', 'xl/tables/table1.xml', '</table>', fullTemplate],
    ['drawing', 'xl/drawings/drawing1.xml', '</xdr:wsDr>', fullTemplate],
    ['chart', 'xl/charts/chart1.xml', '</c:chartSpace>', fullTemplate],
    ['second worksheet', 'xl/worksheets/sheet2.xml', '</sheetData>', fullTemplate]
]

for (const [label, part, marker, build] of PART_CLASSES) {
    test(`a lone 0xFF byte in a text node of the ${label} is BAD_XML naming the part`, async () => {
        const source = replacePart(build(), part, insertBefore(marker, bytes('a', [0xff], 'b')))
        assert.equal(await openMessage(source), `${part} is not valid XML: ${NOT_UTF8}`)
    })
    test(`a NUL character in a text node of the ${label} is BAD_XML naming the part`, async () => {
        const source = replacePart(build(), part, insertBefore(marker, bytes('a', [0], 'b')))
        assert.equal(await openMessage(source), `${part} is not valid XML: ${BAD_CHARACTER}`)
    })
}

const BAD_SEQUENCES: [string, number[]][] = [
    ['an overlong form C0 AF', [0xc0, 0xaf]],
    ['an overlong form E0 80 AF', [0xe0, 0x80, 0xaf]],
    ['an overlong form F0 80 80 AF', [0xf0, 0x80, 0x80, 0xaf]],
    ['an encoded surrogate ED A0 80', [0xed, 0xa0, 0x80]],
    ['an encoded surrogate ED BF BF', [0xed, 0xbf, 0xbf]],
    ['a code point above U+10FFFF, F4 90 80 80', [0xf4, 0x90, 0x80, 0x80]],
    ['a lead byte F5', [0xf5, 0x80, 0x80, 0x80]],
    ['a lone continuation byte', [0x80]],
    ['a truncated 3-byte sequence before a tag', [0xe6, 0x97]],
    ['a UTF-16 byte order mark FF FE', [0xff, 0xfe]],
    ['a UTF-16 byte order mark FE FF', [0xfe, 0xff]],
    ['a Latin-1 byte E9', [0xe9]]
]

for (const [label, sequence] of BAD_SEQUENCES) {
    test(`${label} in a text node is BAD_XML`, async () => {
        const source = sheetOf(SHEET_HEAD, MARKER_CELL, SHEET_TAIL.replace('</worksheet>', ''), sequence, '</worksheet>')
        assert.equal(await openMessage(source), `${SHEET} is not valid XML: ${NOT_UTF8}`)
    })
}

test('a truncated sequence at the very end of a part is BAD_XML', async () => {
    for (const tail of [[0xe6], [0xe6, 0x97], [0xf0, 0x9f, 0x98], [0xc3]]) {
        const source = sheetOf(SHEET_HEAD, MARKER_CELL, SHEET_TAIL, tail)
        assert.equal(await openMessage(source), `${SHEET} is not valid XML: ${NOT_UTF8}`, String(tail))
    }
})

test('a valid 2-byte, 3-byte and 4-byte character opens, fills and reads back', async () => {
    const source = sheetOf(SHEET_HEAD, inline('A1', 'é 日本 😀'), SECOND_ROW)
    assert.deepEqual(await fillAndReadBack(source), [['é 日本 😀'], ['ü😀']])
})

test('a valid non-ASCII sheet name and defined name open and read back', async () => {
    const source = replacePart(sheetOf(SHEET_HEAD, inline('A1', 'Titel'), SECOND_ROW), WORKBOOK, content => Buffer.from(strFromU8(content)
        .replace('name="Data"', 'name="Zusammenfassung é日本😀"')
        .replace('</sheets>', '</sheets><definedNames><definedName name="Résumé日本">\'Zusammenfassung é日本😀\'!$A$1</definedName></definedNames>')))
    assert.deepEqual(await fillAndReadBack(source), [['Titel'], ['ü😀']])
})

test('the boundary code points of valid UTF-8 open', async () => {
    for (const text of ['\u0080', '\u07ff', '\u0800', '\ud7ff', '\ue000', '\ufffd', '\u{10000}', '\u{10ffff}']) {
        const source = sheetOf(SHEET_HEAD, MARKER_CELL, '</row>', `<!--${text}-->`, '</sheetData></worksheet>')
        assert.equal(await openMessage(source), 'opened', text.codePointAt(0)?.toString(16))
    }
})

test('a UTF-8 byte order mark at the start opens, and U+FEFF later in a text node opens', async () => {
    assert.equal(await openMessage(sheetOf([0xef, 0xbb, 0xbf], SHEET_HEAD, MARKER_CELL, SHEET_TAIL)), 'opened')
    const later = [SHEET_HEAD, inline('A1', 'a\ufeffb'), SECOND_ROW]
    assert.deepEqual(await fillAndReadBack(sheetOf(...later)), [['a\ufeffb'], ['ü😀']])
    assert.equal(await openMessage(sheetOf([0xef, 0xbb, 0xbf], ...later)), 'opened')
})

const FORBIDDEN_CHARACTERS: [string, number[]][] = [
    ['U+0000', [0x00]], ['U+0001', [0x01]], ['U+0008', [0x08]], ['U+000B', [0x0b]], ['U+000C', [0x0c]], ['U+000E', [0x0e]], ['U+001F', [0x1f]],
    ['U+FFFE', [0xef, 0xbf, 0xbe]], ['U+FFFF', [0xef, 0xbf, 0xbf]]
]

for (const [label, character] of FORBIDDEN_CHARACTERS) {
    test(`${label} in a text node is BAD_XML`, async () => {
        const source = sheetOf(SHEET_HEAD, MARKER_CELL, '</row></sheetData>', character, '</worksheet>')
        assert.equal(await openMessage(source), `${SHEET} is not valid XML: ${BAD_CHARACTER}`)
    })
    test(`${label} in an attribute value is BAD_XML`, async () => {
        const source = sheetOf(`<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1" x="`, character, `">${MARKER_CELL}${SHEET_TAIL}`)
        assert.equal(await openMessage(source), `${SHEET} is not valid XML: ${BAD_CHARACTER}`)
    })
}

test('tab, line feed, carriage return, U+007F and U+0085 are allowed and read back', async () => {
    const source = sheetOf(`<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>\t\r\n<row r="1">`, inline('A1', 'a\tb\nc\r\nd\u007fe\u0085f'), SECOND_ROW)
    assert.equal((await fillAndReadBack(source))[0][0], 'a\tb\nc\r\nd\u007fe\u0085f')
})

test('the first problem in byte order wins', async () => {
    const wrongEnd = `${SHEET} is not valid XML: an end tag does not name the open element`
    const character = `${SHEET} is not valid XML: ${BAD_CHARACTER}`
    const utf8 = `${SHEET} is not valid XML: ${NOT_UTF8}`
    const rest = '</row></sheetData></worksheet>'
    const cases: [string, Buffer, string][] = [
        ['a bad character before a wrong end tag', bytes(SHEET_HEAD, [0x01], '</c>', rest), character],
        ['a wrong end tag before a bad byte', bytes(SHEET_HEAD, '</c>', [0xff], rest), wrongEnd],
        ['a wrong end tag before a bad character', bytes(SHEET_HEAD, '</c>', [0x01], rest), wrongEnd],
        ['a bad byte before a bad character', bytes(SHEET_HEAD, [0xff, 0x01], rest), utf8],
        ['a bad character before a bad byte', bytes(SHEET_HEAD, [0x01, 0xff], rest), character],
        ['a bad byte before a wrong end tag', bytes(SHEET_HEAD, [0xff], '</c>', rest), utf8]
    ]
    for (const [label, sheet, message] of cases) assert.equal(await openMessage(sheetPackage(sheet)), message, label)
})

test('an ISO-8859-1 declaration is refused, also with only ASCII content', async () => {
    const declaration = '<?xml version="1.0" encoding="ISO-8859-1"?>'
    const encoding = `${SHEET} is not valid XML: the XML declaration names an encoding that is not UTF-8`
    const ascii = sheetOf(declaration, `<worksheet xmlns="${MAIN_NS}"><sheetData><row r="1">`, MARKER_CELL, SHEET_TAIL)
    assert.equal(await openMessage(ascii), encoding)
    const latin = sheetOf(declaration, `<worksheet xmlns="${MAIN_NS}"><sheetData><row r="1">`, inline('A1', 'caf'), [0xe9], SHEET_TAIL)
    assert.equal(await openMessage(latin), encoding)
})

test('a UTF-16 part with a byte order mark is refused with the UTF-8 text', async () => {
    const text = Buffer.from(`${SHEET_HEAD}${MARKER_CELL}${SHEET_TAIL}`, 'utf16le')
    assert.equal(await openMessage(sheetOf([0xff, 0xfe], [...text])), `${SHEET} is not valid XML: ${NOT_UTF8}`)
    assert.equal(await openMessage(sheetOf([0xfe, 0xff], [...Buffer.from(text).swap16()])), `${SHEET} is not valid XML: ${NOT_UTF8}`)
})

test('the decoder accepts every split of a valid text and refuses every split of a bad one', () => {
    const valid = bytes('<a>é日本😀', [0xef, 0xbf, 0xbd], '</a>')
    for (let boundary = 0; boundary <= valid.length; boundary++) {
        const decoder = new StrictUtf8Decoder('part.xml')
        let text = decoder.write(valid.subarray(0, boundary))
        text += decoder.write(valid.subarray(boundary))
        decoder.end()
        decoder.throwIfProblem()
        assert.equal(text, valid.toString('utf8'), String(boundary))
    }
    const badTexts = [[0xf0, 0x9f, 0x98], [0xed, 0xa0, 0x80], [0xe6, 0x97], [0xc0, 0xaf], [0xf4, 0x90, 0x80, 0x80]]
    for (const sequence of badTexts) {
        const bad = bytes('<a>', sequence, '</a>')
        for (let boundary = 0; boundary <= bad.length; boundary++) {
            const decoder = new StrictUtf8Decoder('part.xml')
            decoder.write(bad.subarray(0, boundary))
            decoder.write(bad.subarray(boundary))
            decoder.end()
            assert.throws(() => decoder.throwIfProblem(), (error: XlsxReadError) => error.message === `part.xml is not valid XML: ${NOT_UTF8}`, `${bad.toString('hex')} at ${boundary}`)
        }
    }
})

async function inflatedChunks(source: Buffer, part: string): Promise<Buffer[]> {
    const archive = await ZipArchive.open(new BufferByteSource(source))
    const registry: StreamRegistry = { streams: new Set(), closed: false }
    const entry = archive.find(part)
    assert.ok(entry)
    const chunks: Buffer[] = []
    for await (const chunk of archive.chunks(entry, registry)) chunks.push(Buffer.from(chunk))
    return chunks
}

function sheetWithSequenceAt(offset: number, sequence: number[], tail: number[] = []): Buffer {
    const cellStart = '<c r="A1" t="inlineStr"><is><t>'
    const fixed = Buffer.byteLength(SHEET_HEAD) + Buffer.byteLength('<!---->') + Buffer.byteLength(cellStart)
    const sheet = bytes(SHEET_HEAD, `<!--${'x'.repeat(offset - fixed)}-->`, cellStart, sequence, `</t></is></c>${SECOND_ROW}`, tail)
    assert.equal(sheet.indexOf(Buffer.from(sequence)), offset)
    return sheet
}

test('a valid 4-byte character split by the 64 KiB chunk boundary opens', async () => {
    for (let inside = 1; inside <= 3; inside++) {
        const source = sheetPackage(sheetWithSequenceAt(CHUNK - inside, EMOJI))
        const chunks = await inflatedChunks(source, SHEET)
        assert.ok(chunks.length >= 1)
        assert.equal(chunks[0].length, CHUNK, 'the first chunk has 64 KiB')
        assert.deepEqual([...chunks[0].subarray(CHUNK - inside)], EMOJI.slice(0, inside), 'the first chunk ends inside the emoji')
        assert.deepEqual([...chunks[1].subarray(0, 4 - inside)], EMOJI.slice(inside), 'the next chunk starts inside the emoji')
        assert.equal(await openMessage(source), 'opened', `${inside} bytes in the first chunk`)
        assert.deepEqual(await fillAndReadBack(source), [['😀'], ['ü😀']])
    }
})

test('a bad sequence split by the 64 KiB chunk boundary is BAD_XML with the UTF-8 text', async () => {
    const cases: [string, number[], number][] = [
        ['an emoji that stops after 3 bytes', [0xf0, 0x9f, 0x98], 3],
        ['a surrogate split after ED', [0xed, 0xa0, 0x80], 1],
        ['an overlong form split after C0', [0xc0, 0xaf], 1],
        ['a code point above U+10FFFF split after F4', [0xf4, 0x90, 0x80, 0x80], 1]
    ]
    for (const [label, sequence, inside] of cases) {
        const source = sheetPackage(sheetWithSequenceAt(CHUNK - inside, sequence))
        const chunks = await inflatedChunks(source, SHEET)
        assert.equal(chunks[0].length, CHUNK)
        assert.deepEqual([...chunks[0].subarray(CHUNK - inside)], sequence.slice(0, inside), `${label}: the first chunk ends inside the sequence`)
        assert.equal(await openMessage(source), `${SHEET} is not valid XML: ${NOT_UTF8}`, label)
    }
})

test('a truncated sequence at the end of a part that is longer than one chunk is BAD_XML', async () => {
    const source = sheetPackage(sheetWithSequenceAt(CHUNK - 2, EMOJI, [0xe6, 0x97]))
    assert.equal(await openMessage(source), `${SHEET} is not valid XML: ${NOT_UTF8}`)
})

test('the readers do not change: readRows reads a worksheet with a bad byte', async () => {
    const source = replacePart(buildPackage({
        overrides: { [SHEET]: `${CT}.spreadsheetml.worksheet+xml` },
        parts: {
            [WORKBOOK]: `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            [SHEET]: `${SHEET_HEAD}${inline('A1', 'abc')}${SHEET_TAIL}`
        }
    }), SHEET, insertBefore('</row>', bytes([0xff])))
    const directory = mkdtempSync(path.join(tmpdir(), 'template-utf8-'))
    try {
        const file = path.join(directory, 'in.xlsx')
        writeFileSync(file, source)
        const rows: unknown[] = []
        for await (const row of readRows(file)) rows.push(row)
        assert.equal(rows.length, 1)
    } finally {
        rmSync(directory, { recursive: true, force: true })
    }
})

test('the output check of the tests refuses bad bytes and forbidden characters', () => {
    assert.equal(utf8Problem(bytes('<a>é日本😀</a>')), undefined)
    assert.equal(utf8Problem(bytes('<a>', [0xff], '</a>')), 'bytes that are not UTF-8')
    assert.equal(utf8Problem(bytes('<a>', [0x01], '</a>')), 'the character U+0001 that XML does not allow')
})
