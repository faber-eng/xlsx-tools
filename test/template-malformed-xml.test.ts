import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import * as path from 'node:path'
import { openTemplate, readRows, XlsxReadError } from '../index'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { fullTemplate, inline, MAIN_NS } from './support/build-template'
import { ACCEPTED_SHEETS, FUZZ_SHEET, MALFORMED_CASES, singleSheetPackage, UNBOUND } from './support/malformed-sheets'
import { assertPackageStrict, strictXmlProblem } from './support/strict-xml'

async function fillAndRead(source: Buffer): Promise<void> {
    const directory = mkdtempSync(path.join(tmpdir(), 'malformed-xml-'))
    try {
        const target = path.join(directory, 'out.xlsx')
        const template = await openTemplate(source)
        try {
            const writer = template.createWriter(target)
            await writer.writeObjects([{ m: 1 }])
            await writer.end()
        } finally {
            await template.close()
        }
        assertPackageStrict(readFileSync(target))
        for await (const row of readRows(target)) assert.ok(row)
    } finally {
        rmSync(directory, { recursive: true, force: true })
    }
}

test('the 77-byte fuzz input is BAD_XML at open with the exact message', async () => {
    await assert.rejects(openTemplate(singleSheetPackage(FUZZ_SHEET)), (error: XlsxReadError) =>
        error.code === 'BAD_XML' && error.message === 'xl/worksheets/sheet1.xml is not valid XML: an element or attribute name is not valid')
})

for (const { label, build, message } of MALFORMED_CASES) {
    test(`malformed sheet is BAD_XML at open: ${label}`, async () => {
        await assert.rejects(openTemplate(build()), (error: XlsxReadError) => error.code === 'BAD_XML' && error.message === message)
    })
}

for (const [label, sheet] of ACCEPTED_SHEETS) {
    test(`well formed sheet opens, fills and reads back: ${label}`, async () => {
        assert.equal(strictXmlProblem(sheet), undefined)
        await fillAndRead(singleSheetPackage(sheet))
    })
}

test('if the open passes, the fill reads back and every part is well formed', async () => {
    for (const { label, build } of MALFORMED_CASES) {
        const source = build()
        let opened = true
        try {
            const template = await openTemplate(source)
            await template.close()
        } catch {
            opened = false
        }
        if (opened) await fillAndRead(source)
        assert.equal(opened, false, `${label} must not open`)
    }
})

test('the strict checker refuses the classes of this file', () => {
    const bad = ['<a></>', '<a><b></c></a>', '<0/>', '<a/><b/>', '<a/>text', '<a>', '', '<a 1="x"/>']
    for (const text of bad) assert.notEqual(strictXmlProblem(text), undefined, text)
    assert.equal(strictXmlProblem('<?xml version="1.0"?><a x="1"><b/><!-- c --></a><!-- d -->'), undefined)
})

const REWRITTEN_PARTS = [
    '[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml',
    'xl/worksheets/_rels/sheet1.xml.rels', 'xl/styles.xml', 'xl/tables/table1.xml', 'xl/charts/chart1.xml', 'xl/drawings/drawing1.xml', 'xl/drawings/_rels/drawing1.xml.rels'
]

test('a wrong end tag in any part that the template reads or rewrites is BAD_XML at open', async () => {
    const source = fullTemplate()
    for (const part of REWRITTEN_PARTS) {
        const files = unzipSync(source)
        const text = strFromU8(files[part])
        const last = text.lastIndexOf('</')
        files[part] = strToU8(`${text.substring(0, last)}</zz>`)
        await assert.rejects(openTemplate(Buffer.from(zipSync(files))), (error: XlsxReadError) =>
            error.code === 'BAD_XML' && error.message === `${part} is not valid XML: an end tag does not name the open element`, part)
    }
})

const REPEATED_ATTRIBUTE = 'xl/worksheets/sheet1.xml is not valid XML: an element has the same attribute twice'

test('an attribute twice in one element is BAD_XML at open', async () => {
    const head = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>`
    const row = (attributes: string, cellAttributes: string): string => `${head}<row ${attributes}><c ${cellAttributes} t="inlineStr"><is><t>{{m}}</t></is></c></row></sheetData></worksheet>`
    const nine = Array.from({ length: 9 }, (_, index) => `a${index}="1"`).join(' ')
    const cases: [string, string][] = [
        ['row and cell with r twice', row('r="2" r="2"', 'r="A2" r="A2"')],
        ['row with r twice', row('r="2" r="2"', 'r="A2"')],
        ['cell with r twice', row('r="2"', 'r="A2" r="A2"')],
        ['the same attribute with a different value', row('r="2" r="3"', 'r="A2"')],
        ['the same prefixed attribute', row('r="2" x:y="1" x:y="2" xmlns:x="urn:x"', 'r="A2"')],
        ['the same namespace declaration', `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns="${MAIN_NS}"><sheetData><row r="1">${inline('A1', '{{m}}')}</row></sheetData></worksheet>`],
        ['an attribute again after 9 other attributes', row(`${nine} a3="2"`, 'r="A2"')]
    ]
    for (const [label, sheet] of cases) {
        await assert.rejects(openTemplate(singleSheetPackage(sheet)), (error: XlsxReadError) => error.code === 'BAD_XML' && error.message === REPEATED_ATTRIBUTE, label)
    }
    assert.notEqual(strictXmlProblem('<a r="1" r="2"/>'), undefined)
    assert.notEqual(strictXmlProblem('<a xmlns:x="u" xmlns:x="v"/>'), undefined)
    assert.equal(strictXmlProblem('<a r="1" x:r="2" xmlns:x="u"/>'), undefined)
})

test('many different attributes in one element are not repeated attributes', async () => {
    const attributes = Array.from({ length: 40 }, (_, index) => `a${index}="1"`).join(' ')
    const sheet = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1" ${attributes}>${inline('A1', '{{m}}')}</row></sheetData></worksheet>`
    await fillAndRead(singleSheetPackage(sheet))
})

const NAME_TEXT = 'is not valid XML: an element or attribute name is not valid'
const WORKBOOK_UNBOUND = 'xl/workbook.xml has an element or attribute with a prefix that is not bound'

test('the fuzz workbook with r:id:= is BAD_XML naming the workbook', async () => {
    const files = unzipSync(fullTemplate())
    const workbook = strFromU8(files['xl/workbook.xml'])
    assert.ok(workbook.includes('r:id="rId1"'))
    files['xl/workbook.xml'] = strToU8(workbook.replace('r:id="rId1"', 'r:id:="rId1"'))
    await assert.rejects(openTemplate(Buffer.from(zipSync(files))), (error: XlsxReadError) =>
        error.code === 'BAD_XML' && error.message === `xl/workbook.xml ${NAME_TEXT}`)
})

const NAME_MATRIX: [string, string, string | undefined][] = [
    ['a: element', '<a:/>', `xl/workbook.xml ${NAME_TEXT}`],
    [':a element', '<:a/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['a::b element', '<a::b xmlns:a="u"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['a:b:c element', '<a:b:c xmlns:a="u"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['xmlns: attribute', '<a xmlns:="u"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['a: attribute', '<a b:="1"/>', `xl/workbook.xml ${NAME_TEXT}`],
    [':a attribute', '<a :b="1"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['a::b attribute', '<a b::c="1"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['r:id: attribute', '<a xmlns:r="u" r:id:="1"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['r:id attribute', '<a xmlns:r="u" r:id="1"/>', undefined],
    ['xmlns alone', '<a xmlns="u"/>', undefined],
    ['xml:space', '<a xml:space="preserve"/>', undefined],
    ['é:a and a:é', '<é:a xmlns:é="u" xmlns:a="v" a:é="1" é:a="2"/>', undefined],
    ['unbound element prefix', '<q:a/>', WORKBOOK_UNBOUND],
    ['unbound attribute prefix', '<a q:b="1"/>', WORKBOOK_UNBOUND],
    ['xmlnsfoo:bar attribute, prefix not bound', '<a xmlnsfoo:bar="1"/>', WORKBOOK_UNBOUND],
    ['xmlnsx:y attribute, prefix not bound', '<a xmlnsx:y="1"/>', WORKBOOK_UNBOUND],
    ['xmlnsfoo:bar attribute, prefix bound', '<a xmlns:xmlnsfoo="u" xmlnsfoo:bar="1"/>', undefined],
    ['q:1b element', '<q:1b xmlns:q="u"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['q:-b element', '<q:-b xmlns:q="u"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['q:.b element', '<q:.b xmlns:q="u"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['q:1b attribute', '<a xmlns:q="u" q:1b="1"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['q:-b attribute', '<a xmlns:q="u" q:-b="1"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['q:.b attribute', '<a xmlns:q="u" q:.b="1"/>', `xl/workbook.xml ${NAME_TEXT}`],
    ['q:1a end tag', '<q:a xmlns:q="u"></q:1a>', 'xl/workbook.xml is not valid XML: an end tag does not name the open element'],
    ['q1:b element', '<q1:b xmlns:q1="u" q1:c-1.d="1"/>', undefined]
]

test('names that are not a QName are BAD_XML and the others open, in the workbook of a template', async () => {
    for (const [label, element, message] of NAME_MATRIX) {
        const files = unzipSync(fullTemplate())
        files['xl/workbook.xml'] = strToU8(strFromU8(files['xl/workbook.xml']).replace('</workbook>', `${element}</workbook>`))
        const source = Buffer.from(zipSync(files))
        if (message === undefined) {
            const template = await openTemplate(source)
            await template.close()
            continue
        }
        await assert.rejects(openTemplate(source), (error: XlsxReadError) => error.code === 'BAD_XML' && error.message === message, label)
    }
})

test('the strict checker refuses names that are not a QName', () => {
    for (const text of ['<a:/>', '<:a/>', '<a:b:c/>', '<a b:="1"/>', '<a :b="1"/>', '<a xmlns:="u"/>']) assert.notEqual(strictXmlProblem(text), undefined, text)
    for (const text of ['<a q:b="1"/>', '<q:a/>', '<a xmlnsfoo:bar="1"/>', '<q:1b xmlns:q="u"/>', '<a xmlns:q="u" q:-b="1"/>']) assert.notEqual(strictXmlProblem(text), undefined, text)
    for (const text of ['<r xmlns:q="u"><q:a q:b="1"/></r>', '<a:b xmlns:a="u" a:c="1"/>', '<é:a-1.b xmlns:é="u"/>']) assert.equal(strictXmlProblem(text), undefined, text)
})

function sheetWith(...parts: (string | number[])[]): Buffer {
    const files = unzipSync(singleSheetPackage('<worksheet/>'))
    files['xl/worksheets/sheet1.xml'] = new Uint8Array(Buffer.concat(parts.map(part => (typeof part === 'string' ? Buffer.from(part, 'utf8') : Buffer.from(part)))))
    return Buffer.from(zipSync(files))
}

test('the first problem in the part wins between names, prefixes and bytes that are not UTF-8', async () => {
    const head = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>`
    const tail = '</sheetData></worksheet>'
    const notUtf8 = 'xl/worksheets/sheet1.xml is not valid XML: the part has bytes that are not UTF-8'
    const cases: [(string | number[])[], string][] = [
        [[head, '<a:b:c/>', [0xff], tail], `xl/worksheets/sheet1.xml ${NAME_TEXT}`],
        [[head, [0xff], '<a:b:c/>', tail], notUtf8],
        [[head, '<q:a/>', [0xff], tail], UNBOUND],
        [[head, [0xff], '<q:a/>', tail], notUtf8]
    ]
    for (const [parts, message] of cases) {
        await assert.rejects(openTemplate(sheetWith(...parts)), (error: XlsxReadError) => error.code === 'BAD_XML' && error.message === message, message)
    }
})

test('a prefix that is bound but not to the main namespace keeps the main namespace text', async () => {
    const sheet = `<?xml version="1.0"?><q:worksheet xmlns:q="urn:other"><q:sheetData><q:row r="1">${inline('A1', '{{m}}')}</q:row></q:sheetData></q:worksheet>`
    await assert.rejects(openTemplate(singleSheetPackage(sheet)), (error: XlsxReadError) =>
        error.code === 'BAD_XML' && error.message === 'xl/worksheets/sheet1.xml has an element with a prefix that is not bound to the main namespace')
})
