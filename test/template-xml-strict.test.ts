import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import * as path from 'node:path'
import { openTemplate, readRows, XlsxReadError } from '../index'
import { buildPackage, inline, MAIN_NS, rels, REL_NS } from './support/build-template'
import { assertPackageStrict, strictXmlProblem } from './support/strict-xml'
import { XmlHandler, XmlScanner } from '../src/xml-scanner'
import { StrictUtf8Decoder } from '../src/strict-utf8'

const WORKBOOK = 'xl/workbook.xml'
const SHEET = 'xl/worksheets/sheet1.xml'
const DECLARATION = '<?xml version="1.0" encoding="UTF-8"?>'
const WORKSHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
const XML_NS = 'http://www.w3.org/XML/1998/namespace'
const MARKER_SHEET = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1">${inline('A1', '{{m}}')}</row></sheetData></worksheet>`

const REFERENCE = 'a reference is not valid'
const LESS_THAN = 'an attribute value has the character <'
const BRACKETS = 'text has the characters ]]>'
const HYPHENS = 'a comment has two hyphens together'
const TARGET = 'a processing instruction has a name that is not valid'
const NOT_AT_START = 'the XML declaration is not at the start of the part'
const BAD_DECLARATION = 'the XML declaration is not valid'
const ENCODING = 'the XML declaration names an encoding that is not UTF-8'
const NAMESPACE = 'a namespace declaration is not valid'
const TWICE = 'an element has the same attribute twice'
const SPACE = 'attributes are not separated by white space'
const NAME = 'an element or attribute name is not valid'
const UNBOUND = `${WORKBOOK} has an element or attribute with a prefix that is not bound`

function workbookText(inside: string, declaration = DECLARATION): string {
    return `${declaration}<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>${inside}</workbook>`
}

function packageWith(workbook: string, sheet = MARKER_SHEET): Buffer {
    return buildPackage({
        overrides: { [SHEET]: WORKSHEET_TYPE },
        parts: {
            [WORKBOOK]: workbook,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            [SHEET]: sheet
        }
    })
}

async function openMessage(source: Buffer): Promise<string> {
    try {
        const template = await openTemplate(source)
        await template.close()
        return 'opened'
    } catch (error) {
        if (error instanceof XlsxReadError) return `${error.code} ${error.message}`
        throw error
    }
}

function badXml(message: string, part = WORKBOOK): string {
    return message.startsWith(part) ? `BAD_XML ${message}` : `BAD_XML ${part} is not valid XML: ${message}`
}

async function fillAndCheck(source: Buffer): Promise<void> {
    const directory = mkdtempSync(path.join(tmpdir(), 'xml-strict-'))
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

const REFUSED: [string, string, string][] = [
    ['a reference to U+0001 in text', '<a>&#1;</a>', REFERENCE],
    ['a reference to U+0000 in text', '<a>&#0;</a>', REFERENCE],
    ['a reference to U+000B in text', '<a>&#xB;</a>', REFERENCE],
    ['a pair of surrogate references in text', '<a>&#xD83D;&#xDE00;</a>', REFERENCE],
    ['a low surrogate reference in text', '<a>&#xDC00;</a>', REFERENCE],
    ['a reference to U+FFFE in text', '<a>&#xFFFE;</a>', REFERENCE],
    ['a reference above U+10FFFF', '<a>&#x110000;</a>', REFERENCE],
    ['an unknown named reference in text', '<a>&nbsp;</a>', REFERENCE],
    ['a bare ampersand in text', '<a>a & b</a>', REFERENCE],
    ['an empty hex reference', '<a>&#x;</a>', REFERENCE],
    ['a reference to U+0001 in an attribute', '<a x="&#1;"/>', REFERENCE],
    ['a bare ampersand in an attribute', '<a x="a&b"/>', REFERENCE],
    ['a surrogate pair reference in an attribute', '<a x="&#xD83D;&#xDE00;"/>', REFERENCE],
    ['a bad reference in a namespace declaration', '<a xmlns:p="u&#1;"/>', REFERENCE],
    ['< in an attribute value', '<a x="a<b"/>', LESS_THAN],
    ['< in a namespace declaration', '<a xmlns:p="u<v"/>', LESS_THAN],
    [']]> in text', '<a>x]]>y</a>', BRACKETS],
    ['-- inside a comment', '<!-- a -- b -->', HYPHENS],
    ['a comment that ends with --->', '<!-- a --->', HYPHENS],
    ['a processing instruction target that starts with a digit', '<?1a x?>', TARGET],
    ['a processing instruction target with a colon', '<?a:b x?>', TARGET],
    ['a processing instruction target with a bad character', '<?a$b x?>', TARGET],
    ['a processing instruction with no target', '<? x?>', TARGET],
    ['a processing instruction target XML in upper case', '<?XML version="1.0"?>', TARGET],
    ['an XML declaration after the start', '<?xml version="1.0"?>', NOT_AT_START],
    ['an empty prefix binding', '<a xmlns:p=""/>', NAMESPACE],
    ['a declaration of the prefix xmlns', '<a xmlns:xmlns="u"/>', NAMESPACE],
    ['the prefix xml bound to another URI', '<a xmlns:xml="u"/>', NAMESPACE],
    ['another prefix bound to the XML namespace', `<a xmlns:p="${XML_NS}"/>`, NAMESPACE],
    ['another prefix bound to the XML namespace with a reference', '<a xmlns:p="http://www.w3.org/XML/1998/namespac&#x65;"/>', NAMESPACE],
    ['a prefix bound to the xmlns namespace', '<a xmlns:p="http://www.w3.org/2000/xmlns/"/>', NAMESPACE],
    ['the default namespace bound to the XML namespace', `<a xmlns="${XML_NS}"/>`, NAMESPACE],
    ['two attributes with the same expanded name', '<a xmlns:p="u" xmlns:q="u" p:x="1" q:x="2"/>', TWICE],
    ['xml:lang and a prefix bound to the XML namespace through another name', '<a xmlns:p="u" p:x="1" xml:x="2" xmlns:q="u" q:x="3"/>', TWICE],
    ['no white space between attributes', '<a x="1"y="2"/>', SPACE],
    ['no white space after a namespace declaration', '<a xmlns:p="u"p:x="1"/>', SPACE],
    ['U+00D7 in an element name', '<a\u00d7b/>', NAME],
    ['$ in an element name', '<a$b/>', NAME],
    ['$ after the colon of an element name', '<a:b$c xmlns:a="u"/>', NAME],
    ['U+00B7 at the start of an element name', '<\u00b7a/>', NAME],
    ['U+0300 at the start of an attribute name', '<a \u0300b="1"/>', NAME],
    ['U+F0000 in an element name', '<a\udb80\udc00/>', NAME],
    ['the prefix xmlns on an element', '<xmlns:a/>', UNBOUND]
]

const DECLARATIONS: [string, string, string][] = [
    ['version 1. without digits', '<?xml version="1."?>', BAD_DECLARATION],
    ['version 2.0', '<?xml version="2.0"?>', BAD_DECLARATION],
    ['encoding before version', '<?xml encoding="UTF-8" version="1.0"?>', BAD_DECLARATION],
    ['an encoding name with a space', '<?xml version="1.0" encoding="UTF 8"?>', BAD_DECLARATION],
    ['an encoding name that starts with a digit', '<?xml version="1.0" encoding="8bit"?>', BAD_DECLARATION],
    ['standalone maybe', '<?xml version="1.0" standalone="maybe"?>', BAD_DECLARATION],
    ['no white space before version', '<?xmlversion="1.0"?>', TARGET],
    ['a declaration with no version', '<?xml?>', BAD_DECLARATION],
    ['white space before the declaration', ' <?xml version="1.0"?>', NOT_AT_START],
    ['a comment before the declaration', '<!-- c --><?xml version="1.0"?>', NOT_AT_START],
    ['encoding UTF-16', '<?xml version="1.0" encoding="UTF-16"?>', ENCODING],
    ['encoding ISO-8859-1', '<?xml version="1.0" encoding="ISO-8859-1"?>', ENCODING],
    ['encoding windows-1252 in single quotes', "<?xml version='1.0' encoding='windows-1252'?>", ENCODING]
]

const ACCEPTED: [string, string][] = [
    ['a processing instruction xml-stylesheet', '<?xml-stylesheet href="a.xsl"?>'],
    ['a processing instruction with no data', '<?pi?>'],
    ['the prefix xml bound to its own URI', `<a xmlns:xml="${XML_NS}" xml:lang="en"/>`],
    ['the empty comment', '<!---->'],
    ['a comment with a single hyphen', '<!-- a - b -->'],
    ['a comment that starts with ->', '<!---> x -->'],
    [']]> in an attribute value', '<a x="]]>"/>'],
    ['& and < inside a comment', '<!-- a & b < c -->'],
    ['& inside a processing instruction', '<?pi a & b?>'],
    ['& inside CDATA', '<a><![CDATA[a & b < c]]></a>'],
    ['the references of tab, line feed and carriage return', '<a x="&#9;&#xA;&#xD;">&#9;&#xa;&#13;</a>'],
    ['references at the ends of the ranges', '<a>&#x20;&#xD7FF;&#xE000;&#xFFFD;&#x10000;&#x10FFFF;</a>'],
    ['the five named references', '<a x="&amp;&lt;&gt;&quot;&apos;">&amp;&lt;&gt;&quot;&apos;</a>'],
    ['> in text and in an attribute value', '<a x=">">a > b</a>'],
    ['the default namespace undeclared', '<a xmlns=""/>'],
    ['two prefixes with different URIs and the same local name', '<a xmlns:p="u" xmlns:q="v" p:x="1" q:x="2" x="3"/>'],
    ['the same local name with and without a prefix', '<a xmlns:p="u" p:x="1" x="2"/>'],
    ['a prefix bound again in a child', '<a xmlns:p="u"><b xmlns:p="v" p:x="1"/></a>'],
    ['white space around the equals sign', '<a x \t=\r\n "1"/>'],
    ['names with characters above U+007F', '<\u00e9t\u00e9 a\u00b7b="1" \u65e5\u672c="2"><\ud800\udc00/></\u00e9t\u00e9>'],
    ['a name with a combining mark after the first character', '<a\u0300/>']
]

const DECLARATIONS_ACCEPTED: [string, string][] = [
    ['single quotes and white space around the equals sign', "<?xml version = '1.0' encoding = 'utf-8' standalone = 'yes' ?>"],
    ['version 1.1', '<?xml version="1.1"?>'],
    ['encoding UTF-8 in upper case', '<?xml version="1.0" encoding="UTF-8" standalone="no"?>'],
    ['no declaration', ''],
    ['a byte order mark before the declaration', '\ufeff<?xml version="1.0"?>']
]

test('each construct that XML does not allow is BAD_XML at open with its own message', async () => {
    for (const [label, inside, message] of REFUSED) {
        assert.equal(await openMessage(packageWith(workbookText(inside))), badXml(message), label)
    }
})

test('each bad XML declaration is BAD_XML at open with its own message', async () => {
    for (const [label, declaration, message] of DECLARATIONS) {
        assert.equal(await openMessage(packageWith(workbookText('', declaration))), badXml(message), label)
    }
})

test('the strict check of the tests refuses every case that the open refuses', () => {
    for (const [label, inside] of REFUSED) assert.notEqual(strictXmlProblem(workbookText(inside)), undefined, label)
    for (const [label, declaration] of DECLARATIONS) assert.notEqual(strictXmlProblem(workbookText('', declaration)), undefined, label)
})

test('valid XML that is near a refused case opens, fills and gives well formed parts', async () => {
    for (const [label, inside] of ACCEPTED) {
        const workbook = workbookText(inside)
        assert.equal(strictXmlProblem(workbook), undefined, label)
        await fillAndCheck(packageWith(workbook))
    }
    for (const [label, declaration] of DECLARATIONS_ACCEPTED) {
        const workbook = workbookText('', declaration)
        assert.equal(strictXmlProblem(workbook), undefined, label)
        await fillAndCheck(packageWith(workbook))
    }
})

test('a numeric reference with more digits than the limit is refused, although XML allows leading zeros', async () => {
    for (const inside of ['<a>&#x0000041;</a>', '<a>&#00000065;</a>', '<a x="&#x0000041;"/>']) {
        assert.equal(strictXmlProblem(workbookText(inside)), undefined, inside)
        assert.equal(await openMessage(packageWith(workbookText(inside))), badXml(REFERENCE), inside)
    }
})

test('the first problem in byte order wins inside one attribute value and one text', async () => {
    const cases: [string, string, string][] = [
        ['a bad reference before <', '<a x="&bad;<"/>', REFERENCE],
        ['< before a bad reference', '<a x="<&bad;"/>', LESS_THAN],
        ['a bad reference before ]]>', '<a>&bad;]]></a>', REFERENCE],
        [']]> before a bad reference', '<a>]]>&bad;</a>', BRACKETS],
        ['an attribute twice before a bad reference in its value', '<a x="1" x="&bad;"/>', TWICE],
        ['a bad reference before a missing white space', '<a x="&bad;"y="1"/>', REFERENCE],
        ['< before a missing white space', '<a x="<"y="1"/>', LESS_THAN]
    ]
    for (const [label, inside, message] of cases) {
        assert.equal(await openMessage(packageWith(workbookText(inside))), badXml(message), label)
    }
})

test('the expanded name check and the unbound prefix check run at the end of the start tag', async () => {
    const cases: [string, string, string][] = [
        ['a bad reference in the value of an attribute with the same expanded name', '<a xmlns:p="u" xmlns:q="u" p:x="1" q:x="&bad;"/>', badXml(REFERENCE)],
        ['a bad reference after an attribute with an unbound prefix', '<a q:x="1" y="&bad;"/>', badXml(REFERENCE)],
        ['an unbound prefix before attributes with the same expanded name', '<a z:y="1" xmlns:p="u" xmlns:q="u" p:x="1" q:x="2"/>', `BAD_XML ${UNBOUND}`],
        ['a prefix declared after its use in the same element', '<a p:x="1" xmlns:p="u"/>', 'opened']
    ]
    for (const [label, inside, expected] of cases) {
        assert.equal(await openMessage(packageWith(workbookText(inside))), expected, label)
    }
})

test('a namespace URI is compared after its references are decoded', async () => {
    const encoded = 'http://schemas.openxmlformats.org/spreadsheetml/2006/m&#x61;in'
    const sheet = `<?xml version="1.0"?><x:worksheet xmlns:x="${encoded}"><x:sheetData><x:row r="1">` +
        '<x:c r="A1" t="inlineStr"><x:is><x:t>{{m}}</x:t></x:is></x:c></x:row></x:sheetData></x:worksheet>'
    const directory = mkdtempSync(path.join(tmpdir(), 'xml-strict-'))
    try {
        const target = path.join(directory, 'out.xlsx')
        const template = await openTemplate(packageWith(workbookText(''), sheet))
        try {
            const writer = template.createWriter(target)
            await writer.writeObjects([{ m: 'one' }, { m: 'two' }])
            await writer.end()
        } finally {
            await template.close()
        }
        const output = readFileSync(target)
        assertPackageStrict(output)
        const rows: unknown[][] = []
        for await (const row of readRows(target)) rows.push(row.values)
        assert.deepEqual(rows, [['one'], ['two']])
    } finally {
        rmSync(directory, { recursive: true, force: true })
    }
    const rowAfterData = sheet.replace('</x:sheetData>', '</x:sheetData><x:row/>')
    const message = await openMessage(packageWith(workbookText(''), rowAfterData))
    assert.ok(message.startsWith(`BAD_XML ${SHEET}`), message)
})

const quietHandler: XmlHandler = { wantsText: false, open() {}, text() {}, close() {} }

function scanOutcome(chunks: string[]): string {
    try {
        const scanner = new XmlScanner(quietHandler, 'part.xml', { strict: true })
        for (const chunk of chunks) scanner.write(chunk)
        scanner.end()
        return 'ok'
    } catch (error) {
        return (error as Error).message
    }
}

test('every split of the input gives the same result as the whole input', () => {
    const documents = [
        ...REFUSED.map(([, inside]) => workbookText(inside)),
        ...DECLARATIONS.map(([, declaration]) => workbookText('', declaration)),
        ...ACCEPTED.map(([, inside]) => workbookText(inside)),
        ...DECLARATIONS_ACCEPTED.map(([, declaration]) => workbookText('', declaration)),
        '<?xml version="1.0"?><a x="&amp;&#x41;&#65;">t&lt;&#x1F600;]]&gt;<!-- c - d --><?pi a?></a>',
        '<root xmlns:p=""a="1"/>',
        '<root xmlns:p=""a="&bad;"/>',
        '<root xmlns:p="u"a="1"/>'
    ]
    for (const document of documents) {
        const whole = scanOutcome([document])
        for (let split = 0; split <= document.length; split++) {
            assert.equal(scanOutcome([document.substring(0, split), document.substring(split)]), whole, `${JSON.stringify(document)} at ${split}`)
        }
    }
})

test('a byte order mark that arrives one byte at a time is still removed before the declaration', () => {
    const bytes = Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from('<?xml version="1.0"?><a/>')])
    for (let first = 0; first <= bytes.length; first++) {
        for (const size of [1, 2, 3]) {
            const decoder = new StrictUtf8Decoder('part.xml')
            const scanner = new XmlScanner(quietHandler, 'part.xml', { strict: true })
            scanner.write(decoder.write(bytes.subarray(0, first)))
            for (let at = first; at < bytes.length; at += size) {
                scanner.write(decoder.write(bytes.subarray(at, Math.min(bytes.length, at + size))))
                decoder.throwIfProblem()
            }
            decoder.end()
            decoder.throwIfProblem()
            scanner.end()
        }
    }
})

test('the readers keep their behaviour for a declared encoding and for references', async () => {
    const sheet = '<?xml version="1.0" encoding="ISO-8859-1"?>' +
        `<worksheet xmlns="${MAIN_NS}"><sheetData><row r="1">${inline('A1', 'a&#xD83D;&#xDE00;b')}</row></sheetData></worksheet>`
    const rows: unknown[][] = []
    for await (const row of readRows(packageWith(workbookText(''), sheet))) rows.push(row.values)
    assert.deepEqual(rows, [['a\u{1F600}b']])
})
