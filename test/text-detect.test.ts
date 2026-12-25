import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { labelEncoding } from '../src/text-encoding'
import { detectSource, ENCODING_SNIFF_BYTES, TEXT_DETECT_BYTES } from '../src/workbook-source'
import { buildXlsx, sheetXml } from './support/build-xlsx'
import { failureOf, formatOf, valuesOf } from './support/text-helpers'

const small = '<table><tr><td>café</td></tr></table>'

function utf16le(text: string, bom: boolean): Buffer {
    return Buffer.concat([bom ? Buffer.from([0xff, 0xfe]) : Buffer.alloc(0), Buffer.from(text, 'utf16le')])
}

function utf16be(text: string, bom: boolean): Buffer {
    const bytes = Buffer.from(text, 'utf16le')
    bytes.swap16()
    return Buffer.concat([bom ? Buffer.from([0xfe, 0xff]) : Buffer.alloc(0), bytes])
}

test('constants of the detection head', () => {
    assert.equal(TEXT_DETECT_BYTES, 4096)
    assert.equal(ENCODING_SNIFF_BYTES, 65536)
})

test('PK is xlsx', async () => {
    assert.deepEqual(detectSource(buildXlsx(sheetXml(''))), { format: 'xlsx', encoding: undefined, bomLength: 0 })
    assert.equal(await formatOf(buildXlsx(sheetXml('<row r="1"><c r="A1"><v>1</v></c></row>'))), 'xlsx')
})

test('UTF-8 BOM HTML', async () => {
    const file = Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(small)])
    assert.deepEqual(detectSource(file), { format: 'html', encoding: 'utf8', bomLength: 3 })
    assert.deepEqual(await valuesOf(file), [['café']])
})

test('UTF-16LE BOM HTML', async () => {
    const file = utf16le(small, true)
    assert.deepEqual(detectSource(file), { format: 'html', encoding: 'utf16le', bomLength: 2 })
    assert.deepEqual(await valuesOf(file), [['café']])
})

test('UTF-16BE BOM HTML', async () => {
    const file = utf16be(small, true)
    assert.deepEqual(detectSource(file), { format: 'html', encoding: 'utf16be', bomLength: 2 })
    assert.deepEqual(await valuesOf(file), [['café']])
})

test('UTF-16LE without BOM by NUL pattern', async () => {
    assert.deepEqual(detectSource(utf16le(small, false)), { format: 'html', encoding: 'utf16le', bomLength: 0 })
    assert.deepEqual(detectSource(utf16be(small, false)), { format: 'html', encoding: 'utf16be', bomLength: 0 })
    assert.deepEqual(await valuesOf(utf16le(`  \n${small}`, false)), [['café']])
})

test('UTF-32 BOM fails with UNSUPPORTED', async () => {
    for (const file of [Buffer.from([0xff, 0xfe, 0, 0, 0x3c, 0, 0, 0]), Buffer.from([0, 0, 0xfe, 0xff, 0, 0, 0, 0x3c])]) {
        const error = await failureOf(file)
        assert.equal(error.code, 'UNSUPPORTED')
        assert.match(error.message, /UTF-32/)
    }
})

test('meta charset windows-1252', async () => {
    const file = Buffer.concat([Buffer.from('<meta charset=windows-1252><table><tr><td>'), Buffer.from([0xe9, 0x80]), Buffer.from('</table>')])
    assert.equal(detectSource(file).encoding, 'windows-1252')
    assert.deepEqual(await valuesOf(file), [['é€']])
})

test('meta http-equiv charset', async () => {
    const file = Buffer.concat([
        Buffer.from('<meta http-equiv="Content-Type" content="text/html; charset=ISO-8859-1"><table><tr><td>'), Buffer.from([0xe9]), Buffer.from('</table>')
    ])
    assert.equal(detectSource(file).encoding, 'windows-1252')
    assert.deepEqual(await valuesOf(file), [['é']])
})

test('meta charset iso-2022-jp fails with UNSUPPORTED and the new hint', async () => {
    const error = await failureOf(Buffer.from('<meta charset="iso-2022-jp"><table><tr><td>a</table>'))
    assert.equal(error.code, 'UNSUPPORTED')
    assert.match(error.message, /text encoding "iso-2022-jp"/)
    assert.match(
        error.message,
        /The reader reads UTF-8, UTF-16, all the WHATWG single-byte encodings \(for example windows-1252 and ISO-8859-2\), Shift_JIS, EUC-JP, GBK, GB18030, Big5 and EUC-KR text\. Open the file in Excel and save it as \.xlsx\./
    )
})

test('meta charset shift_jis is detected', () => {
    assert.equal(detectSource(Buffer.from('<meta charset="shift_jis"><table><tr><td>a</table>')).encoding, 'shift_jis')
})

test('WHATWG labels of the supported encodings', () => {
    const labels: Array<[string, string]> = [
        ['sjis', 'shift_jis'], ['cp932', 'shift_jis'], ['cp936', 'gbk'], ['cp949', 'euc-kr'], ['cp950', 'big5'], ['windows-31j', 'shift_jis'], ['ms932', 'shift_jis'], ['x-euc-jp', 'euc-jp'], ['gb2312', 'gbk'], ['x-gbk', 'gbk'],
        ['GB18030', 'gb18030'], ['big5-hkscs', 'big5'], ['cn-big5', 'big5'], ['windows-949', 'euc-kr'], ['ks_c_5601-1987', 'euc-kr'],
        ['cp1250', 'windows-1250'], ['x-cp1251', 'windows-1251'], ['iso88591', 'windows-1252'], ['iso_8859-1:1987', 'windows-1252'],
        ['latin1', 'windows-1252'], ['unicode11utf8', 'utf8'], ['x-unicode20utf8', 'utf8'], ['csunicode', 'utf16le'], ['unicodefeff', 'utf16le'], ['iso-10646-ucs-2', 'utf16le']
    ]
    for (const [label, encoding] of labels) {
        assert.equal(labelEncoding(label), encoding, label)
        assert.equal(labelEncoding(`  ${label.toUpperCase()}\t`), encoding, label)
    }
    assert.equal(labelEncoding('unicodefffe'), 'utf16be')
    for (const label of ['iso-2022-jp', 'utf-32', 'x-user-defined', 'replacement', 'hz-gb-2312', '']) {
        assert.equal(labelEncoding(label), undefined, label)
    }
})

test('meta utf-16 without BOM reads as UTF-8', async () => {
    const file = Buffer.from('<meta charset="utf-16"><table><tr><td>café</td></tr></table>')
    assert.equal(detectSource(file).encoding, 'utf8')
    assert.deepEqual(await valuesOf(file), [['café']])
})

test('BOM wins over meta charset', async () => {
    const file = Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from('<meta charset="windows-1252"><table><tr><td>café</td></tr></table>')])
    assert.equal(detectSource(file).encoding, 'utf8')
    assert.deepEqual(await valuesOf(file), [['café']])
})

test('XML encoding declaration windows-1252', async () => {
    const file = Buffer.concat([
        Buffer.from('<?xml version="1.0" encoding="windows-1252"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="S"><Table><Row><Cell><Data ss:Type="String">'),
        Buffer.from([0xe9, 0x80]), Buffer.from('</Data></Cell></Row></Table></Worksheet></Workbook>')
    ])
    assert.deepEqual(detectSource(file), { format: 'spreadsheetml', encoding: 'windows-1252', bomLength: 0 })
    assert.deepEqual(await valuesOf(file), [['é€']])
})

test('XML without declaration is UTF-8', async () => {
    const file = Buffer.from('<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="S"><Table><Row><Cell><Data ss:Type="String">café</Data></Cell></Row></Table></Worksheet></Workbook>')
    assert.deepEqual(detectSource(file), { format: 'spreadsheetml', encoding: 'utf8', bomLength: 0 })
    assert.deepEqual(await valuesOf(file), [['café']])
})

test('undeclared HTML with invalid UTF-8 is windows-1252', async () => {
    const file = Buffer.concat([Buffer.from('<table><tr><td>caf'), Buffer.from([0xe9]), Buffer.from('</table>')])
    assert.equal(detectSource(file).encoding, 'windows-1252')
    assert.deepEqual(await valuesOf(file), [['café']])
})

test('undeclared HTML with valid UTF-8 is UTF-8', async () => {
    const file = Buffer.from('<table><tr><td>café 日</table>')
    assert.equal(detectSource(file).encoding, 'utf8')
    assert.deepEqual(await valuesOf(file), [['café 日']])
})

test('Workbook root is spreadsheetml', () => {
    const file = Buffer.from('<?xml version="1.0"?>\n<?mso-application progid="Excel.Sheet"?>\n<!-- c --><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"/>')
    assert.equal(detectSource(file).format, 'spreadsheetml')
})

test('ss-prefixed Workbook root is spreadsheetml', () => {
    assert.equal(detectSource(Buffer.from('<ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"/>')).format, 'spreadsheetml')
})

test('the workbook part of an .xlsx file fails with UNSUPPORTED', async () => {
    for (const namespace of ['http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main']) {
        const error = await failureOf(Buffer.from(`<?xml version="1.0"?>\n<workbook xmlns="${namespace}"><sheets><sheet name="A" sheetId="1"/></sheets></workbook>`))
        assert.equal(error.code, 'UNSUPPORTED')
        assert.match(error.message, /workbook part \(xl\/workbook\.xml\) of an \.xlsx file/)
    }
})

test('other XML root fails with M-XML', async () => {
    const error = await failureOf(Buffer.from('<?xml version="1.0"?><data><item/></data>'))
    assert.equal(error.code, 'UNSUPPORTED')
    assert.equal(error.message, 'The file is an XML file, but not a SpreadsheetML 2003 workbook. Open the file in a spreadsheet program and save it as .xlsx or .ods.')
})

test('text before the html tag is html', async () => {
    const file = Buffer.from('Report title\n<html><body><table><tr><td>1</td></tr></table></body></html>')
    assert.equal(detectSource(file).format, 'html')
    assert.deepEqual(await valuesOf(file), [[1]])
})

test('first line with a tab is tsv', async () => {
    const file = Buffer.from('a\tb\n1\t2\n')
    assert.deepEqual(detectSource(file), { format: 'tsv', encoding: 'utf8', bomLength: 0 })
    assert.deepEqual(await valuesOf(file), [['a', 'b'], [1, 2]])
})

test('comma text fails with M-CSV', async () => {
    for (const text of ['a,b\n1,2\n', 'a;b\n1;2\n']) {
        const error = await failureOf(Buffer.from(text))
        assert.equal(error.code, 'UNSUPPORTED')
        assert.equal(error.message, 'The file is comma-separated or semicolon-separated text, not a workbook. Use csvToXlsx, or the command convert with --from csv.')
    }
})

test('binary noise fails with NOT_ZIP', async () => {
    const error = await failureOf(Buffer.from([1, 2, 3, 4, 5, 6, 7, 8]))
    assert.equal(error.code, 'NOT_ZIP')
    assert.equal(error.message, 'The file is not a workbook. The reader opens .xlsx files, .xls files (Excel 97-2003), .ods files, HTML tables, SpreadsheetML 2003 files and tab-separated text.')
    assert.equal((await failureOf(Buffer.alloc(0))).code, 'NOT_ZIP')
})

test('Excel frameset fails with M-FRAMES', async () => {
    const file = Buffer.from('<html><head><meta name="Excel Workbook Frameset"></head><frameset><frame src="x_files/sheet001.htm"></frameset><script>var s = "<table><tr><td>1</td></tr></table>"</script></html>')
    const error = await failureOf(file)
    assert.equal(error.code, 'UNSUPPORTED')
    assert.match(error.message, /main page of an Excel web page with frames/)
    assert.match(error.message, /sheet001\.htm/)
})

test('HTML without a table fails with M-NO-TABLE', async () => {
    const error = await failureOf(Buffer.from('<html><body><p>no table</p></body></html>'))
    assert.equal(error.code, 'UNSUPPORTED')
    assert.equal(error.message, 'The file is an HTML page with no table. The reader reads the <table> elements of an HTML file.')
})

test('invalid UTF-8 bytes become U+FFFD', async () => {
    const file = Buffer.concat([
        Buffer.from('<meta charset=utf-8><table><tr><td>a'), Buffer.from([0xc0, 0x80]), Buffer.from('b'), Buffer.from([0xe2, 0x82]), Buffer.from('c'),
        Buffer.from([0xed, 0xa0, 0x80]), Buffer.from('d'), Buffer.from([0x80]), Buffer.from('</table>')
    ])
    const expected = Buffer.concat([Buffer.from('a'), Buffer.from([0xc0, 0x80]), Buffer.from('b'), Buffer.from([0xe2, 0x82]), Buffer.from('c'),
        Buffer.from([0xed, 0xa0, 0x80]), Buffer.from('d'), Buffer.from([0x80])]).toString('utf8')
    assert.deepEqual(await valuesOf(file), [[expected]])
    assert.ok(expected.includes('�'))
})

const xmlWithDeclaration = (label: string): Buffer => Buffer.from(`<?xml version="1.0" encoding="${label}"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="S"><Table><Row><Cell><Data ss:Type="String">a</Data></Cell></Row></Table></Worksheet></Workbook>`)
const bomUtf8 = Buffer.from([0xef, 0xbb, 0xbf])
const invalidUtf8Html = Buffer.concat([Buffer.from('<table><tr><td>'), Buffer.from([0xe9]), Buffer.from('</td></tr></table>')])
const validUtf8Html = Buffer.from('<table><tr><td>é</td></tr></table>')

const precedenceTable: Array<{ name: string, file: Buffer, option: string | undefined, encoding: string, bomLength: number }> = [
    { name: 'UTF-8 BOM beats meta and option', file: Buffer.concat([bomUtf8, Buffer.from('<meta charset="windows-1252"><table><tr><td>a</table>')]), option: 'shift_jis', encoding: 'utf8', bomLength: 3 },
    { name: 'UTF-16LE BOM beats the option', file: utf16le(small, true), option: 'utf-8', encoding: 'utf16le', bomLength: 2 },
    { name: 'UTF-16BE BOM beats the option', file: utf16be(small, true), option: 'big5', encoding: 'utf16be', bomLength: 2 },
    { name: 'option beats meta', file: Buffer.from('<meta charset="windows-1252"><table><tr><td>a</table>'), option: 'shift_jis', encoding: 'shift_jis', bomLength: 0 },
    { name: 'meta without option', file: Buffer.from('<meta charset="euc-kr"><table><tr><td>a</table>'), option: undefined, encoding: 'euc-kr', bomLength: 0 },
    { name: 'option beats an unknown meta label', file: Buffer.from('<meta charset="x-unknown"><table><tr><td>a</table>'), option: 'gbk', encoding: 'gbk', bomLength: 0 },
    { name: 'option beats the XML declaration', file: xmlWithDeclaration('windows-1252'), option: 'big5', encoding: 'big5', bomLength: 0 },
    { name: 'XML declaration without option', file: xmlWithDeclaration('gb18030'), option: undefined, encoding: 'gb18030', bomLength: 0 },
    { name: 'XML without declaration and with option', file: Buffer.from('<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"/>'), option: 'euc-jp', encoding: 'euc-jp', bomLength: 0 },
    { name: 'option beats the sniff of invalid UTF-8', file: invalidUtf8Html, option: 'utf-8', encoding: 'utf8', bomLength: 0 },
    { name: 'option beats the sniff of valid UTF-8', file: validUtf8Html, option: 'windows-1251', encoding: 'windows-1251', bomLength: 0 },
    { name: 'sniff of invalid UTF-8 without option', file: invalidUtf8Html, option: undefined, encoding: 'windows-1252', bomLength: 0 },
    { name: 'option for tab-separated text', file: Buffer.from('a\tb\n'), option: 'euc-kr', encoding: 'euc-kr', bomLength: 0 },
    { name: 'tab-separated text sniff', file: Buffer.from('a\tb\n'), option: undefined, encoding: 'utf8', bomLength: 0 },
    { name: 'UTF-16 without a BOM and with the same option', file: utf16le(small, false), option: 'utf-16le', encoding: 'utf16le', bomLength: 0 }
]

for (const row of precedenceTable) {
    test(`precedence: ${row.name}`, () => {
        const requested = row.option === undefined ? undefined : labelEncoding(row.option)
        const detected = detectSource(row.file, requested)
        assert.equal(detected.encoding, row.encoding)
        assert.equal(detected.bomLength, row.bomLength)
    })
}

test('precedence: a BOM, the option and the meta give the text of the BOM', async () => {
    const file = Buffer.concat([bomUtf8, Buffer.from('<meta charset="shift_jis"><table><tr><td>café</td></tr></table>')])
    assert.deepEqual(await valuesOf(file, 0, { encoding: 'big5' }), [['café']])
})

test('precedence: the option beats the meta in a full read', async () => {
    const file = Buffer.concat([Buffer.from('<meta charset="windows-1252"><table><tr><td>'), Buffer.from([0x93, 0xfa]), Buffer.from('</td></tr></table>')])
    assert.deepEqual(await valuesOf(file), [['“ú']])
    assert.deepEqual(await valuesOf(file, 0, { encoding: 'shift_jis' }), [['日']])
})
