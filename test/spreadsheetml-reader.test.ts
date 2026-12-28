import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { buildEncoded, ENCODED_CASES, encodedFileName } from './support/encoded-samples'
import * as fs from 'fs'
import * as path from 'path'
import { openWorkbook } from '../index'
import { cellData, failureOf, rowsOf, spreadsheetMl, valuesOf, worksheet } from './support/text-helpers'

const dateStyles = '<Styles><Style ss:ID="d"><NumberFormat ss:Format="Short Date"/></Style><Style ss:ID="n"><NumberFormat ss:Format="0.00"/></Style></Styles>'

test('sheets lists names and states in order', async () => {
    const file = spreadsheetMl(
        `<Worksheet ss:Name="One"><Table/></Worksheet>
         <Worksheet ss:Name="Two"><Table/><WorksheetOptions><Visible>SheetHidden</Visible></WorksheetOptions></Worksheet>
         <Worksheet ss:Name="Three"><Table/><WorksheetOptions><Visible>SheetVeryHidden</Visible></WorksheetOptions></Worksheet>
         <Worksheet><Table/></Worksheet>`)
    const workbook = await openWorkbook(file)
    try {
        assert.equal(workbook.format, 'spreadsheetml')
        assert.deepEqual(workbook.sheets, [
            { name: 'One', index: 0, state: 'visible', type: 'worksheet' },
            { name: 'Two', index: 1, state: 'hidden', type: 'worksheet' },
            { name: 'Three', index: 2, state: 'veryHidden', type: 'worksheet' },
            { name: 'Sheet4', index: 3, state: 'visible', type: 'worksheet' }
        ])
    } finally {
        await workbook.close()
    }
})

test('Row ss:Index makes a gap', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${cellData('String', 'a')}</Row><Row ss:Index="5">${cellData('String', 'b')}</Row><Row>${cellData('String', 'c')}</Row>`))
    assert.deepEqual(await rowsOf(file), [{ number: 1, values: ['a'] }, { number: 5, values: ['b'] }, { number: 6, values: ['c'] }])
})

test('blankRows fills the gap', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${cellData('String', 'a')}</Row><Row ss:Index="4">${cellData('String', 'b')}</Row>`))
    const rows = await rowsOf(file, undefined, { blankRows: true })
    assert.deepEqual(rows, [{ number: 1, values: ['a'] }, { number: 2, values: [] }, { number: 3, values: [] }, { number: 4, values: ['b'] }])
})

test('Row ss:Span makes a gap', async () => {
    const file = spreadsheetMl(worksheet(`<Row ss:Span="2">${cellData('String', 'a')}</Row><Row>${cellData('String', 'b')}</Row>`))
    assert.deepEqual(await rowsOf(file), [{ number: 1, values: ['a'] }, { number: 4, values: ['b'] }])
    assert.deepEqual((await rowsOf(file, undefined, { blankRows: true })).map(row => row.number), [1, 2, 3, 4])
})

test('Cell ss:Index', async () => {
    const file = spreadsheetMl(worksheet(`<Row><Cell ss:Index="3"><Data ss:Type="String">c</Data></Cell><Cell><Data ss:Type="String">d</Data></Cell><Cell ss:Index="2"><Data ss:Type="String">e</Data></Cell></Row>`))
    assert.deepEqual(await valuesOf(file), [[null, null, 'c', 'd', 'e']])
})

test('MergeAcross moves the next cell', async () => {
    const file = spreadsheetMl(worksheet(`<Row><Cell ss:MergeAcross="2"><Data ss:Type="String">a</Data></Cell><Cell><Data ss:Type="String">b</Data></Cell></Row>`))
    assert.deepEqual(await valuesOf(file), [['a', null, null, 'b']])
})

test('MergeDown is ignored', async () => {
    const file = spreadsheetMl(worksheet(`<Row><Cell ss:MergeDown="1"><Data ss:Type="String">a</Data></Cell></Row><Row><Cell><Data ss:Type="String">b</Data></Cell></Row>`))
    assert.deepEqual(await valuesOf(file), [['a'], ['b']])
})

test('Number, String, Boolean, Error', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${cellData('Number', '12.5')}${cellData('String', ' keep ')}${cellData('Boolean', '1')}${cellData('Boolean', '0')}${cellData('Error', '#DIV/0!')}<Cell><Data>no type</Data></Cell><Cell><Data ss:Type="String"></Data></Cell></Row>`))
    assert.deepEqual(await valuesOf(file), [[12.5, ' keep ', true, false, '#DIV/0!', 'no type', '']])
})

test('DateTime gives a Date', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${cellData('DateTime', '2021-03-15T00:00:00.000')}${cellData('DateTime', '2021-03-15T13:30:15.250')}${cellData('DateTime', 'not a date')}</Row>`))
    assert.deepEqual(await valuesOf(file, undefined, { dateTimeZone: 'utc' }), [[new Date(Date.UTC(2021, 2, 15)), new Date(Date.UTC(2021, 2, 15, 13, 30, 15, 250)), 'not a date']])
    assert.deepEqual(await valuesOf(file), [[new Date(2021, 2, 15), new Date(2021, 2, 15, 13, 30, 15, 250), 'not a date']])
})

test('DateTime with dates false gives the serial', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${cellData('DateTime', '2021-03-15T00:00:00.000')}${cellData('DateTime', '1900-02-29T00:00:00.000')}${cellData('DateTime', '1900-03-01T00:00:00.000')}</Row>`))
    assert.deepEqual(await valuesOf(file, undefined, { dates: false }), [[44270, 60, 61]])
})

test('time only gives 1899-12-30', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${cellData('DateTime', '1899-12-31T12:00:00.000')}</Row>`))
    assert.deepEqual(await valuesOf(file, undefined, { dateTimeZone: 'utc' }), [[new Date(Date.UTC(1899, 11, 30, 12))]])
    assert.deepEqual(await valuesOf(file, undefined, { dates: false }), [[0.5]])
})

test('Number with a date style gives a Date', async () => {
    const file = spreadsheetMl(worksheet(`<Row><Cell ss:StyleID="d"><Data ss:Type="Number">44270</Data></Cell><Cell ss:StyleID="n"><Data ss:Type="Number">44270</Data></Cell></Row>`), dateStyles)
    assert.deepEqual(await valuesOf(file, undefined, { dateTimeZone: 'utc' }), [[new Date(Date.UTC(2021, 2, 15)), 44270]])
    assert.deepEqual(await valuesOf(file, undefined, { dates: false }), [[44270, 44270]])
})

test('Row StyleID is the fallback style of its cells', async () => {
    const file = spreadsheetMl(worksheet(`<Row ss:StyleID="d"><Cell><Data ss:Type="Number">44270</Data></Cell><Cell ss:StyleID="n"><Data ss:Type="Number">44270</Data></Cell></Row>`), dateStyles)
    assert.deepEqual(await valuesOf(file, undefined, { dateTimeZone: 'utc' }), [[new Date(Date.UTC(2021, 2, 15)), 44270]])
})

test('style Parent chain', async () => {
    const styles = '<Styles><Style ss:ID="a"><NumberFormat ss:Format="Short Date"/></Style><Style ss:ID="b" ss:Parent="a"/><Style ss:ID="c" ss:Parent="b"/><Style ss:ID="x" ss:Parent="missing"/></Styles>'
    const file = spreadsheetMl(worksheet(`<Row><Cell ss:StyleID="c"><Data ss:Type="Number">44270</Data></Cell><Cell ss:StyleID="x"><Data ss:Type="Number">44270</Data></Cell></Row>`), styles)
    assert.deepEqual(await valuesOf(file, undefined, { dateTimeZone: 'utc' }), [[new Date(Date.UTC(2021, 2, 15)), 44270]])
})

test('Date1904 gives a date before 1904 as a date', async () => {
    const head = '<ExcelWorkbook xmlns="urn:schemas-microsoft-com:office:excel"><Date1904/></ExcelWorkbook>' + dateStyles
    const texts = ['1900-01-01', '1900-02-28', '1900-03-01T06:00:00', '1902-05-05', '1903-12-31T12:30:15.250', '1904-01-01']
    const file = spreadsheetMl(worksheet(`<Row>${texts.map(text => cellData('DateTime', text)).join('')}<Cell ss:StyleID="d"><Data ss:Type="Number">-606</Data></Cell></Row>`), head)
    assert.deepEqual(await valuesOf(file, undefined, { dateTimeZone: 'utc' }), [[
        new Date('1900-01-01T00:00:00Z'), new Date('1900-02-28T00:00:00Z'), new Date('1900-03-01T06:00:00Z'), new Date('1902-05-05T00:00:00Z'),
        new Date('1903-12-31T12:30:15.250Z'), new Date('1904-01-01T00:00:00Z'), -606
    ]])
    const serials = (await valuesOf(file, undefined, { dates: false }))[0] as number[]
    assert.deepEqual(serials.slice(0, 4), [-1460, -1402, -1400.75, -606])
})

test('Date1904', async () => {
    const head = '<ExcelWorkbook xmlns="urn:schemas-microsoft-com:office:excel"><Date1904/></ExcelWorkbook>' + dateStyles
    const file = spreadsheetMl(worksheet(`<Row><Cell ss:StyleID="d"><Data ss:Type="Number">1000</Data></Cell>${cellData('DateTime', '1904-01-02T00:00:00.000')}</Row>`), head)
    assert.deepEqual(await valuesOf(file, undefined, { dateTimeZone: 'utc' }), [[new Date(Date.UTC(1906, 8, 27)), new Date(Date.UTC(1904, 0, 2))]])
    assert.deepEqual(await valuesOf(file, undefined, { dates: false }), [[1000, 1]])
})

test('rich text Data is joined', async () => {
    const file = spreadsheetMl(worksheet(`<Row><Cell><Data ss:Type="String" xmlns="http://www.w3.org/TR/REC-html40">a <B>bold</B> and <I>it<U>alic</U></I>.</Data></Cell></Row>`))
    assert.deepEqual(await valuesOf(file), [['a bold and italic.']])
})

test('Comment Data is not the value', async () => {
    const file = spreadsheetMl(worksheet(`<Row><Cell><Data ss:Type="String">value</Data><Comment ss:Author="x"><ss:Data>comment</ss:Data></Comment></Cell><Cell><Comment><Data>only a comment</Data></Comment></Cell></Row>`))
    assert.deepEqual(await valuesOf(file), [['value']])
})

test('PhoneticText is ignored', async () => {
    const file = spreadsheetMl(worksheet(`<Row><Cell><Data ss:Type="String">base<PhoneticText>reading</PhoneticText>text</Data></Cell></Row>`))
    assert.deepEqual(await valuesOf(file), [['basetext']])
})

test('line break reference', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${cellData('String', 'one&#10;two&#xD;&#x0A;three &lt;&amp;&gt;&quot;&apos;')}</Row>`))
    assert.deepEqual(await valuesOf(file), [['one\ntwo\r\nthree <&>"\'']])
})

test('formula cell gives the cached value', async () => {
    const file = spreadsheetMl(worksheet(`<Row><Cell ss:Formula="=1+2"><Data ss:Type="Number">3</Data></Cell><Cell ss:HRef="http://x"><Data ss:Type="String">link</Data></Cell></Row>`))
    assert.deepEqual(await valuesOf(file), [[3, 'link']])
})

test('rows stops at the end of Table', async () => {
    const file = spreadsheetMl(`<Worksheet ss:Name="A"><Table><Row>${cellData('String', 'in')}</Row></Table><Row>${cellData('String', 'outside')}</Row></Worksheet>`)
    assert.deepEqual(await valuesOf(file), [['in']])
})

test('a worksheet without Table gives no rows', async () => {
    assert.deepEqual(await valuesOf(spreadsheetMl('<Worksheet ss:Name="A"><WorksheetOptions/></Worksheet>')), [])
})

test('NaN number fails with BAD_VALUE', async () => {
    const error = await failureOf(spreadsheetMl(worksheet(`<Row>${cellData('String', 'a')}${cellData('Number', 'abc')}</Row>`)))
    assert.equal(error.code, 'BAD_VALUE')
    assert.equal(error.message, 'Cell B1 is not valid: "abc" is not a number')
    assert.equal((await failureOf(spreadsheetMl(worksheet(`<Row>${cellData('Number', '')}</Row>`)))).code, 'BAD_VALUE')
})

test('maxTextChars counts SpreadsheetML text', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${cellData('String', 'abcdef')}${cellData('Error', '#N/A')}${cellData('Number', '1')}</Row>`))
    assert.deepEqual(await valuesOf(file, undefined, { maxTextChars: 10 }), [['abcdef', '#N/A', 1]])
    const error = await failureOf(file, { maxTextChars: 9 })
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /maxTextChars/)
})

test('prefixed elements and CDATA', async () => {
    const file = Buffer.from('<ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><ss:Worksheet ss:Name="P"><ss:Table><ss:Row><ss:Cell><ss:Data ss:Type="String"><![CDATA[a < b]]></ss:Data></ss:Cell></ss:Row></ss:Table></ss:Worksheet></ss:Workbook>')
    assert.deepEqual(await valuesOf(file), [['a < b']])
})

test('the root element must be Workbook', async () => {
    const hidden = `<!-- urn:schemas-microsoft-com:office:spreadsheet ${'x'.repeat(5000)} --><Other/>`
    const error = await failureOf(Buffer.from(hidden))
    assert.equal(error.code, 'BAD_XML')
    assert.equal(error.message, 'The file is not valid SpreadsheetML: the root element is "Other", not "Workbook".')
})

test('a surrogate pair written as two references is one character', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${cellData('String', 'a&#xD83D;&#xDE00;b')}</Row>`))
    assert.deepEqual(await valuesOf(file), [['a\u{1f600}b']])
    const lone = await failureOf(spreadsheetMl(worksheet(`<Row>${cellData('String', '&#xD83D;')}</Row>`)))
    assert.equal(lone.code, 'BAD_XML')
})

test('the pre-pass and the row pass agree when an attribute holds an end tag', async () => {
    const rows = `<Row><Cell ss:HRef="a&lt;/Table&gt;b" ss:Tip="</Table></Worksheet>">${cellData('String', 'one').slice(6, -7)}</Cell></Row><Row>${cellData('String', 'two')}</Row>`
    const file = spreadsheetMl(`<Worksheet ss:Name="First"><Table>${rows}</Table></Worksheet>${worksheet(`<Row>${cellData('String', 'next')}</Row>`, 'Second')}`)
    const workbook = await openWorkbook(file)
    try {
        assert.deepEqual(workbook.sheets.map(sheet => sheet.name), ['First', 'Second'])
    } finally {
        await workbook.close()
    }
    assert.deepEqual(await valuesOf(file, 0), [['one'], ['two']])
    assert.deepEqual(await valuesOf(file, 1), [['next']])
})

const encodedFixtures = path.join(__dirname, 'fixtures', 'read', 'text', 'encodings')

for (const caseData of ENCODED_CASES) {
    const built = buildEncoded(caseData, 'xml')

    test(`${caseData.name}: the XML declaration, with a character across the 64 KiB block`, async () => {
        const file = path.join(encodedFixtures, encodedFileName(caseData, 'xml'))
        assert.deepEqual(fs.readFileSync(file), built.bytes)
        assert.deepEqual(await valuesOf(file), built.rows)
        assert.deepEqual(await valuesOf(built.bytes), built.rows)
    })

    test(`${caseData.name}: the encoding option wins over a wrong declaration`, async () => {
        const wrong = Buffer.from(built.bytes.toString('latin1').replace(`encoding="${caseData.label}"`, 'encoding="utf-8"'), 'latin1')
        assert.deepEqual(await valuesOf(wrong, 0, { encoding: caseData.label }), built.rows)
    })

    test(`${caseData.name}: a declaration that the reader does not know does not matter when the option is set`, async () => {
        const unknown = Buffer.from(built.bytes.toString('latin1').replace(`encoding="${caseData.label}"`, 'encoding="x-unknown"'), 'latin1')
        assert.equal((await failureOf(unknown)).code, 'UNSUPPORTED')
        assert.deepEqual(await valuesOf(unknown, 0, { encoding: caseData.label }), built.rows)
    })
}
