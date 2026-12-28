import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { buildEncoded, ENCODED_CASES, encodedFileName } from './support/encoded-samples'
import * as fs from 'fs'
import * as path from 'path'
import { openWorkbook, readObjects } from '../index'
import { failureOf, rowsOf, table, valuesOf } from './support/text-helpers'

const fixtures = path.join(__dirname, 'fixtures', 'read', 'text')

test('one sheet for each table', async () => {
    const file = Buffer.from('<table><tr><td>a</td></tr></table><p>x</p><table><tr><td>b</td></tr></table>')
    const workbook = await openWorkbook(file)
    try {
        assert.equal(workbook.format, 'html')
        assert.deepEqual(workbook.sheets, [{ name: 'Table1', index: 0, state: 'visible', type: 'worksheet' }, { name: 'Table2', index: 1, state: 'visible', type: 'worksheet' }])
    } finally {
        await workbook.close()
    }
    assert.deepEqual(await valuesOf(file, 'Table2'), [['b']])
})

test('nested table is its own sheet and not in the outer cell', async () => {
    const file = fs.readFileSync(path.join(fixtures, 'nested-layout.xls'))
    assert.deepEqual(await valuesOf(file, 0), [['before after', 'side']])
    assert.deepEqual(await valuesOf(file, 1), [['Name', 'Qty'], ['bolt', 10]])
})

test('table in table without a cell is a sibling', async () => {
    const file = Buffer.from('<table><tr><td>a</td></tr><table><tr><td>b</td></tr></table></table>')
    assert.deepEqual(await valuesOf(file, 0), [['a']])
    assert.deepEqual(await valuesOf(file, 1), [['b']])
})

test('unclosed td and tr close at the next td or tr', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>a<td>b<tr><td>c<td>d')), [['a', 'b'], ['c', 'd']])
})

test('implied tr for a td outside a row', async () => {
    assert.deepEqual(await valuesOf(Buffer.from('<table><td>a</td><td>b</td><tr><td>c</td></tr></table>')), [['a', 'b'], ['c']])
})

test('unclosed table at end of file gives its rows', async () => {
    assert.deepEqual(await valuesOf(Buffer.from('<table><tr><td>a</td></tr><tr><td>b')), [['a'], ['b']])
})

test('th is a cell', async () => {
    assert.deepEqual(await valuesOf(table('<tr><th>H1</th><th>H2</th></tr><tr><td>1</td><td>2</td></tr>')), [['H1', 'H2'], [1, 2]])
})

test('thead tbody tfoot in document order', async () => {
    assert.deepEqual(await valuesOf(fs.readFileSync(path.join(fixtures, 'sections.xls'))), [['foot'], ['head'], ['body1'], ['body2']])
})

test('caption is not a row', async () => {
    assert.deepEqual(await rowsOf(table('<caption>Title</caption><tr><td>a</td></tr>')), [{ number: 1, values: ['a'] }])
})

test('colspan pads nulls', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td colspan=3>a</td><td>b</td></tr><tr><td>c</td></tr>')), [['a', null, null, 'b'], ['c']])
})

test('rowspan covers the next rows', async () => {
    const file = fs.readFileSync(path.join(fixtures, 'spans.xls'))
    assert.deepEqual(await valuesOf(file), [['Group', null, 'Total'], ['A', 'B'], [1, 2, 3]])
    assert.deepEqual(await valuesOf(table('<tr><td rowspan=2>a</td><td>b</td></tr><tr><td>c</td></tr><tr><td>d</td></tr>')), [['a', 'b'], [null, 'c'], ['d']])
})

test('colspan 100000 clamps to 1000', async () => {
    const rows = await valuesOf(table('<tr><td colspan=100000>a</td><td>b</td></tr>'))
    assert.equal(rows[0].length, 1001)
    assert.equal(rows[0][1000], 'b')
})

test('rowspan 1000000000 clamps and costs no memory per row', async () => {
    let body = '<tr><td rowspan=1000000000>a</td><td>x</td></tr>'
    for (let index = 0; index < 5000; index++) body += '<tr><td>y</td></tr>'
    const rows = await valuesOf(table(body))
    assert.equal(rows.length, 5001)
    assert.deepEqual(rows[1], [null, 'y'])
    assert.deepEqual(rows[5000], [null, 'y'])
})

test('br is a line break', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>a<br>b<br/>c<br />\n d <br> <p>e</p><div>f</div><li>g</td></tr>')), [['a\nb\nc\nd\ne\nf\ng']])
    assert.deepEqual(await valuesOf(table('<tr><td><br>a<br></td></tr>')), [['a']])
    assert.deepEqual(await valuesOf(table('<tr><td><p>a</p>b</td><td><div>x</div><span>y</span></td><td><ul><li>a</li></ul>b</td><td><p>a</p></td></tr>')), [['a\nb', 'x\ny', 'a\nb', 'a']])
    assert.deepEqual(await valuesOf(table('<tr><td><p>a</p><br>b</td><td><p>a<br></p> b</td><td>a<table><tr><td><p>in</p></td></tr></table>b</td></tr>')), [['a\n\nb', 'a\nb', 'ab']])
})

test('whitespace and nbsp collapse', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>  a \t\r\n b&nbsp;&nbsp;c\u00a0 d  </td></tr>')), [['a b c d']])
})

test('empty cell is null', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td></td><td>a</td><td>&nbsp;</td><td> </td></tr><tr></tr>')), [[null, 'a'], []])
})

test('named, decimal and hex references', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>&amp;&lt;&gt;&quot;&apos;&eacute;&euro;&#65;&#x42;&#x1F600;&nbsp;x</td></tr>')), [['&<>"\'\u00e9\u20acAB\ud83d\ude00 x']])
})

test('unknown reference stays literal', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>&unknown; &amp &#xZZ; &#; &lol9; a&b</td></tr>')), [['&unknown; & &#xZZ; &#; &lol9; a&b']])
})

test('the reader decodes the WHATWG names, and references without a semicolon', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>&le;&ge;&ne;&infin;&alpha;&check;&rArr;&hearts; &AMP &copy x &#169 y &#x41z</td></tr>')), [['\u2264\u2265\u2260\u221e\u03b1\u2713\u21d2\u2665 & \u00a9 x \u00a9 y Az']])
    assert.deepEqual(await valuesOf(table('<tr><td title="a&copy=1">&hearts</td></tr>')), [['&hearts']])
})

test('C1 numeric reference maps through windows-1252', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>&#128;&#x93;&#150;</td></tr>')), [['\u20ac\u201c\u2013']])
})

test('script style and comments are skipped', async () => {
    assert.deepEqual(await valuesOf(fs.readFileSync(path.join(fixtures, 'hidden-tables.xls'))), [['real']])
    assert.deepEqual(await valuesOf(table('<tr><td>a<!-- hidden --><script>x = "</td><td>"</script>b<style>td{}</style></td></tr>')), [['ab']])
})

test('types false gives text', async () => {
    const file = table('<tr><td>12</td><td>TRUE</td><td>2021-03-15</td><td>1,234</td></tr>')
    assert.deepEqual(await valuesOf(file, undefined, { types: false }), [['12', 'TRUE', '2021-03-15', '1,234']])
})

test('leading zero stays text', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>007</td><td>0</td><td>0.5</td><td>00.5</td></tr>')), [['007', 0, 0.5, '00.5']])
})

test('12 digits stay text', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>12345678901</td><td>123456789012</td><td>0012345678901234</td></tr>')), [[12345678901, '123456789012', '0012345678901234']])
})

test('grouped number is a number', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>1,234.56</td><td>-1,000</td><td>12,34</td></tr>')), [[1234.56, -1000, '12,34']])
})

test('decimal comma stays text', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>1.234,56</td><td>(1,234.56)</td><td>Rp 1.000</td><td>12%</td><td>1.2346E+12</td></tr>')), [['1.234,56', '(1,234.56)', 'Rp 1.000', '12%', '1.2346E+12']])
})

test('TRUE and FALSE', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>TRUE</td><td>FALSE</td><td>true</td><td>False</td></tr>')), [[true, false, 'true', 'False']])
})

test('ISO date gives a Date', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>2021-03-15</td><td>2021-03-15 13:30</td><td>2021-03-15T13:30:15.5</td></tr>'), undefined, { dateTimeZone: 'utc' }),
        [[new Date(Date.UTC(2021, 2, 15)), new Date(Date.UTC(2021, 2, 15, 13, 30)), new Date(Date.UTC(2021, 2, 15, 13, 30, 15, 500))]])
    assert.deepEqual(await valuesOf(table('<tr><td>2021-03-15</td></tr>'), undefined, { dates: false }), [['2021-03-15']])
})

test('dd/mm/yyyy stays text', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>15/03/2021</td><td>03/15/2021</td></tr>')), [['15/03/2021', '03/15/2021']])
})

const erp = path.join(fixtures, 'erp-excel-html.xls')

test('x:num with a date class gives a Date', async () => {
    const rows = await valuesOf(fs.readFileSync(erp), undefined, { dateTimeZone: 'utc' })
    assert.deepEqual(rows[0], [1234.5, '00123', new Date(Date.UTC(2021, 2, 15))])
})

test('x:num with dates false gives a number', async () => {
    const rows = await valuesOf(fs.readFileSync(erp), undefined, { dates: false })
    assert.deepEqual(rows[0], [1234.5, '00123', 44270])
})

test('x:str wins', async () => {
    assert.deepEqual((await valuesOf(fs.readFileSync(erp)))[1][0], '007')
    assert.deepEqual(await valuesOf(table('<tr><td x:str>12</td><td x:str="">13</td></tr>')), [['12', '13']])
})

test('x:bool', async () => {
    assert.deepEqual((await valuesOf(fs.readFileSync(erp)))[1][1], true)
    assert.deepEqual(await valuesOf(table('<tr><td x:bool="0">x</td><td x:bool>FALSE</td><td x:bool="maybe">m</td></tr>')), [[false, false, 'm']])
})

test('x:err', async () => {
    assert.deepEqual((await valuesOf(fs.readFileSync(erp)))[1][2], '#DIV/0!')
    assert.deepEqual(await valuesOf(table('<tr><td x:err>#N/A</td></tr>')), [['#N/A']])
})

test('class mso-number-format text keeps 00123', async () => {
    const html = '<style>.t{mso-number-format:"\\@"} td.n{mso-number-format:"0.00"}</style><table><tr><td class=t>00123</td><td class=t>45</td><td class=n x:num>7</td></tr></table>'
    assert.deepEqual(await valuesOf(Buffer.from(html)), [['00123', '45', 7]])
})

test('td and th element defaults of mso-number-format', async () => {
    const html = '<style>td{mso-number-format:"\\@"} th{mso-number-format:General}</style><table><tr><th>12</th><td>34</td></tr></table>'
    assert.deepEqual(await valuesOf(Buffer.from(html)), [[12, '34']])
})

test('inline mso-number-format wins over the class', async () => {
    const html = '<style>.t{mso-number-format:"\\@"}</style><table><tr><td class=t style="mso-number-format:General">12</td><td style="mso-number-format:\'\\@\'">13</td></tr></table>'
    assert.deepEqual(await valuesOf(Buffer.from(html)), [[12, '13']])
})

test('vnd.ms-excel.numberformat', async () => {
    assert.deepEqual((await valuesOf(fs.readFileSync(erp)))[2], ['00456', '0099', 2500.75])
})

test('external stylesheet is not loaded', async () => {
    const html = '<link rel=stylesheet href="stylesheet.css"><table><tr><td class=xl65>00123</td><td class=xl65>45</td></tr></table>'
    assert.deepEqual(await valuesOf(Buffer.from(html)), [['00123', 45]])
})

test('Excel web sheet001.htm reads the display text', async () => {
    const file = fs.readFileSync(path.join(fixtures, 'excel-web', 'excel-web_files', 'sheet001.htm'))
    assert.deepEqual(await valuesOf(file), [['Name', 'Amount', 'Date'], ['caf\u00e9', 1234.5, '15/03/2021'], ['line\nbreak']])
})

test('NUL becomes U+FFFD', async () => {
    assert.deepEqual(await valuesOf(Buffer.from('<table><tr><td>a\u0000b&#0;c</td><td title="x\u0000">d</td></tr></table>')), [['a\ufffdb\ufffdc', 'd']])
})

test('maxTextChars counts HTML text', async () => {
    const file = table('<tr><td>abcdef</td><td>12</td><td>ghi</td></tr>')
    assert.deepEqual(await valuesOf(file, undefined, { maxTextChars: 9 }), [['abcdef', 12, 'ghi']])
    await assert.rejects(valuesOf(file, undefined, { maxTextChars: 8 }), { name: 'XlsxReadError', code: 'LIMIT', message: /maxTextChars/ })
})

test('a reference is expanded once', async () => {
    assert.deepEqual(await valuesOf(table('<tr><td>&amp;lt; &amp;#65;</td></tr>')), [['&lt; &#65;']])
})

test('Excel fixtures: bank statement in windows-1252', async () => {
    const file = fs.readFileSync(path.join(fixtures, 'bank-statement-1252.xls'))
    assert.deepEqual(await valuesOf(file, 0), [['Account', '0012345678901234'], ['Period', '01/03/2021 - 31/03/2021']])
    assert.deepEqual(await valuesOf(file, 1), [
        ['Date', 'Description', 'Amount', 'Note'],
        ['15/03/2021', 'Caf\u00e9 Paris\nsecond line', 1234.56],
        ['16/03/2021', 'Total \u20ac 100', -5]
    ])
})

test('the same table in five encodings gives the same rows', async () => {
    const expected = [['caf\u00e9', '\u65e5\u672c\u8a9e', '\ud83d\ude00'], [1, 2.5, 'x']]
    for (const name of ['utf8-no-meta.xls', 'utf8-bom.xls', 'utf16le-bom.xls', 'utf16be-bom.xls', 'utf16le-no-bom.xls']) {
        assert.deepEqual(await valuesOf(fs.readFileSync(path.join(fixtures, name))), expected, name)
    }
})

test('a path source and a stream source read the same rows', async () => {
    const file = path.join(fixtures, 'utf16le-bom.xls')
    const fromPath = await valuesOf(file)
    const { Readable } = await import('stream')
    const fromStream = await valuesOf(Readable.from([fs.readFileSync(file)]))
    assert.deepEqual(fromStream, fromPath)
})

test('the hidden supportMisalignedColumns row of an Excel web page is not a row', async () => {
    const file = fs.readFileSync(path.join(fixtures, 'excel-web', 'excel-web_files', 'sheet001.htm'))
    const objects: unknown[] = []
    for await (const object of readObjects(file)) objects.push(object)
    assert.equal(objects.length, 2)
    assert.deepEqual(objects[1], { Name: 'line\nbreak' , Amount: null, Date: null })
})

test('only the Excel spacer row is skipped', async () => {
    const spacer = "<tr height=0 style='display:none'><td></td><td></td></tr>"
    assert.deepEqual(await valuesOf(table(`<tr><td>a</td></tr>${spacer}`)), [['a']])
    assert.deepEqual(await rowsOf(table(`<tr><td>a</td></tr>${spacer}<tr><td>b</td></tr>`)), [{ number: 1, values: ['a'] }, { number: 2, values: ['b'] }])
    assert.deepEqual(await valuesOf(table("<tr><td>a</td></tr><tr height=0 style='display:none'><td>hidden data</td></tr>")), [['a'], ['hidden data']])
    assert.deepEqual(await valuesOf(table("<tr><td>a</td></tr><tr style='display:none'><td></td></tr>")), [['a'], []])
    assert.deepEqual(await valuesOf(table('<tr><td>a</td></tr><tr height=0><td></td></tr>')), [['a'], []])
})

test('an unclosed attribute quote fails and does not drop the rest of the file', async () => {
    const error = await failureOf(table('<tr><td>a</td></tr><tr><td title="open>b</td></tr><tr><td>c</td></tr>'))
    assert.equal(error.code, 'BAD_XML')
    assert.match(error.message, /closing quote/)
})

test('an unclosed comment, script, style, plaintext or declaration fails', async () => {
    const tails = ['<!-- no end', '<script>var x = 1', '<style>td { }', '<plaintext>', '<textarea>x', '<title>x']
    for (const tail of tails) {
        const error = await failureOf(Buffer.from(`<table><tr><td>a</td></tr></table>${tail}<table><tr><td>b</td></tr></table>`))
        assert.equal(error.code, 'BAD_XML', tail)
        assert.match(error.message, /ends inside/, tail)
    }
})

test('a declaration that has no end at the end of the file fails', async () => {
    const error = await failureOf(Buffer.from('<table><tr><td>a</td></tr></table><!DOCTYPE html'))
    assert.equal(error.code, 'BAD_XML')
})

test('unclosed td, tr, table and a truncated tag at the end of the file stay lenient', async () => {
    assert.deepEqual(await valuesOf(Buffer.from('<table><tr><td>a<td>b<tr><td>c')), [['a', 'b'], ['c']])
    assert.deepEqual(await valuesOf(Buffer.from('<table><tr><td>a</td></tr></table><div')), [['a']])
    assert.deepEqual(await valuesOf(Buffer.from('<table><tr><td>a</td></tr></table><!-- done --><script>1</script>')), [['a']])
})


for (const caseData of ENCODED_CASES) {
    const built = buildEncoded(caseData, 'html')
    const file = path.join(fixtures, 'encodings', encodedFileName(caseData, 'html'))

    test(`${caseData.name}: the file matches the builder, and the character crosses the 64 KiB block`, () => {
        assert.deepEqual(fs.readFileSync(file), built.bytes)
        assert.equal(built.bytes[built.boundaryOffset], Buffer.from(caseData.boundary[0].replace(/\s+/g, ''), 'hex')[0])
    })

    test(`${caseData.name}: <meta charset> from a path, a Buffer and a stream`, async () => {
        const options = { types: false }
        assert.deepEqual(await valuesOf(file, 0, options), built.rows)
        assert.deepEqual(await valuesOf(built.bytes, 0, options), built.rows)
        assert.deepEqual(await valuesOf(fs.createReadStream(file), 0, options), built.rows)
    })

    test(`${caseData.name}: the encoding option wins over a wrong <meta charset>`, async () => {
        const declared = `charset="${caseData.label}"`
        const wrong = Buffer.from(built.bytes.toString('latin1').replace(declared, 'charset="utf-8"'), 'latin1')
        assert.notDeepEqual(wrong, built.bytes)
        const text = wrong
        assert.deepEqual(await valuesOf(text, 0, { types: false, encoding: caseData.label }), built.rows)
    })
}

test('the encoding option accepts WHATWG labels in any case and with spaces', async () => {
    const file = Buffer.from('<table><tr><td>', 'latin1')
    const sjis = Buffer.concat([file, Buffer.from([0x93, 0xfa, 0x96, 0x7b]), Buffer.from('</td></tr></table>')])
    for (const label of ['Shift_JIS', ' SJIS ', 'windows-31J', 'x-sjis', 'MS_KANJI']) {
        assert.deepEqual(await valuesOf(sjis, 0, { encoding: label }), [['日本']], label)
    }
})

test('a bad encoding label throws a TypeError before the source opens', async () => {
    for (const label of ['iso-2022-jp', 'utf-32', 'x-user-defined', '', 'nonsense', 5 as unknown as string]) {
        await assert.rejects(() => openWorkbook(Buffer.from('<table></table>'), { encoding: label }), (error: Error) => {
            assert.ok(error instanceof TypeError)
            assert.equal(error.message, 'encoding must be a supported text encoding label')
            return true
        })
    }
})

test('the encoding option has no effect on an .xlsx file', async () => {
    const { buildXlsx, sheetXml } = require('./support/build-xlsx') as typeof import('./support/build-xlsx')
    const xlsx = buildXlsx(sheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>café</t></is></c></row>'))
    assert.deepEqual(await valuesOf(xlsx, 0, { encoding: 'shift_jis' }), [['café']])
})

test('WHATWG aliases of the old encodings: iso88591, csunicode, unicodefffe', async () => {
    const latin = Buffer.concat([Buffer.from('<meta charset="iso88591"><table><tr><td>'), Buffer.from([0xe9]), Buffer.from('</td></tr></table>')])
    assert.deepEqual(await valuesOf(latin), [['é']])
    const big = Buffer.from('<table><tr><td>é</td></tr></table>', 'utf16le')
    big.swap16()
    assert.deepEqual(await valuesOf(Buffer.concat([Buffer.from([0xfe, 0xff]), big]), 0, { encoding: 'UTF-16' }), [['é']])
    assert.deepEqual(await valuesOf(big, 0, { encoding: 'unicodefffe' }), [['é']])
    assert.deepEqual(await valuesOf(Buffer.from('<table><tr><td>é</td></tr></table>', 'utf16le'), 0, { encoding: 'csunicode' }), [['é']])
})
