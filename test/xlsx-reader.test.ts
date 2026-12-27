import { after, test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable } from 'stream'
import { createXlsxWriter, formula, link, openWorkbook, readObjects, readRows } from '../index'
import './support/late-code'
import { isDateFormatCode, serialToDate } from '../src/read-values'
import { SharedStringTable } from '../src/shared-strings'
import { buildXlsx, sharedStringsXml, sheetXml } from './support/build-xlsx'

const fixtures = path.join(__dirname, 'fixtures', 'read')

const madeFolders: string[] = []

after(() => {
    for (const folder of madeFolders) fs.rmSync(folder, { recursive: true, force: true })
})

function temporaryPath(name: string): string {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-read-test-'))
    madeFolders.push(folder)
    return path.join(folder, name)
}

async function collect(source: Parameters<typeof readRows>[0], options: Parameters<typeof readRows>[1] = {}) {
    const rows: { number: number, values: unknown[] }[] = []
    for await (const row of readRows(source, options)) rows.push(row)
    return rows
}

test('round trip: a plain file from our writer reads back equal', async () => {
    const file = temporaryPath('plain.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'Orders' })
    await writer.writeObjects([
        { id: 1, name: 'Alpha & <Beta>', paid: true, amount: 9.5 },
        { id: 2, name: 'café ☃', paid: false, amount: -0.25 },
        { id: 3, name: '', paid: true, amount: 1e21 }
    ], [
        { key: 'id', header: 'ID', type: 'number' },
        { key: 'name', header: 'Name' },
        { key: 'paid', header: 'Paid', type: 'boolean' },
        { key: 'amount', header: 'Amount', type: 'number' }
    ])
    await writer.end()
    const rows = await collect(file, { sheet: 'Orders' })
    assert.deepEqual(rows[0], { number: 1, values: ['ID', 'Name', 'Paid', 'Amount'] })
    assert.deepEqual(rows[1].values, [1, 'Alpha & <Beta>', true, 9.5])
    assert.deepEqual(rows[2].values, [2, 'café ☃', false, -0.25])
    assert.equal(rows[3].values[0], 3)
    assert.equal(rows[3].values[3], 1e21)
})

for (const dateTimeZone of ['local', 'utc'] as const) {
    test(`round trip: dates in the ${dateTimeZone} time zone give the same Date`, async () => {
        const file = temporaryPath(`dates-${dateTimeZone}.xlsx`)
        const writer = createXlsxWriter(file, { dateTimeZone })
        const moment = new Date(Date.UTC(2024, 2, 5, 10, 20, 30, 250))
        const day = new Date(Date.UTC(1999, 11, 31, 0, 0, 0))
        await writer.writeObjects([{ moment, day }], [{ key: 'moment', type: 'datetime' }, { key: 'day', type: 'date' }])
        await writer.end()
        const rows = await collect(file, { dateTimeZone })
        assert.equal((rows[1].values[0] as Date).getTime(), moment.getTime())
        assert.equal((rows[1].values[1] as Date).getTime(), day.getTime())
        const serials = await collect(file, { dates: false })
        assert.equal(typeof serials[1].values[0], 'number')
    })
}

test('round trip: several sheets, formulas with saved results and links', async () => {
    const file = temporaryPath('multi.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'First' })
    await writer.writeObjects([{ a: 1, total: formula('A2*2', 2), site: link('https://example.com', 'Open') }])
    await writer.addSheet('Second')
    await writer.writeObjects([{ x: 'only' }])
    await writer.end()
    const workbook = await openWorkbook(file)
    assert.deepEqual(workbook.sheets, [
        { name: 'First', index: 0, state: 'visible', type: 'worksheet' },
        { name: 'Second', index: 1, state: 'visible', type: 'worksheet' }
    ])
    const first: unknown[][] = []
    for await (const row of workbook.rows('First')) first.push(row.values)
    assert.equal(first[1][0], 1)
    assert.equal(first[1][1], 2)
    assert.equal(first[1][2], 'Open')
    const second: unknown[][] = []
    for await (const row of workbook.rows(1)) second.push(row.values)
    assert.deepEqual(second, [['x'], ['only']])
    await workbook.close()
})

test('inline strings, rich text and entities', async () => {
    const sheet = sheetXml(
        '<row r="1"><c r="A1" t="inlineStr"><is><r><t>a</t></r><r><t xml:space="preserve"> b</t></r><rPh><t>skip</t></rPh></is></c>'
        + '<c r="B1" t="inlineStr"><is><t>x&amp;y&lt;&#65;&#x42;_x000D_</t></is></c></row>')
    const rows = await collect(buildXlsx(sheet))
    assert.deepEqual(rows[0].values, ['a b', 'x&y<AB\r'])
})

test('cell types: boolean, error, formula string and ISO date text', async () => {
    const sheet = sheetXml(
        '<row r="1"><c r="A1" t="b"><v>1</v></c><c r="B1" t="b"><v>0</v></c><c r="C1" t="e"><v>#DIV/0!</v></c>'
        + '<c r="D1" t="str"><f>A1</f><v>text</v></c><c r="E1" t="d"><v>2024-03-05T10:00:00</v></c><c r="F1"><f>1+1</f><v>2</v></c><c r="G1" s="0"/></row>')
    const rows = await collect(buildXlsx(sheet), { dateTimeZone: 'utc' })
    assert.deepEqual(rows[0].values, [true, false, '#DIV/0!', 'text', new Date(Date.UTC(2024, 2, 5, 10)), 2])
})

test('missing row and cell references are counted, blankRows fills the gaps', async () => {
    const sheet = sheetXml('<row><c><v>1</v></c><c><v>2</v></c></row><row r="4"><c r="C4"><v>3</v></c></row><row/>')
    const file = buildXlsx(sheet)
    const plain = await collect(file)
    assert.deepEqual(plain, [
        { number: 1, values: [1, 2] },
        { number: 4, values: [null, null, 3] },
        { number: 5, values: [] }
    ])
    const blanks = await collect(file, { blankRows: true })
    assert.deepEqual(blanks.map(row => row.number), [1, 2, 3, 4, 5])
    assert.deepEqual(blanks[1].values, [])
})

test('blankRows does not build a list for a very large gap', async () => {
    const sheet = sheetXml('<row r="1"><c r="A1"><v>1</v></c></row><row r="1000000"><c r="A1000000"><v>2</v></c></row>')
    let count = 0
    let last = 0
    for await (const row of readRows(buildXlsx(sheet), { blankRows: true })) {
        count++
        last = row.number
        if (count === 10) break
    }
    assert.equal(count, 10)
    assert.equal(last, 10)
})

test('the 1904 date system and styles decide dates', async () => {
    const styles = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="0.00&quot;d&quot;"/><numFmt numFmtId="165" formatCode="[h]:mm"/></numFmts>'
        + '<cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/><xf numFmtId="165"/></cellXfs></styleSheet>'
    const sheet = sheetXml('<row r="1"><c r="A1" s="0"><v>1</v></c><c r="B1" s="1"><v>0</v></c><c r="C1" s="2"><v>1</v></c><c r="D1" s="3"><v>1.5</v></c></row>')
    const rows = await collect(buildXlsx(sheet, { styles, date1904: true }), { dateTimeZone: 'utc' })
    assert.deepEqual(rows[0].values, [1, new Date(Date.UTC(1904, 0, 1)), 1, new Date(Date.UTC(1904, 0, 2, 12))])
})

test('a workbookPr element in the extension list does not reset the 1904 date system', async () => {
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const workbook = `<?xml version="1.0"?><workbook xmlns="${main}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:x15="urn:x15"><workbookPr date1904="1"/>`
        + '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><extLst><ext uri="{1}"><x15:workbookPr chartTrackingRefBase="1"/></ext></extLst></workbook>'
    const styles = `<styleSheet xmlns="${main}"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>`
    const sheet = sheetXml('<row r="1"><c r="A1" s="1"><v>0</v></c></row>')
    const rows = await collect(buildXlsx(sheet, { styles, extraParts: { 'xl/workbook.xml': workbook } }), { dateTimeZone: 'utc' })
    assert.deepEqual(rows[0].values, [new Date(Date.UTC(1904, 0, 1))])
})

test('date format detection', () => {
    for (const code of ['yyyy-mm-dd', 'h:mm', 'd/m/yy', '[h]:mm:ss', '[mm]:ss', 'dd"th"', 'mmm d, yyyy', '[$-409]d mmmm']) {
        assert.equal(isDateFormatCode(code), true, code)
    }
    for (const code of ['General', '0.00', '#,##0', '0.00%', '@', '0 "days"', '0\\m', '[Red]0.0', '"d"0', '0.00E+00']) {
        assert.equal(isDateFormatCode(code), false, code)
    }
})

test('serial numbers: the 1900 leap-year error and the range', () => {
    assert.equal(serialToDate(1, false, 'utc')?.toISOString(), '1900-01-01T00:00:00.000Z')
    assert.equal(serialToDate(59, false, 'utc')?.toISOString(), '1900-02-28T00:00:00.000Z')
    assert.equal(serialToDate(61, false, 'utc')?.toISOString(), '1900-03-01T00:00:00.000Z')
    assert.equal(serialToDate(25569, false, 'utc')?.toISOString(), '1970-01-01T00:00:00.000Z')
    assert.equal(serialToDate(-1, false, 'utc'), undefined)
    assert.equal(serialToDate(3000000, false, 'utc'), undefined)
})

test('readObjects: header row, empty and duplicate names, extra cells', async () => {
    const sheet = sheetXml(
        '<row r="2"><c r="A2" t="inlineStr"><is><t>skip me</t></is></c></row>'
        + '<row r="3"><c r="A3" t="inlineStr"><is><t>name</t></is></c><c r="C3" t="inlineStr"><is><t>name</t></is></c><c r="D3"><v>7</v></c></row>'
        + '<row r="4"><c r="A4"><v>1</v></c><c r="B4"><v>2</v></c><c r="C4"><v>3</v></c><c r="D4"><v>4</v></c><c r="E4"><v>5</v></c></row>'
        + '<row r="5"/><row r="6"><c r="A6"><v>9</v></c></row>')
    const objects = []
    for await (const object of readObjects(buildXlsx(sheet), { headerRow: 3 })) objects.push(object)
    assert.deepEqual(objects, [
        { name: 1, B: 2, name_2: 3, 7: 4 },
        { name: 9, B: null, name_2: null, 7: null }
    ])
    const first = []
    for await (const object of readObjects(buildXlsx(sheet))) first.push(object)
    assert.deepEqual(first, [{ 'skip me': 'name' }, { 'skip me': 1 }, { 'skip me': 9 }])
})

test('readObjects keeps a __proto__ header as a plain key', async () => {
    const sheet = sheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>__proto__</t></is></c></row><row r="2"><c r="A2"><v>1</v></c></row>')
    for await (const object of readObjects(buildXlsx(sheet))) {
        assert.equal(Object.getPrototypeOf(object), Object.prototype)
        assert.equal(Object.getOwnPropertyDescriptor(object, '__proto__')?.value, 1)
    }
})

test('sources: path, Buffer, Uint8Array and Readable give the same rows', async () => {
    const file = temporaryPath('sources.xlsx')
    const writer = createXlsxWriter(file)
    await writer.writeObjects([{ a: 'x', b: 2 }])
    await writer.end()
    const expected = await collect(file)
    const buffer = fs.readFileSync(file)
    assert.deepEqual(await collect(buffer), expected)
    assert.deepEqual(await collect(new Uint8Array(buffer)), expected)
    assert.deepEqual(await collect(fs.createReadStream(file)), expected)
    assert.deepEqual(await collect(Readable.from([buffer.subarray(0, 100), buffer.subarray(100)])), expected)
})

test('a sheet with a different file name and shared strings through relationships', async () => {
    const rows = await collect(buildXlsx(sheetXml('<row r="1"><c r="A1" t="s"><v>1</v></c><c r="B1" t="s"><v>0</v></c></row>'), {
        sharedStrings: sharedStringsXml(['zero', 'one'])
    }))
    assert.deepEqual(rows[0].values, ['one', 'zero'])
})

test('chart sheets and sheets with no part are listed with their type, and the default sheet is the first worksheet', async () => {
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const file = buildXlsx(sheetXml('<row r="1"><c r="A1"><v>5</v></c></row>'), {
        extraParts: {
            'xl/workbook.xml': `<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="Chart1" sheetId="1" r:id="rId9"/>` +
                `<sheet name="Data" sheetId="2" r:id="rId1"/><sheet name=" " sheetId="3" state="veryHidden" r:id=""/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
                `<Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/>` +
                `<Relationship Id="rId9" Type="${rel}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>`,
            'xl/chartsheets/sheet1.xml': `<chartsheet xmlns="${main}"/>`
        }
    })
    const workbook = await openWorkbook(file)
    try {
        assert.deepEqual(workbook.sheets, [
            { name: 'Chart1', index: 0, state: 'visible', type: 'chartsheet' },
            { name: 'Data', index: 1, state: 'visible', type: 'worksheet' },
            { name: ' ', index: 2, state: 'veryHidden', type: 'other' }
        ])
        await assert.rejects(workbook.rows('Chart1').next(), { code: 'UNSUPPORTED', message: 'The sheet "Chart1" is a chart sheet. It has no rows.' })
        await assert.rejects(workbook.rows(2).next(), { code: 'UNSUPPORTED', message: /The sheet " " is not a worksheet\. It is a macro sheet, a dialog sheet or a sheet with no part/ })
    } finally {
        await workbook.close()
    }
    assert.deepEqual(await collect(file), [{ number: 1, values: [5] }])
})

test('a sheet element with id and r:id reads the relationship from r:id', async () => {
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const file = buildXlsx(sheetXml('<row r="1"><c r="A1"><v>7</v></c></row>'), {
        extraParts: {
            'xl/workbook.xml': `<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="Data" sheetId="1" id="rId2" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
                `<Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/>` +
                `<Relationship Id="rId2" Type="${rel}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>`
        }
    })
    assert.deepEqual(await collect(file), [{ number: 1, values: [7] }])
})

const fixtureCases = ['hand-namespaced-deflate', 'hand-stored', 'hand-zip64', 'hand-descriptors']
for (const name of fixtureCases) {
    test(`fixture ${name}: prefixes, rich text, escapes, 1904 dates, absolute targets`, async () => {
        const file = path.join(fixtures, `${name}.xlsx`)
        const workbook = await openWorkbook(file)
        assert.deepEqual(workbook.sheets, [
            { name: 'Data', index: 0, state: 'visible', type: 'worksheet' },
            { name: 'Second', index: 1, state: 'veryHidden', type: 'worksheet' }
        ])
        const rows = []
        for await (const row of workbook.rows('Data', { dateTimeZone: 'utc' })) rows.push(row)
        assert.deepEqual(rows[0].values, ['plain', 'rich text', 'line\rbreak & <tag> AB', '_x0041_ and \u{1F600}'])
        assert.deepEqual(rows[1].values, [
            null, 'inline', true, '#DIV/0!', 'from formula', new Date(Date.UTC(2024, 2, 5, 10)),
            new Date(Date.UTC(1904, 0, 1)), new Date(Date.UTC(1904, 0, 2, 12))
        ])
        assert.deepEqual(rows[2], { number: 4, values: [2] })
        const second = []
        for await (const row of workbook.rows('Second')) second.push(row)
        assert.deepEqual(second, [{ number: 2, values: [42] }])
        await workbook.close()
    })
}

test('fixture openpyxl: shared strings, styles, dates and a hidden sheet', async () => {
    const workbook = await openWorkbook(path.join(fixtures, 'openpyxl.xlsx'))
    assert.deepEqual(workbook.sheets.map(sheet => [sheet.name, sheet.state]), [['Orders', 'visible'], ['Hidden data', 'hidden']])
    const rows = []
    for await (const row of workbook.rows('Orders', { dateTimeZone: 'utc' })) rows.push(row)
    assert.deepEqual(rows[1].values, ['Alpha', 3, 9.5, true, new Date(Date.UTC(2024, 2, 5)), new Date(Date.UTC(2024, 2, 5, 10, 20, 30)), 0.25, 1234.5])
    assert.deepEqual(rows[2].values.slice(4, 6), [new Date(Date.UTC(1999, 11, 31)), new Date(Date.UTC(2000, 0, 1))])
    assert.equal(rows[3].values[7], 'café ☃')
    assert.deepEqual(rows[4], { number: 6, values: ['after a gap'] })
    const hidden = []
    for await (const row of workbook.rows('Hidden data')) hidden.push(row.values)
    assert.deepEqual(hidden, [['x', 'x'], [1, 2, 3]])
    await workbook.close()
})

test('fixture openpyxl 1904: dates use the 1904 system', async () => {
    const rows = await collect(path.join(fixtures, 'openpyxl-1904.xlsx'), { dateTimeZone: 'utc' })
    assert.deepEqual(rows[1].values, [new Date(Date.UTC(2024, 2, 5)), new Date(Date.UTC(2024, 2, 5, 12))])
})

test('fixture exceljs: rich text, formula results and dates', async () => {
    const rows = await collect(path.join(fixtures, 'exceljs.xlsx'), { dateTimeZone: 'utc' })
    assert.deepEqual(rows[1].values, ['Rich', 2, new Date(Date.UTC(2024, 2, 5, 10, 20, 30)), true, 4])
    assert.deepEqual(rows[2].values, ['bold and plain', 7, new Date(Date.UTC(1999, 11, 31)), false, 14])
})

test('fixture SheetJS: booleans and dates', async () => {
    const rows = await collect(path.join(fixtures, 'sheetjs.xlsx'), { dateTimeZone: 'utc' })
    assert.deepEqual(rows[1].values.slice(0, 3), ['x', 1.25, true])
    assert.ok(rows[1].values[3] instanceof Date)
    assert.equal((rows[1].values[3] as Date).getUTCFullYear(), 2024)
    assert.equal((rows[2].values[3] as Date).getUTCMonth(), 1)
})

test('the shared string table keeps text across chunks and reports its size', () => {
    const table = new SharedStringTable(1 << 30)
    const expected: string[] = []
    for (let index = 0; index < 5000; index++) {
        const text = index % 7 === 0 ? '' : `string ${index} ${'x'.repeat(index % 50)}`
        expected.push(text)
        table.add(text)
    }
    table.finish()
    for (let index = 0; index < expected.length; index++) assert.equal(table.get(index), expected[index])
    assert.equal(table.get(5000), undefined)
    let chars = 0
    for (const text of expected) chars += text.length
    assert.equal(table.bytes, chars * 2 + 5000 * 6)
})

test('a surrogate pair written as two references is one character in an .xlsx file', async () => {
    const sheet = sheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>a&#xD83D;&#xDE00;b&#55357;&#56832;</t></is></c></row>')
    const rows = await collect(buildXlsx(sheet))
    assert.deepEqual(rows[0].values, ['a\u{1f600}b\u{1f600}'])
    const lone = sheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>&#xD83D;</t></is></c></row>')
    await assert.rejects(collect(buildXlsx(lone)), { code: 'BAD_XML' })
})

test('an end tag before the root element fails with BAD_XML', async () => {
    const sheet = `</a>${sheetXml('<row r="1"><c r="A1"><v>1</v></c></row>')}`
    await assert.rejects(collect(buildXlsx(sheet)), { code: 'BAD_XML' })
})

test('readObjects: many equal header names get suffixes in linear time', async () => {
    const header = '<td>a_3</td>' + '<td>a</td>'.repeat(16383)
    const data = '<td>1</td>'.repeat(16384)
    const html = Buffer.from(`<table><tr>${header}</tr><tr>${data}</tr></table>`)
    const started = Date.now()
    const workbook = await openWorkbook(html)
    try {
        let keys: string[] = []
        for await (const object of workbook.objects()) keys = Object.keys(object)
        assert.equal(keys.length, 16384)
        assert.deepEqual(keys.slice(0, 4), ['a_3', 'a', 'a_2', 'a_4'])
                assert.equal(new Set(keys).size, 16384)
    } finally {
        await workbook.close()
    }
    assert.ok(Date.now() - started < 2000, `took ${Date.now() - started} ms`)
})

test('tags after the sheet data do not make rows', async () => {
    const controls = '<controls><control><controlPr><anchor><from><xdr:col>1</xdr:col><xdr:row>1</xdr:row></from><to><xdr:col>1</xdr:col><xdr:row>2</xdr:row></to></anchor></controlPr></control></controls>'
    const file = buildXlsx('<?xml version="1.0"?><worksheet xmlns:xdr="urn:xdr"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' + controls + '</worksheet>')
    const rows = await collect(file)
    assert.deepEqual(rows, [{ number: 1, values: [1] }])
})
