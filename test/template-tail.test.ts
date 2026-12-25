import { test } from 'node:test'
import * as fs from 'node:fs'
import * as path from 'node:path'
import * as assert from 'node:assert/strict'
import { strFromU8, unzipSync } from 'fflate'
import { openTemplate, XlsxReadError } from '../index'
import { buildPackage, collect, CT, inline, MAIN_NS, rels, REL_NS } from './support/build-template'

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const WORKSHEET_TYPE = `${CT}.spreadsheetml.worksheet+xml`
const BELOW_ROWS = `<row r="5">${inline('A5', '{{a}}')}${inline('B5', '{{b}}')}</row><row r="9"><c r="A9"><v>1</v></c></row>`

function workbook(rows: string, tail: string): Buffer {
    const parts: Record<string, string> = {
        'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="1"/></workbook>`,
        'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
        'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheetData>${rows}</sheetData>${tail}</worksheet>`
    }
    return buildPackage({ overrides: { 'xl/worksheets/sheet1.xml': WORKSHEET_TYPE }, parts })
}

async function fillSheet(source: Buffer, spanned: boolean): Promise<string> {
    const template = await openTemplate(source, { area: { sheet: 'Data', cell: 'A5' } })
    try {
        const sink = collect()
        const writer = template.createWriter(sink.stream)
        const rows = []
        for (let index = 0; index < 3; index++) rows.push({ cells: spanned ? [{ value: 'x', colspan: 2 }] : [{ value: 'x' }, { value: 'y' }] })
        await writer.writeRows(rows)
        await writer.end()
        return strFromU8(unzipSync(sink.buffer())['xl/worksheets/sheet1.xml'])
    } finally {
        await template.close()
    }
}

async function fillObjects(rows: string): Promise<void> {
    const template = await openTemplate(workbook(rows, ''), { area: { sheet: 'Data', cell: 'A5' } })
    try {
        const writer = template.createWriter(collect().stream)
        await writer.writeObjects([{ a: 1 }])
        await writer.end()
    } finally {
        await template.close()
    }
}

function tailOf(sheet: string): string {
    return sheet.substring(sheet.indexOf('</sheetData>') + '</sheetData>'.length).replace(/<mergeCells[\s\S]*?<\/mergeCells>/, '')
}

const CONDITIONAL = '<conditionalFormatting sqref="A9:A9"><cfRule type="expression" dxfId="0" priority="1"><formula>$A$9&gt;0</formula></cfRule></conditionalFormatting>'
const ROW_BREAKS = '<rowBreaks count="1" manualBreakCount="1"><brk id="9" max="16383" man="1"/></rowBreaks>'
const EXTENSION = `<extLst><ext uri="{78C0D931-6437-4328-A701-670A4F4D3A73}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="2" id="{00000000-0000-0000-0000-000000000001}"><xm:f>$A$9&gt;0</xm:f></x14:cfRule><xm:sqref>A9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`

const TAILS: Array<[string, string]> = [
    ['conditionalFormatting', CONDITIONAL],
    ['dataValidations', '<dataValidations count="1"><dataValidation type="list" sqref="A9:A10"><formula1>$A$9:$A$10</formula1></dataValidation></dataValidations>'],
    ['hyperlinks', '<hyperlinks><hyperlink ref="A9" location="Data!A9"/></hyperlinks>'],
    ['rowBreaks', ROW_BREAKS],
    ['colBreaks', '<colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks>'],
    ['printOptions', '<printOptions horizontalCentered="1"/>'],
    ['pageMargins', '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'],
    ['ignoredErrors', '<ignoredErrors><ignoredError sqref="A9" formula="1"/></ignoredErrors>'],
    ['protectedRanges and autoFilter', '<protectedRanges><protectedRange sqref="A9:B9" name="r"/></protectedRanges><autoFilter ref="A9:B10"/><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/>'],
    ['extLst x14 ranges', EXTENSION]
]

for (const [label, tail] of TAILS) {
    test(`tail ${label}: the references are the same with and without added merges`, async () => {
        const source = workbook(BELOW_ROWS, tail)
        const plain = await fillSheet(source, false)
        const spanned = await fillSheet(source, true)
        assert.ok(spanned.includes('<mergeCells count="3">'), spanned)
        assert.ok(!plain.includes('<mergeCells'), plain)
        assert.equal(tailOf(spanned), tailOf(plain))
    })
}

test('conditional format with merges added: the range and the formula both move', async () => {
    const sheet = await fillSheet(workbook(BELOW_ROWS, CONDITIONAL), true)
    assert.ok(sheet.includes('sqref="A11"'), sheet)
    assert.ok(sheet.includes('<formula>$A$11&gt;0</formula>'), sheet)
    assert.ok(sheet.indexOf('<mergeCells') < sheet.indexOf('<conditionalFormatting'), sheet)
})

test('row break with merges added: the break id moves', async () => {
    const sheet = await fillSheet(workbook(BELOW_ROWS, ROW_BREAKS), true)
    assert.ok(sheet.includes('<brk id="11"'), sheet)
})

test('a row number that is not an integer from 1 to 1,048,576 is refused', async () => {
    for (const given of ['0', '1048577', '1.5', 'x']) {
        const rows = `<row r="5">${inline('A5', '{{a}}')}</row><row r="${given}"><c><v>1</v></c></row>`
        await assert.rejects(fillObjects(rows), (error: XlsxReadError) => error.code === 'BAD_VALUE' && error.message.includes(`"${given}"`), given)
    }
})

test('a row with more than 16,384 cells is refused, and one with 16,384 passes', async () => {
    const cells = '<c><v>1</v></c>'.repeat(16384)
    const area = `<row r="5">${inline('A5', '{{a}}')}</row>`
    await fillObjects(`${area}<row r="6">${cells}</row>`)
    await assert.rejects(fillObjects(`${area}<row r="6">${cells}<c><v>1</v></c></row>`), (error: XlsxReadError) => error.code === 'LIMIT' && error.message.includes('16384'))
})

test('an Excel-saved template with a conditional format and a row break below the area moves both when the rows add merges', async () => {
    const source = fs.readFileSync(path.join(__dirname, 'fixtures', 'template', 'tail.xlsx'))
    const spanned = await fillTemplateSheet(source, true)
    const plain = await fillTemplateSheet(source, false)
    assert.match(spanned, /<\/sheetData><mergeCells count="3">/)
    assert.match(spanned, /<conditionalFormatting sqref="A11">/)
    assert.match(spanned, /<formula>\$A\$11&gt;0<\/formula>/)
    assert.match(spanned, /<brk id="10"/)
    const tail = (xml: string) => xml.slice(xml.indexOf('</sheetData>')).replace(/<mergeCells[^]*?<\/mergeCells>/, '')
    assert.equal(tail(spanned), tail(plain))
})

async function fillTemplateSheet(source: Buffer, spanned: boolean): Promise<string> {
    const template = await openTemplate(source)
    try {
        const sink = collect()
        const writer = template.createWriter(sink.stream)
        const rows = []
        for (let index = 0; index < 3; index++) rows.push({ cells: spanned ? [{ value: 'x', colspan: 2 }] : [{ value: 'x' }, { value: 'y' }] })
        await writer.writeRows(rows)
        await writer.end()
        return strFromU8(unzipSync(sink.buffer())['xl/worksheets/sheet1.xml'])
    } finally {
        await template.close()
    }
}

test('an empty string keeps the template cell in writeRows and writeObjects, like null', async () => {
    const rows = `<row r="5">${inline('A5', '{{a}}')}${inline('B5', 'KEEP')}<c r="C5"><f>A5*2</f></c></row>`
    for (const given of ['', null]) {
        const template = await openTemplate(workbook(rows, ''), { area: { sheet: 'Data', cell: 'A5' } })
        try {
            const sink = collect()
            const writer = template.createWriter(sink.stream)
            await writer.writeRows([{ cells: [{ value: 1 }, { value: given }, { value: given }] }])
            await writer.end()
            const sheet = strFromU8(unzipSync(sink.buffer())['xl/worksheets/sheet1.xml'])
            assert.match(sheet, /KEEP/, `value ${JSON.stringify(given)} keeps B5`)
            assert.match(sheet, /<f>A5\*2<\/f>/, `value ${JSON.stringify(given)} keeps the formula of C5`)
        } finally {
            await template.close()
        }
    }
})

test('an empty string with a formula or a link is not a keep', async () => {
    const rows = `<row r="5">${inline('A5', '{{a}}')}${inline('B5', 'KEEP')}${inline('C5', 'KEEPC')}</row>`
    const template = await openTemplate(workbook(rows, ''), { area: { sheet: 'Data', cell: 'A5' } })
    try {
        const sink = collect()
        const writer = template.createWriter(sink.stream)
        await writer.writeRows([{ cells: [{ value: 1 }, { value: '', formula: 'A5+1' }, { value: '', link: 'https://example.com' }] }])
        await writer.end()
        const files = unzipSync(sink.buffer())
        const sheet = strFromU8(files['xl/worksheets/sheet1.xml'])
        assert.doesNotMatch(sheet, /KEEP/)
        assert.match(sheet, /<f>A5\+1<\/f>/)
        assert.match(sheet, /<f>HYPERLINK\(&quot;https:\/\/example\.com&quot;/)
    } finally {
        await template.close()
    }
})

test('a shared formula index that is not a whole number gives BAD_VALUE, and a shared formula without an index stays legal', async () => {
    for (const si of ['1.5', '-2']) {
        const rows = `<row r="5">${inline('A5', '{{a}}')}</row><row r="9"><c r="B9"><f t="shared" ref="B9:B10" si="${si}">A9*2</f></c></row>`
        await assert.rejects(fillObjects(rows), (error: XlsxReadError) => error.code === 'BAD_VALUE' && error.message.includes(`"${si}"`), si)
    }
    await fillObjects(`<row r="5">${inline('A5', '{{a}}')}</row><row r="9"><c r="B9"><f t="shared" ref="B9:B10">A9*2</f></c></row>`)
})

test('protected ranges move with the inserted rows, and a range on the area row grows', async () => {
    const template = await openTemplate(workbook(
        `<row r="2">${inline('A2', '{{a}}')}</row><row r="3"><c r="A3"><v>1</v></c></row>`,
        '<protectedRanges><protectedRange sqref="A3" name="below"/><protectedRange sqref="A2" name="area"/></protectedRanges>'
    ), { area: { sheet: 'Data', cell: 'A2' } })
    try {
        const sink = collect()
        const writer = template.createWriter(sink.stream)
        await writer.writeObjects([{ a: 1 }, { a: 2 }, { a: 3 }, { a: 4 }])
        await writer.end()
        const sheet = strFromU8(unzipSync(sink.buffer())['xl/worksheets/sheet1.xml'])
        assert.deepEqual(sheet.match(/<protectedRange [^>]*>/g), ['<protectedRange sqref="A6" name="below"/>', '<protectedRange sqref="A2:A5" name="area"/>'])
    } finally {
        await template.close()
    }
})
