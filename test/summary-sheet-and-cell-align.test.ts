import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { CellStyle, createXlsxWriter, xlsxToCsv, xlsxToJson } from '../index'
import { buildXlsx, sheetXml } from './support/build-xlsx'
import { CollectingWritable } from './support/convert-helpers'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function chartSheetFirst(): Buffer {
    return buildXlsx(sheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>name</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Ann</t></is></c></row>'), {
        extraParts: {
            'xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Chart1" sheetId="1" r:id="rId9"/><sheet name="Data" sheetId="2" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
                + `<Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>`
                + `<Relationship Id="rId9" Type="${REL}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>`,
            'xl/chartsheets/sheet1.xml': `<chartsheet xmlns="${MAIN}"/>`
        }
    })
}

test('xlsxToCsv names the sheet that it read when a chart sheet is first', async () => {
    const file = chartSheetFirst()
    const sink = new CollectingWritable()
    const summary = await xlsxToCsv(file, sink)
    assert.equal(sink.text, 'name\r\nAnn\r\n')
    assert.deepEqual(summary, { rows: 2, sheet: 'Data' })
    assert.deepEqual(await xlsxToCsv(file, new CollectingWritable(), { sheet: 'Data' }), { rows: 2, sheet: 'Data' })
    assert.deepEqual(await xlsxToCsv(file, new CollectingWritable(), { sheet: 1 }), { rows: 2, sheet: 'Data' })
})

test('xlsxToJson names the sheet that it read when a chart sheet is first', async () => {
    const sink = new CollectingWritable()
    const summary = await xlsxToJson(chartSheetFirst(), sink)
    assert.deepEqual(JSON.parse(sink.text), [{ name: 'Ann' }])
    assert.deepEqual(summary, { rows: 1, sheet: 'Data' })
})

test('the summary names the first sheet of a normal workbook, as before', async () => {
    const file = buildXlsx(sheetXml('<row r="1"><c r="A1"><v>1</v></c></row>'))
    assert.deepEqual(await xlsxToCsv(file, new CollectingWritable()), { rows: 1, sheet: 'Data' })
})

test('a cell style with a bad verticalAlign is an Error', async () => {
    for (const verticalAlign of ['middle', 'Top', '']) {
        const writer = createXlsxWriter(new CollectingWritable())
        const style = { verticalAlign } as unknown as CellStyle
        await assert.rejects(
            writer.writeRows([{ cells: [{ value: 'a', style }] }]).then(() => writer.end()),
            /^Error: Cell style: verticalAlign must be "top", "center" or "bottom"$/
        )
    }
})

test('a cell style with top, center or bottom works', async () => {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink)
    await writer.writeRows([{ cells: [
        { value: 'a', style: { verticalAlign: 'top' } },
        { value: 'b', style: { verticalAlign: 'center' } },
        { value: 'c', style: { verticalAlign: 'bottom' } }
    ] }])
    await writer.end()
    assert.ok(sink.bytes.length > 0)
})
