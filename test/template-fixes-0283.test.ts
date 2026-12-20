import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openTemplate, TemplateError, XlsxReadError } from '../index'
import { buildPackage, collect, CT, fullTemplate, inline, MAIN_NS, rels, REL_NS } from './support/build-template'

const WORKSHEET_TYPE = `${CT}.spreadsheetml.worksheet+xml`

function sheetPackage(sheets: string[]): Buffer {
    const entries = sheets.map((_, index) => `<sheet name="S${index + 1}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`).join('')
    const relations = sheets.map((_, index) => `<Relationship Id="rId${index + 1}" Type="${REL_NS}/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`).join('')
    const parts: Record<string, string> = {
        'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets>${entries}</sheets><calcPr calcId="1"/></workbook>`,
        'xl/_rels/workbook.xml.rels': rels(relations)
    }
    const overrides: Record<string, string> = {}
    for (let index = 0; index < sheets.length; index++) {
        const name = `xl/worksheets/sheet${index + 1}.xml`
        parts[name] = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheetData>${sheets[index]}</sheetData></worksheet>`
        overrides[name] = WORKSHEET_TYPE
    }
    return buildPackage({ overrides, parts })
}

function edited(source: Buffer, edits: Record<string, [string, string][]>): Buffer {
    const files = unzipSync(source)
    for (const [part, pairs] of Object.entries(edits)) {
        let text = strFromU8(files[part])
        for (const [from, to] of pairs) {
            assert.ok(text.includes(from), `${part} has ${from}`)
            text = text.split(from).join(to)
        }
        files[part] = strToU8(text)
    }
    return Buffer.from(zipSync(files))
}

const OUTSIDE_ROW = 'xl/worksheets/sheet1.xml has a cell with a {{key}} text outside a row'

test('a {{key}} cell outside a row element is BAD_XML at open', async () => {
    const marker = inline('A1', '{{a}}')
    const cases: [string, string][] = [
        ['no row', `${marker}<row r="5">${inline('A5', '{{b}}')}</row>`],
        ['after a self-closing row', `<row r="1"/>${marker}`],
        ['after an empty row', `<row r="1"></row>${marker}`]
    ]
    for (const [label, rows] of cases) {
        await assert.rejects(openTemplate(sheetPackage([rows])),
            (error: XlsxReadError) => error.code === 'BAD_XML' && error.message === OUTSIDE_ROW, label)
    }
})

test('a {{key}} cell inside a row, and a plain cell outside a row, still open', async () => {
    const template = await openTemplate(sheetPackage([`<c r="A1"><v>1</v></c><row r="5">${inline('A5', '{{a}}')}</row>`]))
    await template.close()
})

test('a row without r after row 1,048,576 is BAD_VALUE in the fill of a sheet without an area', async () => {
    const area = `<row r="5">${inline('A5', '{{a}}')}</row>`
    const other = `<row r="1"><c r="A1"><f>S1!A6</f></c></row><row r="1048576"><c r="A1048576"><v>1</v></c></row><row><c><v>2</v></c></row>`
    const template = await openTemplate(sheetPackage([area, other]))
    let failure: unknown
    try {
        const sink = collect()
        const writer = template.createWriter(sink.stream)
        await writer.writeObjects([{ a: 1 }, { a: 2 }])
        await writer.end()
    } catch (error) {
        failure = error
    } finally {
        await template.close()
    }
    assert.ok(failure instanceof XlsxReadError, String(failure))
    assert.equal(failure.code, 'BAD_VALUE')
    assert.equal(failure.message, 'The sheet "S2" has a row with the number "1048577".')
})

const NO_DATA_ROW = 'The table Sales has no data row. The library repeats the first data row. Fix: add one data row to the table.'

test('a table row count that is not a whole number from 0 to 1,048,576 is NO_AREA', async () => {
    const source = fullTemplate()
    const cases: [string, string, string][] = [
        ['huge header count', '9223372036854774784', '0'],
        ['huge totals count', '1', '9223372036854774784'],
        ['header count past the sheet', '1048577', '0'],
        ['totals count past the sheet', '1', '1048577'],
        ['fraction', '1.5', '0'],
        ['text', 'many', '0'],
        ['negative header count', '-4', '0'],
        ['exponent past the sheet', '1e30', '0']
    ]
    for (const [label, header, totals] of cases) {
        const changed = edited(source, { 'xl/tables/table1.xml': [['ref="A4:C5"', `ref="A2000:C2001" headerRowCount="${header}" totalsRowCount="${totals}"`]] })
        await assert.rejects(openTemplate(changed, { area: { table: 'Sales' } }),
            (error: TemplateError) => error.code === 'NO_AREA' && error.message === NO_DATA_ROW, label)
    }
})

test('table row counts inside the sheet keep the area, and a bad table that is not the area does not stop the open', async () => {
    const changed = edited(fullTemplate(), { 'xl/tables/table1.xml': [['ref="A4:C5"', 'ref="A2000:C2003" headerRowCount="2" totalsRowCount="1"']] })
    const template = await openTemplate(changed, { area: { table: 'Sales' } })
    assert.equal(template.areas[0].row, 2002)
    await template.close()

    const other = edited(fullTemplate(), { 'xl/tables/table1.xml': [['ref="A4:C5"', 'ref="A4:C5" headerRowCount="x"']] })
    const opened = await openTemplate(other, { area: { sheet: 'Data', cell: 'A5' } })
    await opened.close()
})

test('the shared formula budget is spent across sheets', async () => {
    const master = Array.from({ length: 500 }, (_, index) => `A${index + 1}`).join('+')
    const children = 500
    const sheet = (marker: boolean): string => {
        let rows = `<row r="1"><c r="B1"><f t="shared" ref="B1:B${children + 1}" si="0">${master}</f></c></row>`
        for (let row = 2; row <= children + 1; row++) rows += `<row r="${row}"><c r="B${row}"><f t="shared" si="0"/></c></row>`
        if (marker) rows += `<row r="${children + 5}">${inline(`A${children + 5}`, '{{x}}')}</row>`
        return rows
    }
    const limit = 2_000_000
    const one = await openTemplate(sheetPackage([sheet(true)]), { maxUncompressedBytes: limit })
    await one.close()
    await assert.rejects(openTemplate(sheetPackage([sheet(true), sheet(false), sheet(false)]), { maxUncompressedBytes: limit }),
        (error: XlsxReadError) => error.code === 'LIMIT' && error.message.includes('shared formulas') && error.message.includes('maxUncompressedBytes'))
})
