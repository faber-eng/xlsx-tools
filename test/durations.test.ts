import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { CellValue, FormulaValue, openWorkbook, readRows, xlsToXlsx, xlsxToCsv, xlsxToJson } from '../index'
import { isDateFormatCode, isDurationFormatCode, readsAsDate, readsBuiltinAsDate } from '../src/read-values'
import { buildXls, cell } from './support/build-xls'
import { buildXlsx, sheetXml } from './support/build-xlsx'
import { CollectingWritable } from './support/convert-helpers'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const DAYS = [0, 0.5, 1, 1.5, 60.5, -0.25]

const codes: [string, boolean][] = [
    ['[h]:mm', true], ['[hh]:mm:ss', true], ['[H]:MM', true], ['[mm]:ss', true], ['[ss].00', true], ['[Red][h]:mm', true], ['[<1]h:mm;[h]:mm', true],
    ['[h]:mm;-[h]:mm;"no days"', true], ['[h]" days"', true], ['[h]\\d', true], ['[h]_d', true], ['[h]:mm;@', true], ['[h]"open', true],
    ['yyyy-mm-dd [h]:mm', false], ['[h]:mm;yyyy', false], ['d [h]', false], ['[h]:mm D', false], ['h:mm', false], ['mm:ss', false], ['[hm]', false], ['[]', false],
    ['"[h]"0', false], ['\\[h]', false], ['0.00', false], ['General', false], ['', false], ['[h', false]
]

test('a number format with [h], [m] or [s] and no date is a duration format', () => {
    for (const [code, expected] of codes) {
        assert.equal(isDurationFormatCode(code), expected, code)
        if (expected) assert.equal(isDateFormatCode(code), true, `${code}: the template scan does not change`)
        if (expected) assert.equal(readsAsDate(code), false, code)
    }
    for (const id of [14, 22, 45, 47]) assert.equal(readsBuiltinAsDate(id), true, String(id))
    for (const id of [0, 46, 49]) assert.equal(readsBuiltinAsDate(id), false, String(id))
})

function xlsxOf(numFmts: string, formatId: number, date1904: boolean): Buffer {
    const styles = `<styleSheet xmlns="${MAIN}">${numFmts}<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="${formatId}"/></cellXfs></styleSheet>`
    let cells = ''
    DAYS.forEach((value, index) => { cells += `<c r="${'ABCDEF'[index]}1" s="1"><v>${value}</v></c>` })
    return buildXlsx(sheetXml(`<row r="1">${cells}<c r="G1" s="1"><f>A1+1.5</f><v>1.5</v></c></row>`), { styles, date1904 })
}

async function firstRow(file: Buffer | string, options: object = {}): Promise<unknown[]> {
    return (await readRows(typeof file === 'string' ? Buffer.from(file) : file, options).toArray())[0].values
}

const custom = '<numFmts count="1"><numFmt numFmtId="164" formatCode="[h]:mm"/></numFmts>'

test('.xlsx gives the number of days in both date systems, also for the result of a formula', async () => {
    for (const date1904 of [false, true]) {
        for (const file of [xlsxOf(custom, 164, date1904), xlsxOf('', 46, date1904)]) {
            for (const dates of [true, false]) assert.deepEqual(await firstRow(file, { dates }), [...DAYS, 1.5])
            const withFormula = (await readRows(file, { formulas: true }).toArray())[0].values[6] as CellValue | FormulaValue
            assert.ok(withFormula instanceof FormulaValue)
            assert.equal(withFormula.result, 1.5)
        }
    }
})

test('a custom format for the id 46 wins, and 45 and 47 stay dates', async () => {
    const own = '<numFmts count="1"><numFmt numFmtId="46" formatCode="yyyy-mm-dd"/></numFmts>'
    assert.ok((await firstRow(xlsxOf(own, 46, false)))[1] instanceof Date)
    for (const id of [45, 47]) assert.ok((await firstRow(xlsxOf('', id, false)))[1] instanceof Date)
})

test('.xls gives the number of days', async () => {
    const spec = { formats: [{ id: 164, code: '[h]:mm' }], xfFormats: [0, 164, 46], sheets: [{ name: 'A', records: [cell.number(0, 0, 1.5, 1), cell.number(0, 1, 36, 2)] }] }
    assert.deepEqual(await firstRow(buildXls(spec)), [1.5, 36])
})

function spreadsheetMl(style: string, date1904: boolean, cells: string): string {
    return `<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">`
        + (date1904 ? '<ExcelWorkbook xmlns="urn:schemas-microsoft-com:office:excel"><Date1904/></ExcelWorkbook>' : '')
        + `<Styles><Style ss:ID="p"><NumberFormat ss:Format="${style}"/></Style><Style ss:ID="t" ss:Parent="p"/></Styles>`
        + `<Worksheet ss:Name="A"><Table><Row>${cells}</Row></Table></Worksheet></Workbook>`
}

test('SpreadsheetML gives the number of days for a number and for a DateTime', async () => {
    const data = (type: string, value: string) => `<Cell ss:StyleID="t"><Data ss:Type="${type}">${value}</Data></Cell>`
    const cells = data('Number', '1.5') + data('DateTime', '1900-01-01T12:00:00.000') + data('DateTime', '1899-12-31T06:00:00.000')
    assert.deepEqual(await firstRow(spreadsheetMl('[h]:mm', false, cells)), [1.5, 1.5, 0.25])
    assert.deepEqual(await firstRow(spreadsheetMl('[h]:mm', true, data('DateTime', '1904-01-02T12:00:00.000'))), [1.5])
    for (const value of await firstRow(spreadsheetMl('yyyy-mm-dd', false, cells))) assert.ok(value instanceof Date)
})

test('HTML gives the number of days for x:num, and the shown text stays a text', async () => {
    const html = '<html xmlns:x="urn:schemas-microsoft-com:office:excel"><style>.t {mso-number-format:"\\[h\\]\\:mm";}</style>'
        + '<table><tr><td class=t x:num="1.5">36:00</td><td class=t>36:00</td></tr></table></html>'
    assert.deepEqual(await firstRow(html), [1.5, '36:00'])
})

test('CSV, JSON and a new .xlsx file get the number', async () => {
    const file = xlsxOf(custom, 164, false)
    const csv = new CollectingWritable()
    await xlsxToCsv(file, csv, { bom: false })
    assert.equal(csv.bytes.toString('utf8'), '0,0.5,1,1.5,60.5,-0.25,1.5\r\n')
    const json = new CollectingWritable()
    await xlsxToJson(file, json, { rows: 'arrays' })
    assert.deepEqual(JSON.parse(json.bytes.toString('utf8')), [[...DAYS, 1.5]])
    const copy = new CollectingWritable()
    await xlsToXlsx(file, copy)
    const workbook = await openWorkbook(copy.bytes)
    assert.deepEqual((await workbook.rows().toArray())[0].values, [...DAYS, 1.5])
    await workbook.close()
})
