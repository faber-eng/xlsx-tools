import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { readRows, XlsxReadError } from '../index'
import { MAIN_NS } from './support/build-template'
import { buildXlsx } from './support/build-xlsx'
import { damage } from './support/damage-entry'
import { spreadsheetMl } from './support/text-helpers'

async function outcome(file: Buffer): Promise<unknown> {
    const rows: unknown[] = []
    try {
        for await (const row of readRows(file)) rows.push([row.number, row.values])
    } catch (error) {
        assert.ok(error instanceof XlsxReadError)
        return error.code
    }
    return rows
}

const ROW = '<row r="1"><c r="A1"><v>1</v></c></row>'
const SECOND = '<row r="2"><c r="A2"><v>2</v></c></row>'
const THIRD = '<row r="3"><c r="A3"><v>3</v></c></row>'
const FILLER = '<f a="1"/>'.repeat(30000)
const SHEET_CASES: [string, string, unknown][] = [
    ['valid', `<sheetData>${ROW}</sheetData>`, [[1, [1]]]],
    ['self-closing', '<sheetData/>', []],
    ['inside another element', `<w><sheetData>${ROW}</sheetData></w>`, [[1, [1]]]],
    ['nested', `<sheetData><sheetData>${ROW}</sheetData></sheetData>`, [[1, [1]]]],
    ['extLst in a row', `<sheetData><row r="1"><c r="A1"><v>1</v></c><extLst><ext><q:row>7</q:row></ext></extLst></row>${SECOND}</sheetData>`, [[1, [1]], [2, [2]]]],
    ['extLst in a cell', `<sheetData><row r="1"><c r="A1"><v>1</v><extLst><ext><q:v>7</q:v><q:c/></ext></extLst></c></row>${SECOND}</sheetData>`, [[1, [1]], [2, [2]]]],
    ['self-closing extLst', `<sheetData><row r="1"><c r="A1"><v>1</v><extLst/></c><extLst /></row>${SECOND}</sheetData>`, [[1, [1]], [2, [2]]]],
    ['extLst inside extLst', `<sheetData><row r="1"><c r="A1"><v>1</v></c><extLst><ext><q:extLst a="/>"><q:row/></q:extLst><q:extLst/><q:row>7</q:row></ext></extLst></row>${SECOND}</sheetData>`, [[1, [1]], [2, [2]]]],
    ['long extLst with nested ones', `<sheetData><row r="1"><c r="A1"><v>1</v></c><extLst><ext>${'<q:extLst a="1"><q:row>7</q:row></q:extLst>'.repeat(30000)}</ext></extLst></row>${SECOND}</sheetData>`, [[1, [1]], [2, [2]]]],
    ['extLst that does not close', `<sheetData><row r="1"><c r="A1"><v>1</v></c><extLst><ext></row>${SECOND}</sheetData>`, 'BAD_XML'],
    ['self-closing row', `<sheetData><row r="1"/>${SECOND}</sheetData>`, [[1, []], [2, [2]]]],
    ['fault directly after the data', `<sheetData>${ROW}</sheetData></x>`, [[1, [1]]]],
    ['fault far after the data', `<sheetData>${ROW}</sheetData>${FILLER}</x>`, [[1, [1]]]],
    ['row start with a wrong name', `<sheetData>${ROW}${SECOND.replace('<row', '<rox')}</sheetData>`, 'BAD_XML'],
    ['row end with a wrong name', `<sheetData>${ROW}${SECOND.replace('</row>', '</rox>')}${THIRD}</sheetData>`, 'BAD_XML'],
    ['last row end with a wrong name', `<sheetData>${ROW}${SECOND.replace('</row>', '</rox>')}</sheetData>`, 'BAD_XML'],
    ['row end without a start', '<sheetData></row></sheetData>', 'BAD_XML'],
    ['row end before the data', '</row></sheetData>', 'BAD_XML'],
    ['no start of the data', '<cols><c r="A1"><v>1</v></c></row></sheetData>', 'BAD_XML'],
    ['wrong start of the data', `<sheetDat>${ROW}</sheetData>`, 'BAD_XML'],
    ['row that does not close', `<sheetData>${ROW}<row r="2"><c r="A2"><v>2</v></c></sheetData>`, 'BAD_XML'],
    ['element that does not close', `<sheetData><x>${ROW}</sheetData>`, 'BAD_XML']
]

test('sheetData must close at the depth of its start', async () => {
    for (const [name, xml, expected] of SHEET_CASES) {
        assert.deepEqual(await outcome(buildXlsx(`<worksheet xmlns="${MAIN_NS}">${xml}</worksheet>`)), expected, name)
        const prefixed = xml.replace(/<(\/?)(?!\/|q:)/g, '<$1p:')
        assert.deepEqual(await outcome(buildXlsx(`<p:worksheet xmlns:p="${MAIN_NS}">${prefixed}</p:worksheet>`)), expected, `${name}, with a prefix`)
    }
})

const DATA = '<Data ss:Type="Number">5</Data>'
const TABLE_ROW = `<Row><Cell>${DATA}</Cell></Row>`
const TABLE_CASES: [string, string, unknown][] = [
    ['valid', `<Table>${TABLE_ROW}</Table>`, [[1, [5]]]],
    ['self-closing', '<Table/>', []],
    ['cell end without a start', `<Table><Row>${DATA}</Cell></Row></Table>`, 'BAD_XML'],
    ['row that does not close', `<Table>${TABLE_ROW}<Row><Cell>${DATA}</Cell></Table>`, 'BAD_XML'],
    ['fault directly after the table', `<Table>${TABLE_ROW}</Table><x a="1"></y>`, [[1, [5]]]],
    ['fault far after the table', `<Table>${TABLE_ROW}</Table>${FILLER}<x a="1"></y>`, [[1, [5]]]],
    ['row start with a wrong name', `<Table>${TABLE_ROW}${TABLE_ROW.replace('<Row', '<Rox')}</Table>`, 'BAD_XML'],
    ['row end with a wrong name', `<Table>${TABLE_ROW}${TABLE_ROW.replace('</Row', '</Rox')}${TABLE_ROW}</Table>`, 'BAD_XML'],
    ['last row end with a wrong name', `<Table>${TABLE_ROW}${TABLE_ROW.replace('</Row', '</Rox')}</Table>`, 'BAD_XML'],
    ['cells before the first row', `<Table><Rox><Cell>${DATA}</Cell></Row></Table>`, 'BAD_XML'],
    ['wrong start of the table', `<Tabl>${TABLE_ROW}</Table>`, 'BAD_XML']
]

test('Table must close at the depth of its start', async () => {
    for (const [name, xml, expected] of TABLE_CASES) {
        assert.deepEqual(await outcome(spreadsheetMl(`<Worksheet ss:Name="Sheet1">${xml}</Worksheet>`)), expected, name)
    }
})

test('a wrong CRC-32 gives BAD_ZIP, also when the scan stops long before the end of the sheet', async () => {
    for (const rest of ['', FILLER]) {
        const file = buildXlsx(`<worksheet xmlns="${MAIN_NS}"><sheetData>${ROW}</sheetData>${rest}</worksheet>`)
        assert.equal(await outcome(damage(file, 'xl/worksheets/sheet1.xml', { crc: true })), 'BAD_ZIP')
    }
})
