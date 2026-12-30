import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { readRows, XlsxReadError } from '../index'
import { MAIN_NS } from './support/build-template'
import { buildXlsx } from './support/build-xlsx'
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
const SHEET_CASES: [string, string, unknown][] = [
    ['valid', `<sheetData>${ROW}</sheetData>`, [[1, [1]]]],
    ['self-closing', '<sheetData/>', []],
    ['inside another element', `<w><sheetData>${ROW}</sheetData></w>`, [[1, [1]]]],
    ['nested', `<sheetData><sheetData>${ROW}</sheetData></sheetData>`, [[1, [1]]]],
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
        const prefixed = xml.replace(/<(\/?)/g, '<$1p:')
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
    ['wrong start of the table', `<Tabl>${TABLE_ROW}</Table>`, 'BAD_XML']
]

test('Table must close at the depth of its start', async () => {
    for (const [name, xml, expected] of TABLE_CASES) {
        assert.deepEqual(await outcome(spreadsheetMl(`<Worksheet ss:Name="Sheet1">${xml}</Worksheet>`)), expected, name)
    }
})
