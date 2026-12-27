import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { unzipSync } from 'fflate'
import { RowInput, XlsxWriterOptions, createXlsxWriter, readRows, xlsToXlsx } from '../index'
import { PACKED_ROW, TableLayout } from '../src/table-layout'
import { columnWidths } from '../src/workbook-writer'
import { CollectingWritable, xlsxFromRows } from './support/convert-helpers'
import { buildXlsx, sheetXml } from './support/build-xlsx'

type Value = string | number | boolean | null

function parts(file: Buffer): Record<string, string> {
    const entries = unzipSync(file)
    const result: Record<string, string> = {}
    for (const name of Object.keys(entries)) result[name] = Buffer.from(entries[name]).toString('utf8')
    return result
}

/** Row 1 is the header. Column C has no value in the header or in the first rows, and column 200 comes late. */
function sourceRows(): { number: number, values: Value[] }[] {
    const rows: { number: number, values: Value[] }[] = [{ number: 1, values: ['id', null, null, 'note'] }]
    let number = 1
    for (let index = 0; index < 60; index++) {
        number += index % 17 === 3 ? 5 : 1
        const values: Value[] = [index, null, null, index % 2 === 0 ? 'a long line of text\nwith a break' : true]
        if (index === 10) values[0] = null
        if (index % 7 === 0) values[199] = 'far'
        if (index % 11 === 0) values[1] = ''
        for (let column = 0; column < values.length; column++) values[column] ??= null
        while (values[values.length - 1] === null) values.pop()
        rows.push({ number, values })
    }
    return rows
}

function columnLetters(index: number): string {
    let letters = ''
    for (let rest = index + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) letters = String.fromCharCode(65 + (rest - 1) % 26) + letters
    return letters
}

function sourceFile(): Buffer {
    let body = ''
    for (const row of sourceRows()) {
        let cells = ''
        for (let column = 0; column < row.values.length; column++) {
            const value = row.values[column]
            const reference = columnLetters(column) + row.number
            if (value === null) continue
            if (typeof value === 'string') cells += `<c r="${reference}" t="inlineStr"><is><t>${value}</t></is></c>`
            else cells += `<c r="${reference}"${typeof value === 'boolean' ? ' t="b"' : ''}><v>${Number(value)}</v></c>`
        }
        body += `<row r="${row.number}">${cells}</row>`
    }
    return buildXlsx(sheetXml(body))
}

/** The same rows with one `CellInput` for each slot, which is what `xlsToXlsx` wrote before it packed rows. */
async function unpackedOutput({ sheetOverflow, ...options }: XlsxWriterOptions & { sheetOverflow?: 'newSheet' }): Promise<Buffer> {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink, { ...options, sheetName: 'Data', freezeRows: options.freezeRows ?? 1 })
    const [first, ...body] = sourceRows()
    const header: RowInput = { cells: first.values.map(value => value === null ? { value } : { value, style: { fontWeight: 'bold' as const } }), sparse: true }
    await writer.writeHeader([header])
    let nextNumber = 2
    let sheet = 1
    for (const row of body) {
        let gap = row.number - nextNumber
        nextNumber = row.number + 1
        if (sheetOverflow === 'newSheet' && writer.remainingRows - gap <= 0) {
            await writer.addSheet(`Data (${++sheet})`, { freezeRows: 1 })
            await writer.writeHeader([header])
            gap = 0
        }
        await writer.writeRows([{ cells: row.values.map(value => ({ value })), sparse: true, skipRows: gap > 0 ? gap : undefined }])
    }
    await writer.end()
    return sink.bytes
}

const variants: [string, XlsxWriterOptions & { sheetOverflow?: 'newSheet' }][] = [
    ['the defaults', {}],
    ['a width sample of 2 rows', { widthSampleRows: 2 }],
    ['column formats', { columns: [{ width: 20 }, { wrap: false }, { verticalAlign: 'top' }, { wrap: true }], autoFilter: true }],
    ['fixed and calculated widths', { columnWidths: [12, 30], autoWidth: true, maxRowHeight: 100 }],
    ['no calculated widths', { autoWidth: false }],
    ['new sheets on overflow', { maxRows: 20, sheetOverflow: 'newSheet' }]
]

for (const [name, options] of variants) {
    test(`xlsToXlsx with empty cells and skipped rows writes the same parts as full rows: ${name}`, async () => {
        const sink = new CollectingWritable()
        await xlsToXlsx(sourceFile(), sink, { ...options, sheetName: 'Data' })
        assert.deepEqual(parts(sink.bytes), parts(await unpackedOutput(options)))
    })
}

test('a column with no value in the width sample gets the smallest width', () => {
    const packed = columnWidths([[{ value: 'abc' }]], 50, [{ columns: [3], width: 6 }])
    const full = columnWidths([[{ value: null }, { value: null }, { value: null }, { value: 'abc' }, { value: null }, { value: null }]])
    assert.deepEqual(packed, full)
    assert.equal(packed.length, 6)
    assert.equal(Object.keys(packed).length, 6)
})

test('the layout refuses a packed row inside a rowspan', () => {
    const layout = new TableLayout({ writeRow: () => {}, skipRows: () => {}, addMerge: () => {} })
    layout.addRow({ cells: [{ value: 'a', rowspan: 3 }] })
    assert.throws(() => layout.addRow({ cells: [], [PACKED_ROW]: { values: [1], columns: [0], width: 1 } } as RowInput), /rowspan/)
})

test('the reader keeps the columns of cells after short and long gaps', async () => {
    const columns: number[] = []
    for (let column = 0; column < 5000; column += column < 2000 ? 65 : 1500) columns.push(column)
    const row: Value[] = []
    for (const column of columns) row[column] = column
    for (let column = 0; column < row.length; column++) row[column] ??= null
    assert.ok(columns.length > 30)
    const file = await xlsxFromRows([row])
    const read = await readRows(file).toArray()
    assert.deepEqual(read[0].values, row)
})
