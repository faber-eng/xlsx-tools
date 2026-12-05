import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { strFromU8, unzipSync } from 'fflate'
import { SheetRowLimitError, createXlsxWriter, html } from '../index'
import { BufferSink } from '../src/byte-sink'
import { WorkbookStreamWriter } from '../src/workbook-writer'
import { readXlsx } from './support/read-xlsx'

function temporaryPath(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-sheets-')), name)
}

interface WorkbookSheet {
    name: string
    path: string
}

function workbookSheets(data: Uint8Array): WorkbookSheet[] {
    const files = unzipSync(data)
    const workbook = strFromU8(files['xl/workbook.xml'])
    const relationships = strFromU8(files['xl/_rels/workbook.xml.rels'])
    const targets = new Map<string, string>()
    for (const match of relationships.matchAll(/<Relationship Id="([^"]+)" Type="[^"]+\/worksheet" Target="([^"]+)"\/>/g)) {
        targets.set(match[1], `xl/${match[2]}`)
    }
    const sheets: WorkbookSheet[] = []
    for (const match of workbook.matchAll(/<sheet name="([^"]+)" sheetId="\d+" r:id="([^"]+)"\/>/g)) {
        const target = targets.get(match[2])
        if (target === undefined) throw new Error(`No relationship for ${match[2]}`)
        assert.ok(files[target], `${target} is in the zip`)
        sheets.push({ name: match[1], path: target })
    }
    return sheets
}

function sheetValues(data: Uint8Array, sheetPath: string): string[][] {
    const values: string[][] = []
    for (const row of readXlsx(data, sheetPath).rows) {
        const rowValues: string[] = []
        for (const cell of row.cells) rowValues.push(cell.value)
        values.push(rowValues)
    }
    return values
}

function contentTypes(data: Uint8Array): string {
    return strFromU8(unzipSync(data)['[Content_Types].xml'])
}

test('the core writer puts each sheet in its own part and lists them in tab order', async () => {
    const sink = new BufferSink()
    const writer = new WorkbookStreamWriter(sink)
    writer.startSheet('Orders')
    writer.writeRow([{ value: 'order 1' }])
    writer.startSheet('Lines')
    writer.writeRow([{ value: 'line 1' }])
    writer.writeRow([{ value: 'line 2' }])
    writer.startSheet('Summary', { position: 0 })
    writer.writeRow([{ value: 'total' }])
    const result = await writer.finish()
    const data = sink.toBuffer()

    const sheets = workbookSheets(data)
    assert.deepEqual(sheets.map(sheet => sheet.name), ['Summary', 'Orders', 'Lines'])
    assert.deepEqual(sheetValues(data, sheets[0].path), [['total']])
    assert.deepEqual(sheetValues(data, sheets[1].path), [['order 1']])
    assert.deepEqual(sheetValues(data, sheets[2].path), [['line 1'], ['line 2']])
    for (const sheet of sheets) assert.ok(contentTypes(data).includes(`PartName="/${sheet.path}"`))
    assert.deepEqual(result, {
        rows: 4,
        sheets: [{ name: 'Summary', rows: 1 }, { name: 'Orders', rows: 1 }, { name: 'Lines', rows: 2 }]
    })
})

test('a writer without rows still makes one empty sheet', async () => {
    const sink = new BufferSink()
    await new WorkbookStreamWriter(sink, { sheetName: 'Empty' }).finish()
    assert.deepEqual(workbookSheets(sink.toBuffer()).map(sheet => sheet.name), ['Empty'])
})

test('merges and column widths belong to their own sheet', async () => {
    const sink = new BufferSink()
    const writer = new WorkbookStreamWriter(sink)
    writer.startSheet('Wide')
    writer.writeRow([{ value: 'x'.repeat(40) }, { value: '' }])
    writer.addMerge(0, 0, 0, 1)
    writer.startSheet('Narrow')
    writer.writeRow([{ value: 'y' }])
    await writer.finish()
    const data = sink.toBuffer()
    const [wide, narrow] = workbookSheets(data)
    assert.deepEqual(readXlsx(data, wide.path).merges, ['A1:B1'])
    assert.deepEqual(readXlsx(data, narrow.path).merges, [])
    assert.ok(readXlsx(data, wide.path).columnWidths[0] > readXlsx(data, narrow.path).columnWidths[0])
})

test('each sheet has its own row limit', async () => {
    const sink = new BufferSink()
    const writer = new WorkbookStreamWriter(sink, { maxRows: 2 })
    writer.startSheet('One')
    writer.writeRow([{ value: 1 }])
    writer.writeRow([{ value: 2 }])
    assert.throws(() => writer.writeRow([{ value: 3 }]), SheetRowLimitError)
    writer.startSheet('Two')
    writer.writeRow([{ value: 3 }])
    writer.writeRow([{ value: 4 }])
    assert.deepEqual((await writer.finish()).sheets, [{ name: 'One', rows: 2 }, { name: 'Two', rows: 2 }])
})

test('sheet names must be unique without regard to letter case', () => {
    const writer = new WorkbookStreamWriter(new BufferSink())
    writer.startSheet('Data')
    assert.throws(() => writer.startSheet('DATA'), /already/)
    assert.throws(() => writer.startSheet('a/b'), /not valid/)
})

test('a sheet position must be a whole number of 0 or more', () => {
    const writer = new WorkbookStreamWriter(new BufferSink())
    assert.throws(() => writer.startSheet('A', { position: -1 }), /position/)
    assert.throws(() => writer.startSheet('B', { position: 1.5 }), /position/)
})

test('addSheet writes a header and rows into each sheet and returns each sheet in tab order', async () => {
    const target = temporaryPath('sheets.xlsx')
    const writer = createXlsxWriter(target, { sheetName: 'Orders' })
    await writer.writeHeader('<tr><th>Order</th></tr>')
    await writer.writeChunk('<tr><td>A-1</td></tr><tr><td>A-2</td></tr>')
    await writer.addSheet('Summary', { position: 0 })
    await writer.writeHeader('<tr><th>Total</th></tr>')
    await writer.writeChunk('<tr><td>2</td></tr>')
    const result = await writer.end()

    const data = fs.readFileSync(target)
    const sheets = workbookSheets(data)
    assert.deepEqual(sheets.map(sheet => sheet.name), ['Summary', 'Orders'])
    assert.deepEqual(sheetValues(data, sheets[0].path), [['Total'], ['2']])
    assert.deepEqual(sheetValues(data, sheets[1].path), [['Order'], ['A-1'], ['A-2']])
    assert.deepEqual(result, { rows: 5, sheets: [{ name: 'Summary', rows: 2 }, { name: 'Orders', rows: 3 }] })
})

test('addSheet before the first row names the first sheet', async () => {
    const target = temporaryPath('named.xlsx')
    const writer = createXlsxWriter(target)
    await writer.addSheet('Customers')
    await writer.writeChunk('<tr><td>Alice</td></tr>')
    await writer.end()
    assert.deepEqual(workbookSheets(fs.readFileSync(target)).map(sheet => sheet.name), ['Customers'])
})

test('addSheet before the first row keeps the expectedRows of the writer', async () => {
    const target = temporaryPath('first-expected.xlsx')
    const writer = createXlsxWriter(target, { maxRows: 3, expectedRows: 2 })
    await writer.addSheet('Data')
    await assert.rejects(writer.writeHeader('<tr><th>A</th></tr><tr><th>B</th></tr>'), SheetRowLimitError)
    assert.equal(fs.existsSync(target), false)
})

test('the last log message uses the singular for one sheet', async () => {
    const messages: string[] = []
    const writer = createXlsxWriter(temporaryPath('log.xlsx'), { logger: message => { messages.push(message) } })
    await writer.writeChunk('<tr><td>1</td></tr>')
    await writer.end()
    assert.equal(messages[messages.length - 1], 'Export complete: 1 rows in 1 sheet')
})

test('a rowspan that is open at addSheet stops at the last row of its sheet', async () => {
    const target = temporaryPath('rowspan.xlsx')
    const writer = createXlsxWriter(target)
    await writer.writeChunk('<tr><td rowspan="5">Group</td><td>1</td></tr><tr><td>2</td></tr>')
    await writer.addSheet('Next')
    await writer.writeChunk('<tr><td>a</td><td>b</td></tr>')
    await writer.end()
    const data = fs.readFileSync(target)
    const [first, second] = workbookSheets(data)
    assert.deepEqual(readXlsx(data, first.path).merges, ['A1:A2'])
    assert.deepEqual(sheetValues(data, second.path), [['a', 'b']])
})

test('remainingRows lets the caller start a new sheet before the limit', async () => {
    const target = temporaryPath('split.xlsx')
    const writer = createXlsxWriter(target, { sheetName: 'Data 1', maxRows: 3 })
    const header = html`<tr><th>ID</th></tr>`
    await writer.writeHeader(header)
    let sheetNumber = 1
    for (let id = 1; id <= 5; id++) {
        if (writer.remainingRows < 1) {
            sheetNumber++
            await writer.addSheet(`Data ${sheetNumber}`)
            await writer.writeHeader(header)
        }
        await writer.writeChunk(html`<tr><td>${id}</td></tr>`)
    }
    const result = await writer.end()
    assert.deepEqual(result.sheets, [
        { name: 'Data 1', rows: 3 }, { name: 'Data 2', rows: 3 }, { name: 'Data 3', rows: 2 }
    ])
})

test('addSheet expectedRows past the limit stops the export and removes the file', async () => {
    const target = temporaryPath('expected.xlsx')
    const writer = createXlsxWriter(target, { maxRows: 10 })
    await writer.writeChunk('<tr><td>1</td></tr>')
    await assert.rejects(writer.addSheet('Big', { expectedRows: 11 }), SheetRowLimitError)
    assert.equal(fs.existsSync(target), false)
})

test('a duplicate sheet name stops the export and removes the file', async () => {
    const target = temporaryPath('duplicate.xlsx')
    const writer = createXlsxWriter(target, { sheetName: 'Data' })
    await writer.writeChunk('<tr><td>1</td></tr>')
    await assert.rejects(writer.addSheet('data'), /already/)
    assert.equal(fs.existsSync(target), false)
})
