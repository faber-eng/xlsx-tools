import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { strFromU8, unzipSync } from 'fflate'
import { convertToBuffer, createStreamProcessor, createXlsxWriter, html } from '../index'
import { dateToSerial, parseDateText, parseNumberText, parsePlainNumber, toGridCell } from '../src/cell-values'
import { parseHtmlRows } from '../src/html-rows'

function temporaryPath(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-typed-')), name)
}

interface RawCell {
    ref: string
    type: string | undefined
    value: string | undefined
    numberFormat: string | undefined
}

function rawCells(data: Uint8Array): Map<string, RawCell> {
    const files = unzipSync(data)
    const styles = strFromU8(files['xl/styles.xml'])
    const formats = new Map<string, string>()
    for (const match of styles.matchAll(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"\/>/g)) {
        formats.set(match[1], match[2].replace(/&quot;/g, '"').replace(/&amp;/g, '&'))
    }
    const styleFormats: (string | undefined)[] = []
    const cellXfs = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)
    for (const match of (cellXfs?.[1] ?? '').matchAll(/<xf numFmtId="(\d+)"/g)) styleFormats.push(formats.get(match[1]))

    const sheet = strFromU8(files['xl/worksheets/sheet1.xml'])
    const cells = new Map<string, RawCell>()
    for (const match of sheet.matchAll(/<c r="([A-Z]+\d+)" s="(\d+)"(?: t="([a-zA-Z]+)")?(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const body = match[4] ?? ''
        const value = /<v>([^<]*)<\/v>/.exec(body)?.[1] ?? /<t[^>]*>([^<]*)<\/t>/.exec(body)?.[1]
        cells.set(match[1], { ref: match[1], type: match[3], value, numberFormat: styleFormats[Number(match[2])] })
    }
    return cells
}

function cell(cells: Map<string, RawCell>, ref: string): RawCell {
    const found = cells.get(ref)
    if (!found) throw new Error(`No cell ${ref}`)
    return found
}

test('plain number text becomes a number only when it is exact and has no leading zero', () => {
    assert.equal(parsePlainNumber('1234.5'), 1234.5)
    assert.equal(parsePlainNumber('-3'), -3)
    assert.equal(parsePlainNumber('007'), undefined)
    assert.equal(parsePlainNumber('1e5'), undefined)
    assert.equal(parsePlainNumber('1234567890123456'), undefined)
    assert.equal(parsePlainNumber(''), undefined)
})

test('number text with comma thousands separators parses, other separators stay text', () => {
    assert.equal(parseNumberText('1,299.50'), 1299.5)
    assert.equal(parseNumberText('-12,345,678'), -12345678)
    assert.equal(parseNumberText(' 42 '), 42)
    assert.equal(parseNumberText('1.234,5'), undefined)
    assert.equal(parseNumberText('12,34'), undefined)
    assert.equal(parseNumberText('$1,299.50'), undefined)
})

test('a header row after body rows starts new column types, so tables in one convert do not share them', async () => {
    const data = await convertToBuffer(`
        <table><tr><th data-type="number" data-format="0.00">A</th></tr><tr><td>5</td></tr></table>
        <table><tr><th>B</th></tr><tr><td>7</td></tr></table>`)
    const cells = rawCells(data)
    assert.deepEqual(cell(cells, 'A2'), { ref: 'A2', type: undefined, value: '5', numberFormat: '0.00' })
    assert.equal(cell(cells, 'A4').type, 'inlineStr')
})

test('times with hours, minutes or seconds out of range stay text', () => {
    assert.equal(parseDateText('2026-01-01T10:99:00', 'utc'), undefined)
    assert.equal(parseDateText('2026-01-01T10:00:61', 'utc'), undefined)
    assert.equal(parseDateText('2026-01-01T24:00:00', 'utc'), undefined)
    assert.ok(Math.abs((parseDateText('2026-01-01T23:59:59', 'utc') ?? 0) - (46023 + 86399 / 86400)) < 1e-9)
})

test('detectNumbers keeps digit strings longer than 11 digits as text', () => {
    assert.equal(toGridCell('628123456789', undefined, undefined, undefined, { detectNumbers: true }).value, '628123456789')
    assert.equal(toGridCell('12345678901', undefined, undefined, undefined, { detectNumbers: true }).value, 12345678901)
    assert.equal(toGridCell('628123456789', undefined, 'number', undefined, {}).value, 628123456789)
})

test('the General format uses the default style entry', async () => {
    const target = temporaryPath('general.xlsx')
    const writer = createXlsxWriter(target)
    await writer.writeRows([{ cells: [{ value: 1 }, { value: 2, style: { numberFormat: 'General' } }] }])
    await writer.end()
    const cells = rawCells(fs.readFileSync(target))
    const styles = strFromU8(unzipSync(fs.readFileSync(target))['xl/styles.xml'])
    assert.equal(/<cellXfs count="(\d+)"/.exec(styles)?.[1], '2')
    assert.equal(cell(cells, 'A1').numberFormat, cell(cells, 'B1').numberFormat)
})

test('dates become Excel serial numbers and dates before March 1900 stay text', () => {
    assert.equal(parseDateText('2026-12-05', 'utc'), 46361)
    assert.equal(parseDateText('2026-12-05T12:00:00', 'utc'), 46361.5)
    assert.equal(parseDateText('2026-12-05T12:00:00Z', 'utc'), 46361.5)
    assert.equal(parseDateText('1900-01-01', 'utc'), undefined)
    assert.equal(parseDateText('05/12/2026', 'utc'), undefined)
    assert.equal(dateToSerial(new Date(Date.UTC(2026, 11, 5)), 'utc'), 46361)
    assert.equal(dateToSerial(new Date(2026, 11, 5), 'local'), 46361)
    assert.equal(dateToSerial(new Date('invalid'), 'utc'), undefined)
})

test('toGridCell keeps text that does not parse as text', () => {
    assert.deepEqual(toGridCell('n/a', undefined, 'number', undefined, {}), { value: 'n/a', style: undefined })
    assert.deepEqual(toGridCell('soon', undefined, 'date', undefined, {}), { value: 'soon', style: undefined })
    assert.deepEqual(toGridCell('maybe', undefined, 'boolean', undefined, {}), { value: 'maybe', style: undefined })
})

test('toGridCell gives booleans, numbers and a default date format', () => {
    assert.deepEqual(toGridCell('yes', undefined, 'boolean', undefined, {}), { value: true, style: undefined })
    assert.deepEqual(toGridCell(12, undefined, undefined, undefined, {}), { value: 12, style: undefined })
    assert.deepEqual(toGridCell(12, undefined, 'text', undefined, {}), { value: '12', style: undefined })
    assert.deepEqual(toGridCell('2026-12-05', undefined, 'date', undefined, { dateTimeZone: 'utc' }),
        { value: 46361, style: { numberFormat: 'yyyy-mm-dd' } })
    assert.deepEqual(toGridCell('1.5', undefined, undefined, undefined, { detectNumbers: true }), { value: 1.5, style: undefined })
    assert.deepEqual(toGridCell('1.5', undefined, undefined, undefined, {}), { value: '1.5', style: undefined })
})

test('the parser reads data-type, data-format and data-value, and marks rows of th cells as header rows', () => {
    const rows = parseHtmlRows(`
        <tr><th data-type="number" data-format="#,##0.00">Amount</th><th data-type="unknown">Note</th></tr>
        <tr><td data-value="1299.5">$1,299.50</td><td data-type="date">2026-12-05</td></tr>`)
    assert.equal(rows[0].header, true)
    assert.deepEqual(rows[0].cells[0], { value: 'Amount', type: 'number', colspan: 1, rowspan: 1, style: { numberFormat: '#,##0.00' } })
    assert.equal(rows[0].cells[1].type, undefined)
    assert.equal(rows[1].header, false)
    assert.equal(rows[1].cells[0].value, '1299.5')
    assert.equal(rows[1].cells[1].type, 'date')
})

test('a header cell sets the type and format of its column and keeps its own text', async () => {
    const data = await convertToBuffer(`<table>
        <tr><th>Item</th><th data-type="number" data-format="#,##0.00">Amount</th><th data-type="date" data-format="dd mmm yyyy">Date</th><th data-type="boolean">Paid</th></tr>
        <tr><td>Laptop</td><td data-value="1299.5">$1,299.50</td><td>2026-12-05</td><td>yes</td></tr>
        <tr><td>Mouse</td><td>25</td><td>not set</td><td>no</td></tr>
        <tr><td>Cable</td><td data-type="text">007</td><td>2026-12-06</td><td>false</td></tr>
    </table>`)
    const cells = rawCells(data)
    assert.equal(cell(cells, 'B1').type, 'inlineStr')
    assert.equal(cell(cells, 'B1').value, 'Amount')
    assert.deepEqual(cell(cells, 'B2'), { ref: 'B2', type: undefined, value: '1299.5', numberFormat: '#,##0.00' })
    assert.deepEqual(cell(cells, 'B3'), { ref: 'B3', type: undefined, value: '25', numberFormat: '#,##0.00' })
    assert.equal(cell(cells, 'B4').type, 'inlineStr')
    assert.equal(cell(cells, 'B4').value, '007')
    assert.equal(cell(cells, 'C2').type, undefined)
    assert.equal(cell(cells, 'C2').numberFormat, 'dd mmm yyyy')
    assert.equal(cell(cells, 'C3').type, 'inlineStr')
    assert.deepEqual(cell(cells, 'D2'), { ref: 'D2', type: 'b', value: '1', numberFormat: undefined })
    assert.deepEqual(cell(cells, 'D3'), { ref: 'D3', type: 'b', value: '0', numberFormat: undefined })
})

test('a column format from the header continues across batches and applies to each sheet header', async () => {
    const target = temporaryPath('batches.xlsx')
    const writer = createXlsxWriter(target, { dateTimeZone: 'utc' })
    await writer.writeHeader(html`<tr><th>ID</th><th data-type="number" data-format="0.0">Score</th></tr>`)
    await writer.writeChunk(html`<tr><td>1</td><td>${9.25}</td></tr>`)
    await writer.writeChunk(html`<tr><td>2</td><td>${7}</td></tr>`)
    await writer.end()
    const cells = rawCells(fs.readFileSync(target))
    assert.deepEqual(cell(cells, 'B3'), { ref: 'B3', type: undefined, value: '7', numberFormat: '0.0' })
    assert.equal(cell(cells, 'A3').type, 'inlineStr')
})

test('writeHeader rows are header rows even with td cells', async () => {
    const target = temporaryPath('td-header.xlsx')
    const writer = createXlsxWriter(target)
    await writer.writeHeader('<tr><td data-type="number">Total</td></tr>')
    await writer.writeChunk('<tr><td>12</td></tr>')
    await writer.end()
    const cells = rawCells(fs.readFileSync(target))
    assert.equal(cell(cells, 'A1').value, 'Total')
    assert.deepEqual(cell(cells, 'A2'), { ref: 'A2', type: undefined, value: '12', numberFormat: undefined })
})

test('writeRows accepts Date, boolean and number values', async () => {
    const target = temporaryPath('objects.xlsx')
    const writer = createXlsxWriter(target, { dateTimeZone: 'utc' })
    await writer.writeRows([{ cells: [
        { value: new Date(Date.UTC(2026, 11, 5, 6)) },
        { value: true },
        { value: 3.5, style: { numberFormat: '0.00%' } }
    ] }])
    await writer.end()
    const cells = rawCells(fs.readFileSync(target))
    assert.deepEqual(cell(cells, 'A1'), { ref: 'A1', type: undefined, value: '46361.25', numberFormat: 'yyyy-mm-dd hh:mm:ss' })
    assert.deepEqual(cell(cells, 'B1'), { ref: 'B1', type: 'b', value: '1', numberFormat: undefined })
    assert.deepEqual(cell(cells, 'C1'), { ref: 'C1', type: undefined, value: '3.5', numberFormat: '0.00%' })
})

test('detectNumbers converts plain number text in body cells and keeps IDs with leading zeros', async () => {
    const target = temporaryPath('detect.xlsx')
    const writer = createXlsxWriter(target, { detectNumbers: true })
    await writer.writeHeader('<tr><th>2026</th></tr>')
    await writer.writeChunk('<tr><td>1234.5</td></tr><tr><td>007</td></tr><tr><td>12 kg</td></tr>')
    await writer.end()
    const cells = rawCells(fs.readFileSync(target))
    assert.equal(cell(cells, 'A1').type, 'inlineStr')
    assert.deepEqual(cell(cells, 'A2'), { ref: 'A2', type: undefined, value: '1234.5', numberFormat: undefined })
    assert.equal(cell(cells, 'A3').type, 'inlineStr')
    assert.equal(cell(cells, 'A4').type, 'inlineStr')
})

test('the stream processor applies header column types', async () => {
    const target = temporaryPath('processor.xlsx')
    const processor = createStreamProcessor(target, { dateTimeZone: 'utc' })
    processor.writeHeader('<tr><th data-type="date">Day</th></tr>')
    processor.writeChunk('<tr><td>2026-12-05</td></tr>')
    await processor.finalize()
    const cells = rawCells(fs.readFileSync(target))
    assert.deepEqual(cell(cells, 'A2'), { ref: 'A2', type: undefined, value: '46361', numberFormat: 'yyyy-mm-dd' })
})

test('each different number format is stored one time', async () => {
    const target = temporaryPath('formats.xlsx')
    const writer = createXlsxWriter(target)
    await writer.writeHeader('<tr><th data-type="number" data-format="#,##0">A</th><th data-type="number" data-format="#,##0">B</th></tr>')
    let rowsHtml = ''
    for (let index = 0; index < 100; index++) rowsHtml += html`<tr><td>${index}</td><td>${index * 2}</td></tr>`
    await writer.writeChunk(rowsHtml)
    await writer.end()
    const styles = strFromU8(unzipSync(fs.readFileSync(target))['xl/styles.xml'])
    assert.equal((styles.match(/<numFmt /g) ?? []).length, 1)
})
