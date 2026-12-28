import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { strFromU8, unzipSync } from 'fflate'
import { createXlsxWriter } from '../index'
import { XlsxWriterOptions } from '../src/xlsx-writer'

function temporaryPath(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-layout-')), name)
}

function readPart(file: string, part: string): string {
    const content = unzipSync(fs.readFileSync(file))[part]
    if (!content) throw new Error(`${part} is not in the file`)
    return strFromU8(content)
}

function rowHeights(sheetXml: string): number[] {
    const heights: number[] = []
    for (const match of sheetXml.matchAll(/<row r="\d+" ht="([\d.]+)"/g)) heights.push(Number(match[1]))
    return heights
}

function cellStyleIndexes(sheetXml: string, rowNumber: number): number[] {
    const row = sheetXml.match(new RegExp(`<row r="${rowNumber}"[^>]*>(.*?)</row>`))
    if (!row) throw new Error(`Row ${rowNumber} is not in the sheet`)
    const indexes: number[] = []
    for (const match of row[1].matchAll(/<c r="[A-Z]+\d+" s="(\d+)"/g)) indexes.push(Number(match[1]))
    return indexes
}

function alignment(stylesXml: string, styleIndex: number): string {
    const formats = stylesXml.match(/<cellXfs[^>]*>(.*?)<\/cellXfs>/)
    if (!formats) throw new Error('No cellXfs')
    const entries = formats[1].match(/<xf .*?(?:\/>|<\/xf>)/g) ?? []
    const found = entries[styleIndex].match(/<alignment [^>]*\/>/)
    return found ? found[0] : ''
}

async function writeSheet(options: XlsxWriterOptions, header: string, rows: string): Promise<string> {
    const target = temporaryPath('layout.xlsx')
    const writer = createXlsxWriter(target, options)
    if (header) await writer.writeHeader(header)
    await writer.writeChunk(rows)
    await writer.end()
    return target
}

test('freezeRows writes a frozen pane before the columns and the rows', async () => {
    const file = await writeSheet({ freezeRows: 2, columnWidths: [10] }, '<tr><th>A</th></tr><tr><th>B</th></tr>', '<tr><td>1</td></tr>')
    const sheet = readPart(file, 'xl/worksheets/sheet1.xml')
    const pane = '<sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/>'
        + '<selection pane="bottomLeft" activeCell="A3" sqref="A3"/></sheetView></sheetViews>'
    assert.ok(sheet.includes(`relationships">${pane}<cols>`))
})

test('autoFilter covers the last header row to the last row and adds the defined name', async () => {
    const file = await writeSheet(
        { autoFilter: true, sheetName: "Bob's & co" },
        '<tr><th colspan="3">Title</th></tr><tr><th>A</th><th>B</th><th>C</th></tr>',
        '<tr><td>1</td><td>2</td><td>3</td></tr><tr><td>4</td></tr>'
    )
    const sheet = readPart(file, 'xl/worksheets/sheet1.xml')
    assert.ok(sheet.includes('</sheetData><autoFilter ref="A2:C4"/><mergeCells'))
    const workbook = readPart(file, 'xl/workbook.xml')
    assert.ok(workbook.includes(`</sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'Bob''s &amp; co'!$A$2:$C$4</definedName></definedNames></workbook>`))
})

test('autoFilter without a header starts at row 1, and an empty sheet has no filter', async () => {
    const target = temporaryPath('filters.xlsx')
    const writer = createXlsxWriter(target)
    await writer.addSheet('Empty', { autoFilter: true })
    await writer.addSheet('Data', { autoFilter: true, position: 0 })
    await writer.writeChunk('<tr><td>1</td><td>2</td></tr>')
    await writer.end()
    assert.ok(readPart(target, 'xl/worksheets/sheet2.xml').includes('<autoFilter ref="A1:B1"/>'))
    assert.ok(!readPart(target, 'xl/worksheets/sheet1.xml').includes('autoFilter'))
    assert.ok(readPart(target, 'xl/workbook.xml').includes('localSheetId="0" hidden="1">\'Data\'!$A$1:$B$1<'))
})

test('a column with wrap false keeps long text on one line and does not make the row higher', async () => {
    const url = 'https://example.com/photo?signature=' + 'a'.repeat(260)
    const file = await writeSheet(
        { columns: [{ width: 10 }, { width: 40, wrap: false }] },
        '',
        `<tr><td>short</td><td>${url}</td></tr><tr><td>${'word '.repeat(6)}</td><td>${url}</td></tr>`
    )
    const sheet = readPart(file, 'xl/worksheets/sheet1.xml')
    assert.deepEqual(rowHeights(sheet), [15, 3 * (11 * 1.2)])
    const styles = readPart(file, 'xl/styles.xml')
    const [first, second] = cellStyleIndexes(sheet, 1)
    assert.equal(alignment(styles, first), '<alignment horizontal="center" vertical="center" wrapText="1"/>')
    assert.equal(alignment(styles, second), '<alignment horizontal="center" vertical="center" wrapText="0"/>')
})

test('the row height counts each line of the text and each wrap at the column width', async () => {
    const file = await writeSheet({ columnWidths: [20] }, '', `<tr><td style="white-space: pre-wrap">a\nb\n${'c'.repeat(41)}</td></tr>`)
    assert.deepEqual(rowHeights(readPart(file, 'xl/worksheets/sheet1.xml')), [5 * (11 * 1.375)])
})

test('maxRowHeight stops the row height', async () => {
    const file = await writeSheet({ columnWidths: [10], maxRowHeight: 120 }, '', `<tr><td>${'x'.repeat(1000)}</td></tr>`)
    assert.deepEqual(rowHeights(readPart(file, 'xl/worksheets/sheet1.xml')), [120])
    const auto = await writeSheet({ maxRowHeight: 30 }, '', `<tr><td>${'x'.repeat(1000)}</td></tr>`)
    assert.deepEqual(rowHeights(readPart(auto, 'xl/worksheets/sheet1.xml')), [30])
})

test('verticalAlign of a column and the CSS of a cell set the alignment, and the cell wins', async () => {
    const file = await writeSheet(
        { columns: [{ verticalAlign: 'top' }, { wrap: false }] },
        '',
        '<tr><td>a</td><td style="white-space: normal; vertical-align: bottom">b</td><td style="vertical-align: middle; white-space: nowrap">c</td></tr>'
    )
    const sheet = readPart(file, 'xl/worksheets/sheet1.xml')
    const styles = readPart(file, 'xl/styles.xml')
    const indexes = cellStyleIndexes(sheet, 1)
    assert.equal(alignment(styles, indexes[0]), '<alignment horizontal="center" vertical="top" wrapText="1"/>')
    assert.equal(alignment(styles, indexes[1]), '<alignment horizontal="center" vertical="bottom" wrapText="1"/>')
    assert.equal(alignment(styles, indexes[2]), '<alignment horizontal="center" vertical="center" wrapText="0"/>')
    assert.ok(!sheet.includes('<cols>') || sheet.includes('<cols><col min="1"'))
})

test('a width in columns replaces the same entry of columnWidths, and a column without a width has no col element', async () => {
    const file = await writeSheet({ columnWidths: [10, 20], columns: [undefined, { width: 30 }, undefined, { width: 5 }] }, '', '<tr><td>a</td></tr>')
    const sheet = readPart(file, 'xl/worksheets/sheet1.xml')
    assert.ok(sheet.includes('<cols><col min="1" max="1" width="10" customWidth="1"/><col min="2" max="2" width="30" customWidth="1"/>'
        + '<col min="4" max="4" width="5" customWidth="1"/></cols>'))
})

test('addSheet before the first row keeps the layout of the writer, and a later sheet uses its own layout', async () => {
    const target = temporaryPath('sheets.xlsx')
    const writer = createXlsxWriter(target, { freezeRows: 1, autoFilter: true })
    await writer.addSheet('First')
    await writer.writeHeader('<tr><th>H</th></tr>')
    await writer.writeChunk('<tr><td>1</td></tr>')
    await writer.addSheet('Second')
    await writer.writeChunk('<tr><td>2</td></tr>')
    await writer.end()
    const first = readPart(target, 'xl/worksheets/sheet1.xml')
    const second = readPart(target, 'xl/worksheets/sheet2.xml')
    assert.ok(first.includes('ySplit="1"') && first.includes('<autoFilter ref="A1:A2"/>'))
    assert.ok(!second.includes('sheetViews') && !second.includes('autoFilter'))
})

test('layout options that Excel cannot use are an error before the file opens', async () => {
    const target = temporaryPath('bad.xlsx')
    assert.throws(() => createXlsxWriter(target, { freezeRows: 1.5 }), /freezeRows must be a whole number/)
    assert.throws(() => createXlsxWriter(target, { freezeRows: -1 }), /freezeRows/)
    assert.throws(() => createXlsxWriter(target, { maxRowHeight: 10 }), /maxRowHeight must be a number from 15 to 409.5/)
    assert.throws(() => createXlsxWriter(target, { maxRowHeight: 500 }), /maxRowHeight/)
    assert.throws(() => createXlsxWriter(target, { columns: [{}, { width: 0 }] }), /Column width 2/)
    assert.throws(() => createXlsxWriter(target, { columns: [{ verticalAlign: 'middle' as 'top' }] }), /Column 1: verticalAlign/)
    assert.equal(fs.existsSync(target), false)
})

test('the CSS of a cell wins over its column, also when the CSS has the default value', async () => {
    const file = await writeSheet(
        { columns: [{ wrap: false, verticalAlign: 'top' }] },
        '',
        '<tr><td>a</td></tr><tr><td style="white-space: normal; vertical-align: middle">b</td></tr><tr><td>c</td></tr>'
    )
    const sheet = readPart(file, 'xl/worksheets/sheet1.xml')
    const styles = readPart(file, 'xl/styles.xml')
    assert.equal(alignment(styles, cellStyleIndexes(sheet, 1)[0]), '<alignment horizontal="center" vertical="top" wrapText="0"/>')
    assert.equal(alignment(styles, cellStyleIndexes(sheet, 2)[0]), '<alignment horizontal="center" vertical="center" wrapText="1"/>')
    assert.equal(alignment(styles, cellStyleIndexes(sheet, 3)[0]), '<alignment horizontal="center" vertical="top" wrapText="0"/>')
})

test('autoWidth and maxColumnWidth are layout options: the sheet XML shows them', async () => {
    const target = temporaryPath('auto-width.xlsx')
    const writer = createXlsxWriter(target, { autoWidth: false })
    await writer.writeRows([{ cells: [{ value: 'x'.repeat(40) }] }])
    await writer.addSheet('Limited', { maxColumnWidth: 8 })
    await writer.writeRows([{ cells: [{ value: 'x'.repeat(40) }] }])
    await writer.end()
    assert.ok(!readPart(target, 'xl/worksheets/sheet1.xml').includes('<cols>'))
    assert.ok(readPart(target, 'xl/worksheets/sheet2.xml').includes('<col min="1" max="1" width="8.83203125" customWidth="1"/>'))
})
