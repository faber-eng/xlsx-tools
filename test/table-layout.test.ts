import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as cheerio from 'cheerio'
import { BufferSink } from '../src/byte-sink'
import { parseCellStyle, parseColor } from '../src/css-style'
import { parseHtmlRows } from '../src/html-rows'
import { LayoutTarget, RowInput, TableLayout } from '../src/table-layout'
import { GridCell, WorkbookStreamWriter } from '../src/workbook-writer'
import { tableFixtures } from './fixtures/tables'
import { SheetModel, readXlsx } from './support/read-xlsx'
import { assertMatchesGolden } from './support/golden'

type Merge = [number, number, number, number]

class RecordingTarget implements LayoutTarget {
    readonly rows: GridCell[][] = []
    readonly merges: Merge[] = []

    writeRow(cells: GridCell[]): void {
        this.rows.push(cells)
    }

    skipRows(): void {}

    addMerge(...merge: Merge): void {
        this.merges.push(merge)
    }

    sortedMerges(): Merge[] {
        return [...this.merges].sort((a, b) => a[0] - b[0] || a[1] - b[1])
    }
}

function layOut(rowBatches: RowInput[][]): RecordingTarget {
    const target = new RecordingTarget()
    const layout = new TableLayout(target)
    rowBatches.forEach(batch => batch.forEach(row => layout.addRow(row)))
    layout.finish()
    return target
}

function rowHtmlList(html: string): string[] {
    const $ = cheerio.load(html)
    return $('tr').toArray().map(row => $.html(row))
}

function chunk<T>(items: T[], sizes: () => number): T[][] {
    const chunks: T[][] = []
    for (let start = 0; start < items.length;) {
        const size = Math.max(1, sizes())
        chunks.push(items.slice(start, start + size))
        start += size
    }
    return chunks
}

function seededRandom(seed: number): () => number {
    let state = seed
    return () => {
        state = (state * 1103515245 + 12345) % 2147483648
        return state / 2147483648
    }
}

function groupedReportHtml(groupCount: number, random: () => number): string {
    let html = '<table><thead><tr><th>Group</th><th>Item</th><th>Qty</th><th>Note</th></tr></thead><tbody>'
    for (let group = 0; group < groupCount; group++) {
        const items = 1 + Math.floor(random() * 6)
        for (let item = 0; item < items; item++) {
            html += '<tr>'
            if (item === 0) html += `<td rowspan="${items}" style="background-color: #e8f0fe;">G${group}</td>`
            if (random() < 0.15) {
                html += `<td colspan="2" style="color: red;">wide ${group}.${item}</td>`
            } else {
                html += `<td>item ${group}.${item}</td><td>${item}</td>`
            }
            html += random() < 0.1 ? `<td rowspan="${2 + Math.floor(random() * 3)}">note</td>` : '<td>-</td>'
            html += '</tr>'
        }
    }
    return html + '</tbody></table>'
}

async function renderSheet(html: string): Promise<SheetModel> {
    const sink = new BufferSink()
    const writer = new WorkbookStreamWriter(sink)
    const layout = new TableLayout(writer)
    parseHtmlRows(html).forEach(row => layout.addRow(row))
    layout.finish()
    await writer.finish()
    return readXlsx(sink.toBuffer())
}

for (const fixture of tableFixtures) {
    test(`output matches the golden file: ${fixture.name}`, async () => {
        assertMatchesGolden(await renderSheet(fixture.html), fixture.name)
    })
}

test('the layout is the same for all batch sizes', () => {
    const random = seededRandom(7)
    const tables = [...tableFixtures.map(fixture => fixture.html), groupedReportHtml(400, random)]
    for (const html of tables) {
        const rowsHtml = rowHtmlList(html)
        const reference = layOut([parseHtmlRows(html)])
        const sizeRules = [() => 1, () => 7, () => 1000, () => 1 + Math.floor(random() * 50)]
        for (const nextSize of sizeRules) {
            const batches = chunk(rowsHtml, nextSize).map(batch => parseHtmlRows(batch.join('')))
            const actual = layOut(batches)
            assert.deepEqual(actual.rows, reference.rows)
            assert.deepEqual(actual.sortedMerges(), reference.sortedMerges())
        }
    }
})

test('merges never overlap', () => {
    const target = layOut([parseHtmlRows(groupedReportHtml(1000, seededRandom(11)))])
    const covered = new Set<string>()
    for (const [firstRow, firstColumn, lastRow, lastColumn] of target.merges) {
        for (let row = firstRow; row <= lastRow; row++) {
            for (let column = firstColumn; column <= lastColumn; column++) {
                const key = `${row}:${column}`
                assert.equal(covered.has(key), false, `cell ${key} is in two merges`)
                covered.add(key)
            }
        }
    }
})

test('a rowspan continues into the next batch', () => {
    const target = layOut([
        [{ cells: [{ value: 'A', rowspan: 3 }, { value: 'b1' }]}],
        [{ cells: [{ value: 'b2' }] }, { cells: [{ value: 'b3' }] }]
    ])
    assert.deepEqual(target.rows.map(row => row.map(cell => cell.value)), [['A', 'b1'], ['', 'b2'], ['', 'b3']])
    assert.deepEqual(target.merges, [[0, 0, 2, 0]])
})

test('a span below 1 becomes 1, and a span past the last row stops at the last row', () => {
    const target = layOut([[
        { cells: [{ value: 'zero', rowspan: 0, colspan: 0 }, { value: 'tall', rowspan: 10 }] },
        { cells: [{ value: 'next' }] }
    ]])
    assert.deepEqual(target.rows.map(row => row.map(cell => cell.value)), [['zero', 'tall'], ['next', '']])
    assert.deepEqual(target.merges, [[0, 1, 1, 1]])
})

test('a colspan stops at a column that a rowspan holds', () => {
    const target = layOut([[
        { cells: [{ value: 'a' }, { value: 'tall', rowspan: 2 }, { value: 'c' }] },
        { cells: [{ value: 'wide', colspan: 3 }, { value: 'd' }] }
    ]])
    assert.deepEqual(target.rows[1].map(cell => cell.value), ['wide', '', 'd'])
    assert.deepEqual(target.sortedMerges(), [[0, 1, 1, 1]])
})

test('an empty row is skipped unless a rowspan is open', () => {
    const target = layOut([[
        { cells: [] },
        { cells: [{ value: 'tall', rowspan: 2 }] },
        { cells: [] },
        { cells: [] }
    ]])
    assert.deepEqual(target.rows.map(row => row.map(cell => cell.value)), [['tall'], ['']])
})

test('a row that is wider than the header makes the table wider', () => {
    const target = layOut([[{ cells: [{ value: 'a' }] }, { cells: [{ value: 'b' }, { value: 'c' }] }, { cells: [{ value: 'd' }] }]])
    assert.deepEqual(target.rows.map(row => row.length), [1, 2, 2])
})

test('CSS colors in all supported forms', () => {
    assert.equal(parseColor('#fff'), 'FFFFFF')
    assert.equal(parseColor('#1a7f37'), '1A7F37')
    assert.equal(parseColor('rgb(10, 20, 30)'), '0A141E')
    assert.equal(parseColor('rgba(255,0,0,0.5)'), 'FF0000')
    assert.equal(parseColor('rgb(100% 0% 0%)'), 'FF0000')
    assert.equal(parseColor('Red'), 'FF0000')
    assert.equal(parseColor('not-a-color'), undefined)
})

test('the border shorthand reads width, style and color in any order', () => {
    assert.deepEqual(parseCellStyle('border: 2px solid #333333', undefined), { borderStyle: 'medium', borderColor: '333333' })
    assert.deepEqual(parseCellStyle('border: solid red 1px', undefined), { borderStyle: 'thin', borderColor: 'FF0000' })
    assert.deepEqual(parseCellStyle('border: 1px solid rgb(0, 128, 0)', undefined), { borderStyle: 'thin', borderColor: '008000' })
    assert.deepEqual(parseCellStyle('border: none', undefined), { borderStyle: 'none' })
    assert.deepEqual(parseCellStyle('BORDER-STYLE: thick !important', undefined), { borderStyle: 'thick' })
})

test('the HTML parser reads rows like a browser does', () => {
    const rows = parseHtmlRows(`<table>
        <thead><tr><th class="bold">A &amp; B</th><th colspan="2" style="color: red">C</th></tr></thead>
        <tbody>
            <tr><td>one<td>two<td><b>three</b> <i>more</i></tr>
            <tr><td>outer <table><tr><td>inner</td></tr></table></td><td rowspan="2">x</td></tr>
            <tr><td>after</td>
        </tbody>
    </table>`)
    assert.deepEqual(rows.map(row => row.cells.map(cell => cell.value)), [
        ['A & B', 'C'],
        ['one', 'two', 'three more'],
        ['outer inner', 'x'],
        ['after']
    ])
    assert.deepEqual(rows[0].cells[0].style, { fontWeight: 'bold' })
    assert.equal(rows[0].cells[1].colspan, 2)
    assert.equal(rows[2].cells[1].rowspan, 2)
})

test('the HTML parser reads fragments without a table element', () => {
    assert.deepEqual(parseHtmlRows('<tr><td>1</td></tr><tr><td>2</td></tr>').map(row => row.cells[0].value), ['1', '2'])
    assert.deepEqual(parseHtmlRows('<thead><tr><th>H</th></tr></thead>').map(row => row.cells[0].value), ['H'])
})

test('a style on <tr> applies to each cell, and a cell style has priority', () => {
    const [row] = parseHtmlRows('<tr style="background-color:#007bff; color:#ffffff" class="bold"><th>A</th><th style="color:red">B</th></tr>')
    assert.deepEqual(row.cells[0].style, { backgroundColor: '007BFF', color: 'FFFFFF', fontWeight: 'bold' })
    assert.deepEqual(row.cells[1].style, { backgroundColor: '007BFF', color: 'FF0000', fontWeight: 'bold' })
})

test('a fragment of rows that contains a nested table keeps the outer rows', () => {
    const rows = parseHtmlRows('<tr><td>outer<table><tr><td>inner</td></tr></table></td><td>B</td></tr>')
    assert.equal(rows.length, 1)
    assert.equal(rows[0].cells.length, 2)
})

test('an unknown or transparent background color leaves the fill unset', () => {
    assert.equal(parseCellStyle('background-color: transparent', undefined), undefined)
    assert.deepEqual(parseCellStyle('background: #fff url(x.png) no-repeat', undefined), { backgroundColor: 'FFFFFF' })
})

test('a font size above the Excel maximum becomes 409', () => {
    assert.deepEqual(parseCellStyle('font-size: 900px', undefined), { fontSize: 409 })
})

test('a fully transparent rgba() color leaves the fill unset', () => {
    assert.equal(parseColor('rgba(0, 0, 0, 0)'), undefined)
    assert.equal(parseColor('rgba(0 0 0 / 0%)'), undefined)
    assert.equal(parseColor('rgba(255, 0, 0, 0.5)'), 'FF0000')
})

test('a table tag inside an HTML comment does not change how a fragment of rows is read', () => {
    const rows = parseHtmlRows('<!-- <table> --><tr><td>x</td></tr>')
    assert.equal(rows.length, 1)
})
