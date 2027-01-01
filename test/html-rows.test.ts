import assert from 'node:assert/strict'
import { test } from 'node:test'
import { Writable } from 'node:stream'
import { parseHtmlTables } from '../src/html-rows'
import { TableLayout } from '../src/table-layout'
import { createXlsxWriter } from '../src/xlsx-writer'
import { WorkbookLimitError } from '../src/workbook-limits'
import { assertWithin, startClock } from './support/cpu-time'

function values(html: string): unknown[][] {
    return parseHtmlTables(html).rows.map(row => row.cells.map(cell => cell.value))
}

test('the writer knows the same named references as the reader', () => {
    assert.deepEqual(values('<table><tr><td>&amp; &copy; &hearts; &alpha; &amp x &nosuch;</td></tr></table>'), [['& © ♥ α & x &nosuch;']])
})

test('numeric references work as in the reader', () => {
    assert.deepEqual(values('<table><tr><td>&#65;&#x42;&#0;&#150;</td></tr></table>'), [['AB\ufffd\u2013']])
})

test('a td that follows an unclosed inline element starts a new cell', () => {
    assert.deepEqual(values('<table><tr><td><b>a<td>b</td></tr></table>'), [['a', 'b']])
})

test('a table after a closed row is a sibling table, not lost', () => {
    const parsed = parseHtmlTables('<table><tr><td>a</td></tr><table><tr><td>z</td></tr></table></table>')
    assert.equal(parsed.tableCount, 2)
    assert.deepEqual(parsed.rows.map(row => row.cells.map(cell => cell.value)), [['a'], ['z']])
})

test('a nested table in a cell adds its text to the cell and gives no rows', () => {
    assert.deepEqual(values('<table><tr><td>outer <table><tr><td>inner</td></tr></table></td><td>x</td></tr></table>'), [['outer inner', 'x']])
})

test('the text of script, style, textarea and title is not cell text', () => {
    assert.deepEqual(values('<table><tr><td><script>x</script>y</td><td><textarea>t</textarea></td><td><style>p{}</style>z</td></tr></table>'), [['y', '', 'z']])
})

test('a td outside a row makes a row, in a table and in a fragment', () => {
    assert.deepEqual(values('<table><td>a</td><td>b</td></table>'), [['a', 'b']])
    assert.deepEqual(values('<td>a</td><td>b</td>'), [['a', 'b']])
})

test('a stray closing table tag does not end a fragment', () => {
    assert.deepEqual(values('<tr><td>a</td></tr></table><tr><td>b</td></tr>'), [['a'], ['b']])
})

test('input that ends inside a construct that has no end is an error, as in the reader', () => {
    const tails = ['<!-- x', '<!DOCTYPE x', '<td title="x>b', '<script>var x', '<style>td {', '<textarea>x', '<title>x', '<xmp>x', '<iframe>x', '<noscript>x', '<noembed>x', '<noframes>x', '<plaintext>x']
    for (const tail of tails) {
        assert.throws(() => values(`<table><tr><td>a</td></tr><tr><td>b${tail}`), /ends inside/, tail)
        assert.throws(() => values(`<table><tr><td>a</td></tr><tr><td>b${tail}`), (error: unknown) => error instanceof Error && !(error instanceof WorkbookLimitError), tail)
    }
})

test('a closed raw text element is not an error, and its text is not cell text', () => {
    assert.deepEqual(values('<table><tr><td>a<textarea>x</textarea><xmp>y</xmp><title>t</title></td></tr></table>'), [['a']])
})

test('a lone less-than sign at the end of a cell is text', () => {
    assert.deepEqual(values('<table><tr><td>a<'), [['a<']])
})

test('names and numeric references decode without a semicolon, and more names decode', () => {
    assert.deepEqual(values('<table><tr><td>&le; &hearts; &AMP; &amp x &#169 y &#x41</td></tr></table>'), [['≤ ♥ & & x © y A']])
})

test('a tag with more than 256 attributes is a LIMIT error', () => {
    let attributes = ''
    for (let index = 0; index < 300; index++) attributes += ` a${index}="1"`
    assert.throws(() => values(`<table><tr><td${attributes}>a</td></tr></table>`), (error: unknown) => error instanceof WorkbookLimitError)
})

test('tables nested more than 16 levels deep are a LIMIT error', () => {
    const html = '<table><tr><td>'.repeat(20) + 'x'
    assert.throws(() => values(html), (error: unknown) => error instanceof WorkbookLimitError)
})

test('a link, an image and the caption rule', () => {
    const parsed = parseHtmlTables('<table><caption>c</caption><tr><td><a href="u&amp;v">l</a><a href="2">m</a><img src="data:x" alt="a&quot;b" width="10"></td></tr></table>')
    const cell = parsed.rows[0].cells[0]
    assert.equal(parsed.rows.length, 1)
    assert.equal(cell.link, 'u&v')
    assert.equal(cell.value, 'lm')
    assert.ok(cell.image)
})

function columnLimitMessage(cellCount: number): string | undefined {
    const html = '<table><tr>' + '<td>x</td>'.repeat(cellCount) + '</tr></table>'
    const layout = new TableLayout({ writeRow() {}, skipRows() {}, addMerge() {} })
    try {
        for (const row of parseHtmlTables(html).rows) layout.addRow(row)
    } catch (error) {
        return (error as Error).message
    }
    return undefined
}

test('a row of 16,384 cells works and 16,385 cells give the column error', () => {
    assert.equal(columnLimitMessage(16384), undefined)
    assert.equal(columnLimitMessage(16385), 'Row 1 has more than 16384 columns. Excel cannot show more columns.')
})

test('a row that passes 16,384 columns stops the parser without more cells', async () => {
    const html = '<table><tr>' + '<td>'.repeat(2_000_000)
    const before = process.memoryUsage()
    const clock = startClock()
    const emitted: number[] = []
    assert.throws(() => parseHtmlTables(html, row => {
        emitted.push(row.cells.length)
        throw new Error('Row 1 has more than 16384 columns. Excel cannot show more columns.')
    }), /Row 1 has more than 16384 columns/)
    const after = process.memoryUsage()
    assert.deepEqual(emitted, [16385])
    assertWithin(clock(), 2000)
    assert.ok(after.heapUsed - before.heapUsed < 32 * 1024 * 1024, `heap grew ${after.heapUsed - before.heapUsed}`)
})

test('the writer fails fast and small for a row of 5,000,000 cells', async () => {
    const sink = new Writable({ write(_chunk, _encoding, done) { done() } })
    const writer = createXlsxWriter(sink)
    const html = '<table><tr>' + '<td>'.repeat(5_000_000)
    const before = process.memoryUsage()
    const clock = startClock()
    await assert.rejects(writer.writeChunk(html), /Row 1 has more than 16384 columns\. Excel cannot show more columns\./)
    const after = process.memoryUsage()
    const grew = after.heapUsed - before.heapUsed + after.arrayBuffers - before.arrayBuffers
    assertWithin(clock(), 2000)
    assert.ok(grew < 150 * 1024 * 1024, `memory grew ${grew}`)
})
