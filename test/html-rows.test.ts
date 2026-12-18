import assert from 'node:assert/strict'
import { test } from 'node:test'
import { parseHtmlTables } from '../src/html-rows'
import { WorkbookLimitError } from '../src/workbook-limits'

function values(html: string): unknown[][] {
    return parseHtmlTables(html).rows.map(row => row.cells.map(cell => cell.value))
}

test('a named reference outside the 143 of the reader stays as text, and a reference needs its semicolon', () => {
    assert.deepEqual(values('<table><tr><td>&amp; &copy; &hearts; &alpha; &amp x</td></tr></table>'), [['& © &hearts; &alpha; &amp x']])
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

test('input that ends inside a comment or a quoted attribute value gives the rows before it', () => {
    assert.deepEqual(values('<table><tr><td>a</td></tr><tr><td>b<!-- x'), [['a'], ['b']])
    assert.deepEqual(values('<table><tr><td>a</td></tr><tr><td title="x>b'), [['a'], []])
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
