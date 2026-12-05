import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { createStreamProcessor, escapeHtml, html, HtmlFragment } from '../index'
import { readXlsx } from './support/read-xlsx'

test('html escapes each value', () => {
    const name = '<b>A & B</b> "quoted" \'single\''
    assert.equal(String(html`<td title="${name}">${name}</td>`),
        '<td title="&lt;b&gt;A &amp; B&lt;/b&gt; &quot;quoted&quot; &#39;single&#39;">&lt;b&gt;A &amp; B&lt;/b&gt; &quot;quoted&quot; &#39;single&#39;</td>')
})

test('html inserts fragments and arrays of fragments without escaping', () => {
    const cells = [html`<td>${'a<'}</td>`, html`<td>${2}</td>`]
    const row = html`<tr>${cells}${html`<td>${null}${undefined}${false}</td>`}</tr>`
    assert.ok(row instanceof HtmlFragment)
    assert.equal(row.html, '<tr><td>a&lt;</td><td>2</td><td></td></tr>')
})

test('escapeHtml writes a date as ISO 8601 text', () => {
    assert.equal(escapeHtml(new Date(Date.UTC(2026, 11, 5, 1, 2, 3))), '2026-12-05T01:02:03.000Z')
    assert.equal(escapeHtml(0), '0')
})

test('the stream processor accepts html fragments and keeps the text exactly', async () => {
    const customers = ['<script>alert(1)</script>', 'Tom & Jerry', 'O\'Brien "Ltd"']
    const processor = createStreamProcessor()
    processor.writeHeader(html`<tr><th>Customer</th></tr>`)
    let rowsHtml = ''
    for (const customer of customers) rowsHtml += html`<tr><td>${customer}</td></tr>`
    processor.writeChunk(rowsHtml)
    const sheet = readXlsx(await processor.finalize() as Buffer)
    const values: string[] = []
    for (const row of sheet.rows) values.push(row.cells[0].value)
    assert.deepEqual(values, ['Customer', ...customers])
})

test('escapeHtml gives an empty string for an invalid date', () => {
    assert.equal(escapeHtml(new Date('not a date')), '')
})
