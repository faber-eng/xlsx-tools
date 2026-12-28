import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { strFromU8, unzipSync } from 'fflate'
import { RowInput, convertStream, convertToBuffer, createStreamProcessor, createXlsxWriter, openTemplate, readRows, richText } from '../index'
import { parseHtmlRows } from '../src/html-rows'
import { RichTextValue } from '../src/rich-text'
import { collect } from './support/build-template'

const HOOK = { onRunLimit() {} }

function cellOf(content: string): unknown {
    return parseHtmlRows(`<table><tr><td>${content}</td></tr></table>`)[0].cells?.[0].value
}

function runsOf(content: string): [string, boolean][] {
    const value = parseHtmlRows(`<table><tr><td>${content}</td></tr></table>`, false, HOOK)[0].cells?.[0].value as unknown
    assert.ok(value instanceof RichTextValue, String(value))
    const fields = value.runs ?? new Uint32Array(0)
    const parts: [string, boolean][] = []
    for (let index = 0; index < fields.length; index += 4) {
        const end = index + 4 < fields.length ? fields[index + 4] : value.text.length
        parts.push([value.text.slice(fields[index], end), fields[index + 1] !== 0])
    }
    return parts
}

const sheetOf = (file: Buffer): string => strFromU8(unzipSync(file)['xl/worksheets/sheet1.xml'])

function heights(file: Buffer): number[] {
    const found: number[] = []
    for (const match of sheetOf(file).matchAll(/<row r="\d+" ht="([\d.]+)"/g)) found.push(Number(match[1]))
    return found
}

const texts: [string, string, string][] = [
    ['br', 'one<br>two', 'one\ntwo'],
    ['br with a slash', 'one<br/>two<BR />three', 'one\ntwo\nthree'],
    ['br and a source line', 'one<br>\n  two', 'one\ntwo'],
    ['white space before br', 'one \t\r\n<br>two', 'one\ntwo'],
    ['two br', 'one<br><br>two', 'one\n\ntwo'],
    ['two br with white space', 'one <br> <br> two', 'one\n\ntwo'],
    ['br at the start and the end', '<br>one<br>', 'one'],
    ['p', '<p>a</p><p>b</p>', 'a\nb'],
    ['p on source lines', '\n  <p>a</p>\n  <p>b</p>\n', 'a\nb'],
    ['li on source lines', '<ul>\n<li>a</li>\n<li>b</li>\n</ul>', 'a\nb'],
    ['div in div', '<div>a<div>b</div></div>', 'a\nb'],
    ['br and p', 'a<br><p>b</p>', 'a\nb'],
    ['text and p', 'a<p>b</p>', 'a\nb'],
    ['text after p', '<p>a</p>b', 'a\nb'],
    ['text after div', '<div>x</div><span>y</span>', 'x\ny'],
    ['text after a list', '<ul><li>a</li></ul>b', 'a\nb'],
    ['text and spaces after p', '<p>a</p>\n  b', 'a\nb'],
    ['one p', '<p>a</p>', 'a'],
    ['nested div', '<div><div>a</div></div>b', 'a\nb'],
    ['br after p', '<p>a</p><br>b', 'a\n\nb'],
    ['br at the end of p', '<p>a<br></p>b', 'a\nb'],
    ['an empty div line', '<div>a</div><div><br></div><div>b</div>', 'a\n\nb'],
    ['a plain source line feed stays', 'one\n  two', 'one\n  two'],
    ['a line feed from data stays', 'one&#10;two', 'one\ntwo'],
    ['nbsp at a line break stays', 'one&nbsp;<br>&nbsp;two', 'one\u00a0\n\u00a0two'],
    ['spaces in the text stay', 'a  b <b> c</b> d', 'a  b  c d'],
    ['only br', '<br><br>', ''],
    ['a tag with a similar name', 'a<pre>b</pre><link>c', 'abc']
]

test('a tag line break starts a new line in the cell', () => {
    for (const [name, content, expected] of texts) assert.equal(cellOf(content), expected, name)
})

test('a header cell and a br in a nested table', () => {
    const rows = parseHtmlRows('<table><tr><th>a<br>b</th></tr><tr><td>x<table><tr><td>y<br>z</td></tr></table></td></tr></table>')
    assert.equal(rows[0].cells?.[0].value, 'a\nb')
    assert.equal(rows[0].header, true)
    assert.equal(rows[1].cells?.[0].value, 'xyz')
})

test('the cut at 32,767 characters stays, and nothing comes after it', () => {
    const long = 'x'.repeat(32766)
    assert.equal(cellOf(`${long}<br>two`), long)
    assert.equal(cellOf(`${long} two<br>three`), long)
    assert.equal(cellOf(`${long}yz<br>three`), `${long}y`)
    assert.equal(cellOf(`${'x'.repeat(32765)}<br>two`), `${'x'.repeat(32765)}\nt`)
})

test('the formats of a rich text keep their places', () => {
    assert.deepEqual(runsOf('<b>one</b><br>two'), [['one\n', true], ['two', false]])
    assert.deepEqual(runsOf('one<br><b>two</b>'), [['one\n', false], ['two', true]])
    assert.deepEqual(runsOf('<b>one </b>two'), [['one ', true], ['two', false]])
    assert.deepEqual(runsOf('<b>one</b> <i> </i> <br> <b>two</b> three'), [['one\ntwo', true], [' three', false]])
    assert.deepEqual(runsOf('one<b> </b><br>two<b>three</b>'), [['one\ntwo', false], ['three', true]])
    assert.deepEqual(runsOf('<p>one<b>two</b></p>three'), [['one', false], ['two\n', true], ['three', false]])
    assert.deepEqual(runsOf('<p>one <b>two</b></p>'), [['one ', false], ['two', true]])
})

test('a full list of runs keeps the rest of the text plain after a line break', () => {
    let content = ''
    for (let index = 0; index < 600; index++) content += `a<b>${index % 10}</b>`
    const parts = runsOf(`${content}<i> </i><br>end`)
    assert.equal(parts.length <= 1024, true)
    assert.deepEqual([parts[parts.length - 1][0].endsWith('\nend'), parts[parts.length - 1][1]], [true, false])
})

test('many line breaks in one cell need little time', () => {
    const start = process.cpuUsage()
    assert.equal(cellOf('a <br> '.repeat(200000)), 'a\n'.repeat(16383) + 'a')
    const used = process.cpuUsage(start)
    assert.ok(used.user + used.system < 5000000, `${used.user + used.system} microseconds`)
})

const row = (value: string, style?: object): RowInput => ({ cells: [{ value, style }] })

test('the row height counts the lines of a text', async () => {
    const sink = collect()
    const writer = createXlsxWriter(sink.stream)
    await writer.writeRows([row('a'), row('a\nb'), row('a\n\nb'), row(`${'x'.repeat(60)}\nb`), row('a\nb', { wrapText: false }), row('a\nb', { fontSize: 22 })])
    await writer.writeRows([{ cells: [{ value: richText([{ text: 'a\nb', bold: true }]) }] }])
    await writer.end()
    const [one, two, three, long, off, large, rich] = heights(sink.buffer())
    assert.deepEqual([one, two, three, long, off, large], [15, 30.25, 45.375, 45.375, 15, 60.5])
    assert.equal(rich, two)
})

test('the row height counts the lines with fixed column widths', async () => {
    const sink = collect()
    const writer = createXlsxWriter(sink.stream, { columns: [{ width: 10 }, { wrap: false }] })
    await writer.writeRows([row('a\nb'), row('x'.repeat(25)), row(`${'x'.repeat(25)}\nb`), { cells: [{ value: 'a' }, { value: 'a\nb' }] }])
    await writer.end()
    assert.deepEqual(heights(sink.buffer()).slice(0, 1), [30.25])
    assert.ok(Math.abs(heights(sink.buffer())[1] - 39.6) < 0.001)
    assert.deepEqual(heights(sink.buffer()).slice(2), [60.5, 15])
})

test('maxRowHeight wins over the lines', async () => {
    const sink = collect()
    const writer = createXlsxWriter(sink.stream, { maxRowHeight: 20 })
    await writer.writeRows([row('a\nb\nc')])
    await writer.end()
    assert.deepEqual(heights(sink.buffer()), [20])
})

test('each function that takes HTML gives the line and the height', async () => {
    const html = '<table><tr><td>a<br>b</td></tr></table>'
    const processor = createStreamProcessor()
    processor.writeHeader('<tr><th>h</th></tr>')
    processor.writeChunk('<tr><td>a<br>b</td></tr>')
    const files: [string, Buffer, number][] = [
        ['convertToBuffer', await convertToBuffer(html), 0],
        ['convertStream', await convertStream(html, undefined, { chunkSize: 25 }) as Buffer, 0],
        ['createStreamProcessor', await processor.finalize() as Buffer, 1]
    ]
    const sink = collect()
    const writer = createXlsxWriter(sink.stream)
    await writer.writeChunk('<tr><td>a<br>b</td></tr>')
    await writer.end()
    files.push(['createXlsxWriter', sink.buffer(), 0])
    for (const [name, file, index] of files) {
        assert.equal((await readRows(file).toArray())[index].values[0], 'a\nb', name)
        assert.equal(heights(file)[index], 30.25, name)
    }
})

test('writeChunk of a template gives the line', async () => {
    const template = await openTemplate(await convertToBuffer('<table><tr><td>head</td></tr><tr><td>{{id}}</td></tr></table>'))
    const sink = collect()
    const writer = template.createWriter(sink.stream)
    await writer.writeChunk('<tr><td>a<br>b</td></tr>')
    await writer.end()
    await template.close()
    assert.equal((await readRows(sink.buffer()).toArray())[1].values[0], 'a\nb')
})
