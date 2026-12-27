import './support/own-temporary-folder'
import { after, test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { strFromU8, unzipSync } from 'fflate'
import {
    CellInput, RichTextRun, RowInput, TemplateError, XlsxWriter, XlsxWriterOptions, XlsxTools, convertToBuffer, createStreamProcessor,
    createXlsxWriter, formula, link, openTemplate, openWorkbook, readRows, richText
} from '../index'
import { HtmlRowsBuilder } from '../src/html-rows'
import { htmlRichText } from '../src/html-runs'
import { HtmlTokenizer } from '../src/html-tokenizer'
import { CT, MAIN_NS, REL_NS, buildPackage, collect, rels } from './support/build-template'
import { cpuTimed } from './support/cpu-time'
import { decryptFile } from './support/decrypt-encrypted'

const workFolder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-richtext-'))
after(() => fs.rmSync(workFolder, { recursive: true, force: true }))

const EMOJI = '\u{1F600}'
const HIGH = EMOJI[0]
const LOW = EMOJI[1]

async function written(options: XlsxWriterOptions, run: (writer: XlsxWriter) => Promise<void>): Promise<Buffer> {
    const sink = collect()
    const writer = createXlsxWriter(sink.stream, options)
    await run(writer)
    await writer.end()
    return sink.buffer()
}

function part(file: Buffer, name: string): string {
    return strFromU8(unzipSync(file)[name])
}

function sheetXml(file: Buffer, sheet = 1): string {
    return part(file, `xl/worksheets/sheet${sheet}.xml`)
}

function cells(file: Buffer): string[] {
    return sheetXml(file).match(/<c [^>]*\/>|<c [^>]*>.*?<\/c>/g) ?? []
}

function unescape(text: string): string {
    return text.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&')
}

/** Each run of a cell as its `rPr` content and its text. A cell without runs is one run with the text of the cell. */
function runsOf(cell: string): [string, string][] {
    const texts = (xml: string) => unescape(/<t(?: xml:space="preserve")?>(.*?)<\/t>/s.exec(xml)?.[1] ?? '')
    const runs = cell.match(/<r>.*?<\/r>/gs)
    if (runs === null) return [['', texts(cell)]]
    return runs.map(run => [/<rPr>(.*)<\/rPr>/.exec(run)?.[1] ?? '', texts(run)])
}

/** The runs as short marks: `b`, `i`, `strike`, `u`, `sup`, `sub`, `#color`, `size` when it is not 11, and the text. */
function marks(cell: string): [string, string][] {
    return runsOf(cell).map(([properties, text]) => {
        const found: string[] = []
        for (const name of ['b', 'i', 'strike', 'u']) if (properties.includes(`<${name}/>`)) found.push(name)
        if (properties.includes('val="superscript"')) found.push('sup')
        if (properties.includes('val="subscript"')) found.push('sub')
        const color = /<color rgb="FF([0-9A-F]{6})"/.exec(properties)?.[1]
        if (color !== undefined) found.push(`#${color}`)
        const size = /<sz val="([^"]+)"/.exec(properties)?.[1]
        if (size !== undefined && size !== '11') found.push(size)
        return [found.join(' '), text]
    })
}

async function oneCell(value: CellInput['value'], cell: Partial<CellInput> = {}, options: XlsxWriterOptions = {}): Promise<string> {
    return cells(await written(options, writer => writer.writeRows([{ cells: [{ value, ...cell }] }])))[0]
}

async function htmlFile(cellsHtml: string, options: XlsxWriterOptions = {}): Promise<Buffer> {
    return written({ richText: true, ...options }, writer => writer.writeChunk(`<tr>${cellsHtml}</tr>`))
}

async function htmlMarks(content: string, attributes = '', options: XlsxWriterOptions = {}): Promise<[string, string][]> {
    return marks(cells(await htmlFile(`<td${attributes}>${content}</td>`, options))[0])
}

async function values(file: Buffer): Promise<unknown[][]> {
    const rows: unknown[][] = []
    for await (const row of readRows(file)) rows.push(row.values)
    return rows
}

test('the XML of a cell with runs is the XML of the design', async () => {
    const cell = await oneCell(richText([{ text: 'Pay ' }, { text: 'today', bold: true, color: '#c00000' }]))
    assert.equal(cell, '<c r="A1" s="1" t="inlineStr"><is><r><t xml:space="preserve">Pay </t></r>'
        + '<r><rPr><b/><sz val="11"/><color rgb="FFC00000"/><rFont val="Calibri"/></rPr><t xml:space="preserve">today</t></r></is></c>')
})

test('rPr has its elements in the order of Excel, and each setting of a run', async () => {
    const cell = await oneCell(richText([{ text: 'x', bold: true, italic: true, strike: true, underline: true, verticalAlign: 'superscript', fontSize: 10.5, color: 'abc' }]))
    assert.equal(runsOf(cell)[0][0], '<b/><i/><strike/><u/><vertAlign val="superscript"/><sz val="10.5"/><color rgb="FFAABBCC"/><rFont val="Calibri"/>')
    const lower = await oneCell(richText([{ text: 'x', verticalAlign: 'subscript', color: '80ff0000' }]))
    assert.equal(runsOf(lower)[0][0], '<vertAlign val="subscript"/><sz val="11"/><color rgb="80FF0000"/><rFont val="Calibri"/>')
})

test('a run with a format carries the font of the cell, and a setting with false removes it', async () => {
    const style = { fontSize: 20, fontWeight: 'bold' as const, color: '#00ff00', underline: true }
    const cell = await oneCell(richText([{ text: 'a' }, { text: 'b', italic: true }, { text: 'c', bold: false, underline: false, color: '#ff0000', fontSize: 9 }]), { style })
    assert.deepEqual(runsOf(cell), [
        ['', 'a'],
        ['<b/><i/><u/><sz val="20"/><color rgb="FF00FF00"/><rFont val="Calibri"/>', 'b'],
        ['<sz val="9"/><color rgb="FFFF0000"/><rFont val="Calibri"/>', 'c']
    ])
})

/** Excel gives the default font of the workbook to a run without `rPr` that is not the first one. */
test('each run after the first has rPr, also a run without a format', async () => {
    const value = richText([{ text: 'a' }, { text: 'b', bold: true }, { text: 'c' }])
    const plain = '<sz val="11"/><rFont val="Calibri"/>'
    assert.deepEqual(runsOf(await oneCell(value)), [['', 'a'], [`<b/>${plain}`, 'b'], [plain, 'c']])
    const styled = await oneCell(value, { style: { fontSize: 20, color: '#ff0000' } })
    assert.equal(runsOf(styled)[2][0], '<sz val="20"/><color rgb="FFFF0000"/><rFont val="Calibri"/>')
})

test('neighbour runs with the same format become one, and an empty run is nothing', async () => {
    const cell = await oneCell(richText([{ text: 'a', bold: true }, { text: '', italic: true }, { text: 'b', bold: true }, { text: 'c' }, { text: 'd' }]))
    assert.deepEqual(marks(cell), [['b', 'ab'], ['', 'cd']])
})

test('a text without any format gives the bytes of a normal cell', async () => {
    const rows = (value: (text: string[]) => CellInput['value']): RowInput[] => [
        { cells: [{ value: value(['a', 'b<&"']) }, { value: value(['1', '2']) }, { value: value([]) }, { value: value(['', '']) }] },
        { cells: [{ value: value(['x'.repeat(40000)]) }, { value: value([HIGH, LOW]) }, { value: value(['tail' + HIGH]) }, { value: value(['_x00', '41_']) }] }
    ]
    for (const options of [{}, { detectNumbers: true }]) {
        const rich = await written(options, writer => writer.writeRows(rows(texts => richText(texts.map(text => ({ text }))))))
        const plain = await written(options, writer => writer.writeRows(rows(texts => texts.join(''))))
        assert.equal(sheetXml(rich), sheetXml(plain))
        assert.equal(part(rich, 'xl/styles.xml'), part(plain, 'xl/styles.xml'))
    }
})

test('the runs go through the escape for XML and for Excel, and a form that a run border cuts needs no escape', async () => {
    const text = 'say "x" & <y>\u0001\u0008 _x0041_ tail'
    const file = await written({}, writer => writer.writeRows([{ cells: [
        { value: richText([{ text, bold: true }, { text: ' _x00' }, { text: '42_', italic: true }, { text: '_x005F_', strike: true }]) }
    ] }]))
    assert.match(sheetXml(file), /say &quot;x&quot; &amp; &lt;y&gt; _x005F_x0041_ tail</)
    assert.match(sheetXml(file), /> _x00</)
    assert.match(sheetXml(file), />_x005F_x005F_</)
    assert.deepEqual(await values(file), [['say "x" & <y> _x0041_ tail _x0042__x005F_']])
})

test('a run that holds only characters that XML cannot hold is left out', async () => {
    assert.deepEqual(marks(await oneCell(richText([{ text: '\u0001', bold: true }, { text: 'a' }]))), [['', 'a']])
    assert.equal(await oneCell(richText([{ text: '\u0001', bold: true }])), '<c r="A1" s="1" t="inlineStr"><is><t xml:space="preserve"></t></is></c>')
})

test('a wrong value or run is an Error that names the run', () => {
    const throws = (runs: unknown, message: RegExp) => assert.throws(() => richText(runs as RichTextRun[]), message)
    throws('text', /richText takes a list of runs/)
    throws(undefined, /richText takes a list of runs/)
    throws({ text: 'a' }, /richText takes a list of runs/)
    throws([{ text: 'a' }, null], /^Error: Run 2 of richText must be an object/)
    throws(['a'], /Run 1 of richText must be an object/)
    throws([{ text: 'a' }, { bold: true }], /Run 2 of richText has no text/)
    throws([{ text: 5 }], /Run 1 of richText has no text/)
    throws([{ text: 'a', font: 'Arial' }], /Run 1 of richText has no setting "font"/)
    for (const color of ['red', '#12', '#1234567', '', 5]) throws([{ text: 'a' }, { text: 'b', color }], /Run 2 of richText: color must be a hex color/)
    for (const key of ['bold', 'italic', 'underline', 'strike']) throws([{ text: 'a', [key]: 1 }], new RegExp(`Run 1 of richText: ${key} must be true or false`))
    throws([{ text: 'a', verticalAlign: 'top' }], /Run 1 of richText: verticalAlign/)
})

test('a font size is from 1 to 409 points', async () => {
    for (const fontSize of [1, 2, 408, 409]) assert.match(await oneCell(richText([{ text: 'a', fontSize }])), new RegExp(`<sz val="${fontSize}"/>`))
    for (const fontSize of [0, 0.99, 409.01, 410, NaN, Infinity, '12']) {
        assert.throws(() => richText([{ text: 'a', fontSize: fontSize as number }]), /Run 1 of richText: fontSize must be a number from 1 to 409/)
    }
})

function alternating(count: number): RichTextRun[] {
    const runs: RichTextRun[] = []
    for (let index = 0; index < count; index++) runs.push(index % 2 === 0 ? { text: 'a', bold: true } : { text: 'b' })
    return runs
}

test('a cell holds 1,024 runs', async () => {
    for (const count of [1023, 1024]) assert.equal(runsOf(await oneCell(richText(alternating(count)))).length, count)
    assert.throws(() => richText(alternating(1025)), /1024 runs at most\. The list has 1025 runs/)
})

test('HTML past 1,024 runs gives the rest of the text the format of the cell, with one message', async () => {
    const html = (count: number) => '<b>a</b>b'.repeat(Math.floor(count / 2)) + (count % 2 === 1 ? '<b>a</b>' : '')
    for (const [count, expected, messages] of [[1023, 1023, 0], [1024, 1024, 0], [1025, 1024, 1], [1026, 1024, 1], [3000, 1024, 1]]) {
        const log: string[] = []
        const file = await htmlFile(`<td>${html(count)}</td><td>${html(count)}</td>`, { logger: message => log.push(message) })
        const runs = marks(cells(file)[0])
        assert.equal(runs.length, expected, `${count} runs`)
        assert.equal(runs.map(run => run[1]).join(''), 'ab'.repeat(1500).slice(0, count))
        if (count > 1024) assert.deepEqual(runs[1023], ['', 'ab'.repeat(1500).slice(1023, count)])
        assert.equal(log.filter(message => /more than 1024 parts/.test(message)).length, messages)
    }
})

test('the runs hold 32,767 units in total, and no cut splits a surrogate pair', async () => {
    for (const length of [32766, 32767, 32768, 70000]) {
        const value = richText([{ text: 'a'.repeat(length - 10), bold: true }, { text: 'c'.repeat(10) }])
        assert.equal(value.text.length, Math.min(length, 32767))
        const runs = marks(await oneCell(value))
        assert.equal(runs.map(run => run[1]).join('').length, Math.min(length, 32767))
    }
    for (const before of [32764, 32765, 32766]) {
        const value = richText([{ text: 'a'.repeat(before), bold: true }, { text: EMOJI + 'z' }])
        const expected = before === 32766 ? before : before + Math.min(3, 32767 - before)
        assert.equal(value.text.length, expected, `${before}`)
        assert.ok(!value.text.endsWith(HIGH))
    }
    assert.equal(richText([{ text: 'a'.repeat(32766) + HIGH }, { text: LOW, bold: true }]).text.length, 32766)
})

test('a run border does not cut a surrogate pair', async () => {
    const cell = await oneCell(richText([{ text: 'a' + HIGH, bold: true }, { text: LOW + 'b', italic: true }]))
    assert.deepEqual(marks(cell), [['b', 'a' + EMOJI], ['i', 'b']])
    assert.deepEqual(marks(await oneCell(richText([{ text: HIGH, bold: true }, { text: LOW }, { text: 'c' }]))), [['b', EMOJI], ['', 'c']])
    assert.deepEqual(await htmlMarks(`<b>a${HIGH}</b><i>${LOW}b</i>`), [['b', 'a' + EMOJI], ['i', 'b']])
    assert.deepEqual(await htmlMarks(`a<b>${EMOJI}</b>${EMOJI}`), [['', 'a'], ['b', EMOJI], ['', EMOJI]])
})

test('a caller that changes the runs after the call changes nothing', async () => {
    const runs = [{ text: 'a', bold: true }, { text: 'b', color: '#ff0000' }]
    const value = richText(runs)
    runs[0].text = 'changed'
    runs[0].bold = false
    runs[1].color = '#000000'
    runs.push({ text: 'c', bold: true })
    assert.deepEqual(marks(await oneCell(value)), [['b', 'a'], ['#FF0000', 'b']])
})

test('writeObjects and writeHeader take rich text, and the reader gives the plain text', async () => {
    const file = await written({ detectNumbers: true }, async writer => {
        await writer.writeHeader([{ cells: [{ value: richText([{ text: '1' }, { text: '2', italic: true }]) }, { value: 'B' }] }])
        await writer.writeObjects([{ a: richText([{ text: 'x', bold: true }, { text: 'y' }]), b: link('https://example.com', 'go') }], [{ key: 'a' }, { key: 'b' }])
    })
    assert.deepEqual(marks(cells(file)[0]), [['', '1'], ['i', '2']])
    assert.deepEqual(marks(cells(file)[2]), [['b', 'x'], ['', 'y']])
    assert.deepEqual(await values(file), [['12', 'B'], ['xy', 'go']])
})

test('a text that the writer changes to a number, a formula or a link has no runs', async () => {
    const bold = richText([{ text: '1', bold: true }, { text: '2' }])
    const number = '<c r="A1" s="1"><v>12</v></c>'
    assert.equal(await oneCell(bold, {}, { detectNumbers: true }), number)
    assert.equal(await oneCell(bold, { type: 'number' }), number)
    assert.match(await oneCell(bold, { type: 'text' }, { detectNumbers: true }), /<r>/)
    assert.doesNotMatch(await oneCell(bold, { formula: 'B1' }), /<r>/)
    assert.doesNotMatch(await oneCell(bold, { link: 'https://example.com' }), /<r>/)
    assert.doesNotMatch(await oneCell(formula('B1', 'x')), /<r>/)
})

test('a link on rich text shows the same text as a link on plain text', async () => {
    const link = 'https://example.com'
    for (const text of ['1.50', '007', '', 'go']) {
        for (const options of [{}, { detectNumbers: true }]) {
            assert.equal(await oneCell(richText([{ text, bold: true }]), { link }, options), await oneCell(text, { link }, options))
        }
    }
})

test('each inline tag gives its format', async () => {
    const tags: [string, string][] = [['b', 'b'], ['strong', 'b'], ['i', 'i'], ['em', 'i'], ['u', 'u'], ['ins', 'u'], ['s', 'strike'], ['strike', 'strike'], ['del', 'strike'], ['sub', 'sub'], ['sup', 'sup'], ['B', 'b']]
    for (const [tag, mark] of tags) assert.deepEqual(await htmlMarks(`a<${tag}>b</${tag}>c`), [['', 'a'], [mark, 'b'], ['', 'c']], tag)
    assert.deepEqual(await htmlMarks('Pay <b>before <i>Friday</i></b>, H<sub>2</sub>O'), [['', 'Pay '], ['b', 'before '], ['b i', 'Friday'], ['', ', H'], ['sub', '2'], ['', 'O']])
})

test('the style of a span and of an inline tag gives color, weight, style, decoration and size', async () => {
    const style = 'color: rgb(255, 0, 0); font-weight: 700; font-style: italic; text-decoration: underline line-through; font-size: 14px'
    assert.deepEqual(await htmlMarks(`<span style="${style}">a</span>`), [['b i strike u #FF0000 14', 'a']])
    assert.deepEqual(await htmlMarks('<b><span style="font-weight: normal">a</span>b</b>'), [['', 'a'], ['b', 'b']])
    assert.deepEqual(await htmlMarks('<u style="color: blue !important">a</u>'), [['u #0000FF', 'a']])
    assert.deepEqual(await htmlMarks('<b style="font-weight: normal">a</b><i>b</i>'), [['', 'a'], ['i', 'b']])
    assert.deepEqual(await htmlMarks('<u><span style="text-decoration: none">a</span></u>b'), [['', 'a'], ['', 'b']])
    assert.deepEqual(await htmlMarks('<span class="bold" data-x="1">a</span>'), [['', 'a']])
})

test('a font size in HTML outside of 1 to 409 is ignored', async () => {
    for (const [size, mark] of [['1px', '1'], ['409px', '409'], ['410px', ''], ['0.5px', ''], ['0px', ''], ['-3px', '']]) {
        assert.deepEqual(await htmlMarks(`<span style="font-size: ${size}">a</span>b`), mark === '' ? [['', 'ab']] : [[mark, 'a'], ['', 'b']], size)
    }
})

test('a wrong nesting closes the nearest open tag with the name, and an end without a start does nothing', async () => {
    assert.deepEqual(await htmlMarks('<b><i>a</b>b</i>c'), [['b i', 'a'], ['i', 'b'], ['', 'c']])
    assert.deepEqual(await htmlMarks('a</b></span><b>b</i></b>c'), [['', 'a'], ['b', 'b'], ['', 'c']])
    assert.deepEqual(await htmlMarks('<span style="color:red">a<span style="color:blue">b</span>c</span>d'), [['#FF0000', 'a'], ['#0000FF', 'b'], ['#FF0000', 'c'], ['', 'd']])
})

test('the end of a cell closes all open tags', async () => {
    const file = await htmlFile('<td><b><i>a</td><td>b</td><th><u>c</th><td>d')
    assert.deepEqual(cells(file).map(marks), [[['b i', 'a']], [['', 'b']], [['u', 'c']], [['', 'd']]])
})

test('the text of the cell does not change with spaces at the borders', async () => {
    const html = '<b>  </b>  <i> a </i> <u> </u>b <b>  </b>  '
    const rich = cells(await htmlFile(`<td>${html}</td>`))[0]
    const plain = cells(await htmlFile(`<td>${html}</td>`, { richText: false }))[0]
    assert.equal(marks(rich).map(run => run[1]).join(''), marks(plain)[0][1])
    assert.deepEqual(marks(rich), [['i', 'a '], ['', ' '], ['u', ' '], ['', 'b']])
})

test('the cut at 32,767 units stays, also inside a run', async () => {
    const runs = await htmlMarks(`<i>${'a'.repeat(32760)}</i><b>${'b'.repeat(20)}</b><u>c</u>`)
    assert.deepEqual(runs.map(run => [run[0], run[1].length]), [['i', 32760], ['b', 7]])
    assert.deepEqual((await htmlMarks(`<i>${'a'.repeat(32766)}</i><b>${EMOJI}</b>`)).map(run => [run[0], run[1].length]), [['i', 32766]])
})

test('at most 256 inline tags are open in a cell, and deeper tags have no effect', async () => {
    for (const open of [255, 256, 257, 300]) {
        const html = '<span>'.repeat(open - 1) + '<b>x</b>y' + '</span>'.repeat(open - 1) + 'z'
        assert.deepEqual(await htmlMarks(html), open <= 256 ? [['b', 'x'], ['', 'yz']] : [['', 'xyz']], `${open} open tags`)
    }
    const deep = '<b>'.repeat(256) + '<b><i>x</i></b>' + '</b>'.repeat(255) + 'y</b>z'
    assert.deepEqual(await htmlMarks(deep), [['b', 'xy'], ['', 'z']])
})

test('many tags that open and close take little processor time', async () => {
    const html = '<b><i>'.repeat(200) + 'a<u></b>b</u><b></i>c</b><i>'.repeat(3000)
    const { milliseconds } = await cpuTimed(() => htmlFile(`<td>${html}</td>`))
    assert.ok(milliseconds < 10000, `${milliseconds} ms`)
})

test('a cell with data-type, data-value, data-formula or a link has no runs, and data-format keeps them', async () => {
    for (const [attributes, content] of [[' data-type="text"', '<b>a</b>'], [' data-value="v"', '<b>a</b>'], [' data-formula="B1"', '<b>a</b>'], ['', '<a href="https://example.com"><b>a</b></a>']]) {
        const file = await htmlFile(`<td${attributes}>${content}</td>`)
        assert.doesNotMatch(cells(file)[0], /<r>/, attributes || content)
    }
    assert.deepEqual(await htmlMarks('<b>a</b>', ' data-format="0.00"'), [['b', 'a']])
})

test('a number cannot have a format in a part of it', async () => {
    assert.equal(cells(await htmlFile('<td><b>1</b>2</td>', { detectNumbers: true }))[0], '<c r="A1" s="1"><v>12</v></c>')
    assert.deepEqual(await htmlMarks('<b>1</b>2'), [['b', '1'], ['', '2']])
    const file = await written({ richText: true }, async writer => {
        await writer.writeHeader('<tr><th data-type="number"><b>Qty</b></th></tr>')
        await writer.writeChunk('<tr><td><b>12</b></td></tr><tr><td><b>about</b> 12</td></tr>')
    })
    assert.deepEqual(cells(file).map(marks)[0], [['', 'Qty']])
    assert.match(cells(file)[1], /<v>12<\/v>/)
    assert.deepEqual(cells(file).map(marks)[2], [['b', 'about'], ['', ' 12']])
})

test('HTML in blocks of 1 and 7 characters gives the same runs', () => {
    const html = '<table><tr><td>a <b>b<i style="color:red">c &amp; d</b> ' + EMOJI + '</i> e</td><td><sup>2</sup></td></tr></table>'
    const parse = (block: number) => {
        const rows: RowInput[] = []
        const builder = new HtmlRowsBuilder(false, row => rows.push(row), false, htmlRichText(true))
        const tokenizer = new HtmlTokenizer(builder, 'text', new Set(['tr', 'td', 'th', 'b', 'i', 'sup']), 0)
        for (let index = 0; index < html.length; index += block) tokenizer.write(html.substring(index, index + block))
        tokenizer.end()
        builder.tracker.finish(html.length)
        return rows
    }
    const whole = parse(html.length)
    assert.equal(whole[0].cells.length, 2)
    assert.deepEqual(parse(1), whole)
    assert.deepEqual(parse(7), whole)
})

const TAGGED = '<table><tr><th><b>Head</b></th></tr><tr><td style="font-size:20px">a <b>b</b> <span style="color:red">c</span></td></tr></table>'

test('without richText the tags change nothing', async () => {
    const stripped = TAGGED.replace(/<\/?(b|span)[^>]*>/g, '')
    for (const richTextOption of [undefined, false]) {
        const tagged = await convertToBuffer(TAGGED, { richText: richTextOption }) as Buffer
        const plain = await convertToBuffer(stripped) as Buffer
        assert.equal(sheetXml(tagged), sheetXml(plain))
        assert.equal(part(tagged, 'xl/styles.xml'), part(plain, 'xl/styles.xml'))
    }
})

test('the convert functions and the stream processor take richText', async () => {
    const check = (file: Buffer) => assert.deepEqual(cells(file).map(marks), [[['b', 'Head']], [['', 'a '], ['b 20', 'b'], ['20', ' '], ['#FF0000 20', 'c']]])
    check(await convertToBuffer(TAGGED, { richText: true }) as Buffer)
    check(await XlsxTools.convertStream(TAGGED, undefined, { richText: true }) as Buffer)
    const target = path.join(workFolder, 'convert.xlsx')
    await XlsxTools.convertToFile(TAGGED, target, { richText: true, backgroundCompression: true })
    check(fs.readFileSync(target))
    const log: string[] = []
    const processor = createStreamProcessor(undefined, { richText: true, logger: message => log.push(message) })
    processor.writeHeader('<tr><th><b>Head</b></th></tr>')
    processor.writeRow('<tr><td style="font-size:20px">a <b>b</b> <span style="color:red">c</span></td></tr>')
    processor.writeChunk(`<tr><td>${'<b>a</b>b'.repeat(600)}</td></tr><tr><td>${'<b>a</b>b'.repeat(600)}</td></tr>`)
    const file = await processor.finalize() as Buffer
    assert.deepEqual(cells(file).slice(0, 2).map(marks), [[['b', 'Head']], [['', 'a '], ['b 20', 'b'], ['20', ' '], ['#FF0000 20', 'c']]])
    assert.equal(log.filter(message => /parts with a format/.test(message)).length, 1)
})

test('richText must be true or false', async () => {
    const wrong = 'yes' as unknown as boolean
    const message = /richText must be true or false/
    assert.throws(() => createXlsxWriter(collect().stream, { richText: wrong }), message)
    assert.throws(() => createStreamProcessor(undefined, { richText: wrong }), message)
    await assert.rejects(convertToBuffer(TAGGED, { richText: wrong }), message)
    await assert.rejects(XlsxTools.convertStream(TAGGED, undefined, { richText: wrong }), message)
})

test('a larger font in a run makes the row higher, and the column width uses the font of the cell', async () => {
    const heights = async (value: CellInput['value'], options: XlsxWriterOptions = {}) => {
        const xml = sheetXml(await written(options, writer => writer.writeRows([{ cells: [{ value }] }])))
        return { height: Number(/<row r="1" ht="([^"]+)"/.exec(xml)![1]), width: /<col [^>]*width="([^"]+)"/.exec(xml)?.[1] }
    }
    const plain = await heights('a'.repeat(20))
    const small = await heights(richText([{ text: 'a'.repeat(19) }, { text: 'a', fontSize: 8 }]))
    const large = await heights(richText([{ text: 'a'.repeat(19) }, { text: 'a', fontSize: 30 }]))
    assert.equal(plain.height, 15)
    assert.equal(small.height, 15)
    assert.equal(large.height, 36)
    assert.equal(large.width, plain.width)
    assert.equal((await heights(richText([{ text: 'a'.repeat(90), fontSize: 30 }]), { columnWidths: [30], columns: [{}] })).height, 108)
    assert.equal((await heights(richText([{ text: 'a'.repeat(90), fontSize: 30 }]), { columns: [{ wrap: false }] })).height, 36)
    assert.equal((await heights(richText([{ text: 'a'.repeat(90), fontSize: 409 }]))).height, 409.5)
})

test('a row with many large rich cells is complete', async () => {
    const runs: RichTextRun[] = []
    for (let index = 0; index < 1000; index++) runs.push({ text: 'abcdefghijklmnopqrstuvwxyz012345', bold: index % 2 === 0 })
    const value = richText(runs)
    const row: RowInput = { cells: Array.from({ length: 40 }, () => ({ value })) }
    const file = await written({ autoWidth: false }, writer => writer.writeRows([row, { cells: [{ value: 'end' }] }]))
    const found = cells(file)
    assert.equal(found.length, 80)
    assert.equal(runsOf(found[39]).length, 1000)
    assert.deepEqual((await values(file))[0][39], value.text)
})

test('rich text works with colspan, protection, conditional formats, column settings, a header list and autoWidth', async () => {
    const file = await written({
        richText: true,
        protection: true,
        autoWidth: true,
        backgroundCompression: true,
        columns: [{ wrap: false }, { locked: false }],
        conditionalFormats: [{ type: 'cellValue', range: 'A2:B', operator: 'equal', value: 'ab', style: { color: '#ff0000' } }]
    }, async writer => {
        await writer.writeHeader('<tr><th data-list="x,y"><b>H</b>1</th><th>B</th></tr>')
        await writer.writeChunk('<tr><td colspan="2"><b>a</b>b</td></tr><tr><td><i>c</i></td><td data-locked="false"><i>d</i></td></tr>')
    })
    const xml = sheetXml(file)
    assert.deepEqual(cells(file).map(marks), [[['b', 'H'], ['', '1']], [['', 'B']], [['b', 'a'], ['', 'b']], [['', '']], [['i', 'c']], [['i', 'd']]])
    assert.match(xml, /<mergeCell ref="A2:B2"\/>/)
    assert.match(xml, /<dataValidation type="list"[^>]*sqref="A2:A3"/)
    assert.match(xml, /<conditionalFormatting sqref="A2:B3"/)
    const style = (reference: string) => new RegExp(`<c r="${reference}" s="(\\d+)"`).exec(xml)![1]
    assert.equal(style('A3'), style('A2'))
    assert.notEqual(style('B3'), style('A3'))
    assert.match(part(file, 'xl/styles.xml'), /<protection locked="0"\/>/)
})

test('rich text works with a password for the file', async () => {
    const file = await written({ password: 'secret' }, writer => writer.writeRows([{ cells: [{ value: richText([{ text: 'a', bold: true }]) }] }]))
    assert.deepEqual(marks(cells(decryptFile(file, 'secret').plain)[0]), [['b', 'a']])
})

const SHEET_TYPE = `${CT}.spreadsheetml.worksheet+xml`
const STYLES_TYPE = `${CT}.spreadsheetml.styles+xml`
const TEMPLATE_STYLES = '<fonts count="3"><font><sz val="11"/><name val="Calibri"/></font>'
    + '<font><b/><i val="0"/><u val="double"/><sz val="20"/><color theme="4" tint="-0.25"/><name val="Arial"/><family val="2"/><scheme val="none"/></font>'
    + '<font><i/><strike/><vertAlign val="superscript"/><sz val="14"/><color rgb="FF00FF00"/><name val="A &amp; B"/></font></fonts>'
    + '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>'
    + '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf fontId="0"/><xf fontId="1" applyFont="1"/><xf fontId="2" applyFont="1"/></cellXfs>'
    + '<dxfs count="1"><dxf><font><b/><sz val="50"/></font></dxf></dxfs>'

function templateOf(prefix: string, styles = TEMPLATE_STYLES): Buffer {
    const name = prefix === '' ? '' : `${prefix}:`
    const xmlns = prefix === '' ? 'xmlns' : `xmlns:${prefix}`
    const prefixed = (xml: string) => xml.replace(/<(\/?)/g, `<$1${name}`)
    const cell = (reference: string, style: number, text: string) => `<c r="${reference}" s="${style}" t="inlineStr"><is><t>${text}</t></is></c>`
    const rows = `<row r="1">${cell('A1', 0, '{{title}}')}</row><row r="2">${cell('A2', 1, '{{one}}')}${cell('B2', 2, '{{two}}')}</row>`
    const root = (element: string, content: string, extra = '') => `<?xml version="1.0"?><${name}${element} ${xmlns}="${MAIN_NS}"${extra}>${prefixed(content)}</${name}${element}>`
    return buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': SHEET_TYPE, 'xl/styles.xml': STYLES_TYPE },
        parts: {
            'xl/workbook.xml': root('workbook', '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>', ` xmlns:r="${REL_NS}"`),
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL_NS}/styles" Target="styles.xml"/>`),
            'xl/worksheets/sheet1.xml': root('worksheet', `<sheetData>${rows}</sheetData>`),
            'xl/styles.xml': root('styleSheet', styles)
        }
    })
}

async function filled(prefix: string, run: (writer: ReturnType<Awaited<ReturnType<typeof openTemplate>>['createWriter']>) => Promise<void>): Promise<string[]> {
    const template = await openTemplate(templateOf(prefix))
    try {
        const sink = collect()
        const writer = template.createWriter(sink.stream, { values: { title: 'T' }, richText: true })
        await run(writer)
        await writer.end()
        const xml = sheetXml(sink.buffer()).replace(new RegExp(`(</?)${prefix}:`, 'g'), '$1')
        return xml.match(/<c [^>]*\/>|<c [^>]*>.*?<\/c>/g)!.slice(1)
    } finally {
        await template.close()
    }
}

const ARIAL = '<b/><u val="double"/><sz val="20"/><color theme="4" tint="-0.25"/><rFont val="Arial"/><family val="2"/><scheme val="none"/>'
const OTHER = '<i/><strike/><vertAlign val="superscript"/><sz val="14"/><color rgb="FF00FF00"/><rFont val="A &amp; B"/>'

for (const prefix of ['', 'x']) {
    test(`a template area takes rich text with the font of the marked cell${prefix === '' ? '' : ', in a sheet with an element prefix'}`, async () => {
        const value = richText([{ text: 'a' }, { text: 'b', strike: false, italic: true }])
        const expected: [string, string][][] = [
            [['', 'a'], ['<b/><i/><u val="double"/><sz val="20"/><color theme="4" tint="-0.25"/><rFont val="Arial"/><family val="2"/><scheme val="none"/>', 'b']],
            [['', 'a'], ['<i/><vertAlign val="superscript"/><sz val="14"/><color rgb="FF00FF00"/><rFont val="A &amp; B"/>', 'b']]
        ]
        const rows = await filled(prefix, writer => writer.writeRows([{ cells: [{ value }, { value }] }]))
        assert.deepEqual(rows.map(runsOf), expected)
        const objects = await filled(prefix, writer => writer.writeObjects([{ one: value, two: value }]))
        assert.deepEqual(objects, rows)
        const html = await filled(prefix, writer => writer.writeChunk('<tr><td><span style="color:#123456">h</span></td><td><b>i</b></td></tr>'))
        assert.deepEqual(html.map(runsOf), [
            [[ARIAL.replace('theme="4" tint="-0.25"', 'rgb="FF123456"'), 'h']],
            [['<b/>' + OTHER, 'i']]
        ])
    })
}

test('attribute values in the fonts of a template stay values in the runs', async () => {
    const value = '1&quot;/&gt;&lt;evil a=&quot;&amp;x'
    let attributes = ''
    const names = ['u', 'vertAlign', 'sz', 'color', 'name', 'family', 'charset', 'scheme']
    for (const name of names) attributes += name === 'color' ? `<color rgb="${value}" theme="${value}" tint="${value}"/>` : `<${name} val="${value}"/>`
    const styles = TEMPLATE_STYLES.replace(/<font>.*?<\/font>/gs, `<font><b/>${attributes}</font>`)
    assert.ok(styles.includes('evil'))
    const template = await openTemplate(templateOf('', styles))
    try {
        const sink = collect()
        const writer = template.createWriter(sink.stream, { values: { title: 'T' } })
        await writer.writeObjects([{ one: richText([{ text: 'x', bold: true }, { text: 'y', italic: true }]), two: 'z' }])
        await writer.end()
        const file = sink.buffer()
        const sheet = sheetXml(file)
        assert.ok(sheet.includes('<rPr>'))
        assert.ok(!sheet.includes('<evil'))
        assert.ok(!/[<>]/.test(sheet.replace(/<(?:[^<>"]|"[^<"]*")*>/g, '')))
        const workbook = await openWorkbook(file)
        assert.deepEqual((await workbook.rows().toArray()).map(row => row.values), [['T'], ['xy', 'z']])
        await workbook.close()
    } finally {
        await template.close()
    }
})

test('empty rich text keeps the template cell', async () => {
    const empty = await filled('', writer => writer.writeRows([{ cells: [{ value: richText([]) }, { value: richText([{ text: '', bold: true }]) }] }]))
    const plain = await filled('', writer => writer.writeRows([{ cells: [{ value: '' }, { value: null }] }]))
    assert.deepEqual(empty, plain)
})

test('rich text in a {{key}} cell outside of the area is not supported', async () => {
    const template = await openTemplate(templateOf(''))
    try {
        assert.throws(() => template.createWriter(collect().stream, { values: { title: richText([{ text: 'a' }]) } }),
            (error: unknown) => error instanceof TemplateError && error.code === 'UNSUPPORTED_FEATURE' && /\{\{title\}\}/.test(error.message))
    } finally {
        await template.close()
    }
})

test('a workbook with rich text opens with the reader of this library', async () => {
    const workbook = await openWorkbook(await htmlFile('<td><b>a</b>b</td>'))
    assert.deepEqual((await workbook.rows().toArray()).map(row => row.values), [['ab']])
    await workbook.close()
})
