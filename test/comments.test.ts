import './support/own-temporary-folder'
import { after, test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Writable } from 'stream'
import { strFromU8, unzipSync } from 'fflate'
import {
    CellInput, CommentNote, RowInput, TemplateError, XlsxWriter, XlsxWriterOptions, comment, convertToBuffer, createCsvWriter,
    createStreamProcessor, createXlsxWriter, formula, image, link, openTemplate, readRows, richText
} from '../index'
import { MAX_ZIP_ENTRIES } from '../src/workbook-limits'
import { openXlsxWriter } from '../src/xlsx-writer'
import { collect } from './support/build-template'
import { cpuTimed } from './support/cpu-time'
import { decryptFile } from './support/decrypt-encrypted'
import { strictXmlProblem } from './support/strict-xml'

const workFolder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-comments-'))
after(() => fs.rmSync(workFolder, { recursive: true, force: true }))

let folders = 0

function newFolder(): string {
    const folder = path.join(workFolder, String(++folders))
    fs.mkdirSync(folder)
    return folder
}

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWpkkwAAAABJRU5ErkJggg==', 'base64')

async function written(options: XlsxWriterOptions, run: (writer: XlsxWriter) => Promise<void>): Promise<Buffer> {
    const sink = collect()
    const writer = createXlsxWriter(sink.stream, options)
    await run(writer)
    await writer.end()
    return sink.buffer()
}

function parts(file: Buffer): Record<string, string> {
    const texts: Record<string, string> = {}
    for (const [name, bytes] of Object.entries(unzipSync(file))) texts[name] = strFromU8(bytes)
    return texts
}

interface Note {
    ref: string
    author: string
    text: string
    xml: string
}

function unescape(text: string): string {
    return text.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&')
}

function notes(file: Buffer, sheet = 1): Note[] {
    const xml = parts(file)[`xl/comments${sheet}.xml`]
    if (xml === undefined) return []
    const authors = Array.from(xml.matchAll(/<author>(.*?)<\/author>/gs), found => unescape(found[1]))
    return Array.from(xml.matchAll(/<comment ref="([A-Z0-9]+)" authorId="(\d+)"><text>(.*?)<\/text><\/comment>/gs), found => ({
        ref: found[1],
        author: authors[Number(found[2])],
        text: unescape(Array.from(found[3].matchAll(/<t xml:space="preserve">(.*?)<\/t>/gs), piece => piece[1]).join('')),
        xml: found[3]
    }))
}

interface Shape {
    id: number
    row: number
    column: number
    visible: boolean
    anchor: number[]
}

function shapes(file: Buffer, sheet = 1): Shape[] {
    const xml = parts(file)[`xl/drawings/vmlDrawing${sheet}.vml`]
    return Array.from(xml.matchAll(/<v:shape id="_x0000_s(\d+)"(.*?)<\/v:shape>/gs), found => ({
        id: Number(found[1]),
        row: Number(/<x:Row>(\d+)</.exec(found[2])?.[1]),
        column: Number(/<x:Column>(\d+)</.exec(found[2])?.[1]),
        visible: found[2].includes('<x:Visible/>') && found[2].includes('visibility:visible'),
        anchor: (/<x:Anchor>(.*?)</.exec(found[2])?.[1] ?? '').split(', ').map(Number)
    }))
}

/** The size of each box in pixels, from the widths and the row heights that the sheet has. It does not use the code under test. */
function boxSizes(file: Buffer, sheet = 1): { row: number, column: number, width: number, height: number, bottomRow: number }[] {
    const xml = parts(file)[`xl/worksheets/sheet${sheet}.xml`]
    const widths = new Map<number, number>()
    for (const found of xml.matchAll(/<col min="(\d+)" max="\d+" width="([^"]+)"/g)) widths.set(Number(found[1]) - 1, Math.floor((Math.round(Number(found[2]) * 256) + 18) * 7 / 256))
    const heights = new Map<number, number>()
    for (const found of xml.matchAll(/<row r="(\d+)" ht="([^"]+)"/g)) heights.set(Number(found[1]) - 1, Math.floor(Math.round(Number(found[2]) * 20) / 15))
    const span = (first: number, last: number, sizes: Map<number, number>, usual: number) => {
        let total = 0
        for (let index = first; index < last; index++) total += sizes.get(index) ?? usual
        return total
    }
    return shapes(file, sheet).map(shape => {
        const [leftColumn, leftOffset, topRow, topOffset, rightColumn, rightOffset, bottomRow, bottomOffset] = shape.anchor
        assert.ok(leftOffset >= 0 && leftOffset <= (widths.get(leftColumn) ?? 64), `left offset ${shape.anchor}`)
        assert.ok(rightOffset >= 0 && rightOffset <= (widths.get(rightColumn) ?? 64), `right offset ${shape.anchor}`)
        assert.ok(topOffset >= 0 && topOffset <= (heights.get(topRow) ?? 20), `top offset ${shape.anchor}`)
        assert.ok(bottomOffset >= 0 && bottomOffset <= (heights.get(bottomRow) ?? 20), `bottom offset ${shape.anchor}`)
        assert.ok(bottomRow <= 1048575 && rightColumn <= 16383, `inside the sheet ${shape.anchor}`)
        return {
            row: shape.row,
            column: shape.column,
            width: span(leftColumn, rightColumn, widths, 64) - leftOffset + rightOffset,
            height: span(topRow, bottomRow, heights, 20) - topOffset + bottomOffset,
            bottomRow
        }
    })
}

async function values(file: Buffer): Promise<unknown[][]> {
    const rows: unknown[][] = []
    for await (const row of readRows(file, { formulas: true })) rows.push(row.values)
    return rows
}

function assertStrictParts(file: Buffer): void {
    for (const [name, text] of Object.entries(parts(file))) {
        if (/\.(xml|rels|vml)$/.test(name)) assert.equal(strictXmlProblem(text), undefined, name)
    }
}

function row(...cells: (CellInput | string | number)[]): RowInput {
    return { cells: cells.map(cell => typeof cell === 'object' ? cell : { value: cell }) }
}

function noted(value: Parameters<typeof comment>[0], note: string | CommentNote = 'n'): CellInput {
    return { value: comment(value, note) }
}

test('a comment makes the two parts, the relationships, the content types and legacyDrawing', async () => {
    const file = await written({ autoWidth: false }, writer => writer.writeRows([row('a'), row('b', noted(42, { text: 'Check this value', author: 'Ann' }))]))
    const all = parts(file)
    assert.equal(all['xl/comments1.xml'], '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        + '<authors><author>Ann</author></authors><commentList><comment ref="B2" authorId="0"><text><t xml:space="preserve">Check this value</t></text></comment></commentList></comments>')
    const vml = all['xl/drawings/vmlDrawing1.vml']
    assert.match(vml, /<o:idmap v:ext="edit" data="1"\/>/)
    assert.match(vml, /<v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;visibility:hidden"/)
    assert.match(vml, /<x:SizeWithCells\/><x:Anchor>2, 15, 1, 2, 4, 47, 5, 2<\/x:Anchor><x:AutoFill>False<\/x:AutoFill><x:Row>1<\/x:Row><x:Column>1<\/x:Column><\/x:ClientData>/)
    assert.doesNotMatch(vml, /MoveWithCells|x:Visible/)
    assert.match(all['xl/worksheets/sheet1.xml'], /<pageMargins [^>]*\/><legacyDrawing r:id="rId2"\/><\/worksheet>$/)
    const relationships = all['xl/worksheets/_rels/sheet1.xml.rels']
    assert.match(relationships, /Id="rId2" Type="[^"]+\/vmlDrawing" Target="..\/drawings\/vmlDrawing1.vml"/)
    assert.match(relationships, /Id="rId3" Type="[^"]+\/comments" Target="..\/comments1.xml"/)
    assert.doesNotMatch(relationships, /rId1/)
    const types = all['[Content_Types].xml']
    assert.ok(types.includes('<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'))
    assert.ok(types.includes('<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>'))
    assertStrictParts(file)
})

test('each value keeps its cell, and a plain comment on each value arrives', async () => {
    const date = new Date(Date.UTC(2026, 0, 2))
    const rows = (commented: boolean): RowInput[] => {
        const make = (value: Parameters<typeof comment>[0]) => commented ? { value: comment(value, 'n') } : undefined
        return [{ cells: [
            make('text') ?? { value: 'text' }, make(42) ?? { value: 42 }, make(date) ?? { value: date }, make(true) ?? { value: true },
            make(formula('1+1', 2)) ?? { value: formula('1+1', 2) }, make(link('https://example.com/', 'go')) ?? { value: 'go', link: 'https://example.com/' },
            make(richText([{ text: 'a', bold: true }, { text: 'b' }])) ?? { value: richText([{ text: 'a', bold: true }, { text: 'b' }]) }, make(null) ?? { value: null },
            make(10n) ?? { value: '10' }
        ] }]
    }
    const options: XlsxWriterOptions = { dateTimeZone: 'utc' }
    const withNotes = await written(options, writer => writer.writeRows(rows(true)))
    const plain = await written(options, writer => writer.writeRows(rows(false)))
    const sheet = (file: Buffer) => parts(file)['xl/worksheets/sheet1.xml'].replace('<legacyDrawing r:id="rId2"/>', '')
    assert.equal(sheet(withNotes), sheet(plain))
    assert.equal(parts(withNotes)['xl/workbook.xml'], parts(plain)['xl/workbook.xml'])
    assert.equal(notes(withNotes).length, 9)
})

test('writeObjects, writeHeader, a sparse row and a header cell take a comment', async () => {
    const file = await written({}, async writer => {
        await writer.writeObjects([{ a: comment(link('https://example.com/'), 'link'), b: comment({ plain: 1 } as never, 'object') }], [{ key: 'a' }, { key: 'b' }])
        await writer.addSheet('two')
        await writer.writeHeader([{ cells: [noted('Head', 'on the header')] }])
        await writer.writeRows([{ sparse: true, cells: [{ value: null }, noted(null, 'on a sparse empty cell')] }])
    })
    assert.deepEqual(notes(file, 1).map(note => [note.ref, note.text]), [['A2', 'link'], ['B2', 'object']])
    assert.deepEqual(notes(file, 2).map(note => [note.ref, note.text]), [['A1', 'on the header'], ['B2', 'on a sparse empty cell']])
    assert.ok(parts(file)['xl/worksheets/sheet1.xml'].includes('HYPERLINK'))
    assert.match(parts(file)['xl/worksheets/sheet2.xml'], /<c r="B2" s="\d+"\/>/)
})

test('runs: a run without a format has no rPr, and a run with a format has the default font', async () => {
    const text = richText([{ text: 'one ' }, { text: 'two ', bold: true }, { text: 'three ' }, { text: 'four', color: '#c00000', fontSize: 14 }])
    const file = await written({}, writer => writer.writeRows([row(noted('x', { text }))]))
    assert.equal(notes(file)[0].xml, '<r><t xml:space="preserve">one </t></r><r><rPr><b/><sz val="11"/><rFont val="Calibri"/></rPr><t xml:space="preserve">two </t></r>'
        + '<r><t xml:space="preserve">three </t></r><r><rPr><sz val="14"/><color rgb="FFC00000"/><rFont val="Calibri"/></rPr><t xml:space="preserve">four</t></r>')
})

test('text of the form _xHHHH_, markup and control characters in the text and the author', async () => {
    const text = 'a_x0041_b ]]> & <v> \u0001\uffff "q"\ud800'
    const file = await written({}, writer => writer.writeRows([row(
        noted(1, { text, author: text }),
        noted(2, { text: richText([{ text: '_x0041_', bold: true }, { text: '_x00' }, { text: '42_' }]), author: '<x:Row>9</x:Row>' })
    )]))
    const xml = parts(file)['xl/comments1.xml']
    assert.ok(xml.includes('<author>a_x005F_x0041_b ]]&gt; &amp; &lt;v&gt;  &quot;q&quot;</author>'))
    assert.ok(xml.includes('<t xml:space="preserve">a_x005F_x0041_b ]]&gt; &amp; &lt;v&gt;  &quot;q&quot;</t>'))
    assert.ok(xml.includes('>_x005F_x0041_</t>'))
    assert.doesNotMatch(parts(file)['xl/drawings/vmlDrawing1.vml'], /a_x0041_b|<x:Row>9/)
    assertStrictParts(file)
})

test('the writer copies the note at the call', async () => {
    const note = { text: 'first', author: 'Ann', width: 100, height: 50, visible: true }
    const runs = [{ text: 'run', bold: true }]
    const cells = [noted(1, note), noted(2, { text: richText(runs) })]
    note.text = 'changed'
    note.author = 'changed'
    note.width = 900
    note.visible = false
    runs[0].text = 'changed'
    const file = await written({}, writer => writer.writeRows([{ cells }]))
    assert.deepEqual(notes(file).map(found => [found.text, found.author]), [['first', 'Ann'], ['run', '']])
    assert.equal(shapes(file)[0].visible, true)
    assert.equal(boxSizes(file)[0].width, 100)
})

test('a wrong value or a wrong note is a clear Error', () => {
    const wrong: [() => unknown, RegExp][] = [
        [() => comment(image(PNG) as never, 'n'), /takes no image and no comment/],
        [() => comment(comment(1, 'n') as never, 'n'), /takes no image and no comment/],
        [() => comment(1, undefined as never), /note of comment\(\) must be/],
        [() => comment(1, 5 as never), /note of comment\(\) must be/],
        [() => comment(1, ['a'] as never), /note of comment\(\) must be/],
        [() => comment(1, null as never), /note of comment\(\) must be/],
        [() => comment(1, {} as never), /comment text must be/],
        [() => comment(1, { text: 1 } as never), /comment text must be/],
        [() => comment(1, { text: 'a', colour: 'red' } as never), /no setting "colour"/],
        [() => comment(1, { text: 'a', author: 2 } as never), /author must be a string/],
        [() => comment(1, { text: 'a', visible: 'yes' } as never), /visible must be true or false/]
    ]
    for (const name of ['width', 'height']) {
        for (const size of [19, 19.9, 1001, -1, 0, NaN, Infinity, '100']) {
            wrong.push([() => comment(1, { text: 'a', [name]: size } as never), new RegExp(`${name} must be a number from 20 to 1000`)])
        }
    }
    for (const [run, message] of wrong) assert.throws(run, message)
})

test('an empty text makes no comment and no part', async () => {
    const file = await written({}, async writer => {
        await writer.writeRows([row(noted('a', ''), noted('b', { text: richText([]), author: 'Ann' }))])
        await writer.writeChunk('<tr><td data-comment="">c</td><td data-comment-author="Ann" data-comment-width="100">d</td></tr>')
    })
    assert.deepEqual(Object.keys(parts(file)).filter(name => /comment|vml|_rels\/sheet/.test(name)), [])
})

test('a skipped picture leaves its text in a cell with a comment', async () => {
    const file = await written({}, async writer => {
        await writer.writeChunk('<tr><td data-comment="n"><img src="data:image/png;base64,AAAA" alt="no picture"></td></tr>')
        await writer.writeChunk('<tr><td data-comment="n">own<img src="data:image/png;base64,AAAA" alt="no picture"></td></tr>')
    })
    const sheet = parts(file)['xl/worksheets/sheet1.xml']
    assert.equal(sheet.split('no picture').length, 2)
    assert.match(sheet, /own/)
    assert.equal(notes(file).length, 2)
})

test('each size limit: 20 and 1000 pixels work, and the box has the size', async () => {
    const sizes = [20, 21, 999, 1000]
    const file = await written({ columnWidths: [10] }, writer => writer.writeRows(sizes.map(size => row(noted(1, { text: 'n', width: size, height: size })))))
    assert.deepEqual(boxSizes(file).map(box => [box.width, box.height]).sort((a, b) => a[0] - b[0]), sizes.map(size => [size, size]))
})

test('HTML attributes: the settings of the note, th, colspan and rowspan, data-value and runs of the cell', async () => {
    const file = await written({ richText: true }, async writer => {
        await writer.writeHeader('<tr><th data-comment="head">H</th><th>I</th></tr>')
        await writer.writeChunk('<tr><td data-comment="Check &amp; &lt;b&gt;&#10;twice" data-comment-author="Ann &quot;A&quot;" data-comment-width="240" data-comment-height="120px">42</td>'
            + '<td data-comment="on rich" ><b>bold</b></td></tr>'
            + '<tr><td colspan="2" rowspan="2" data-comment="area" data-value="7" data-type="number">x</td></tr><tr><td>y</td></tr>')
    })
    assert.deepEqual(notes(file).map(note => [note.ref, note.author, note.text]), [
        ['A1', '', 'head'], ['A2', 'Ann "A"', 'Check & <b>\ntwice'], ['B2', '', 'on rich'], ['A3', '', 'area']
    ])
    const boxes = boxSizes(file)
    assert.deepEqual([boxes.find(box => box.row === 1 && box.column === 0)?.width, boxes.find(box => box.row === 1 && box.column === 0)?.height], [240, 120])
    const sheet = parts(file)['xl/worksheets/sheet1.xml']
    assert.ok(sheet.includes('<r><rPr><b/>'))
    assert.match(sheet, /<c r="A3" s="\d+"><v>7<\/v><\/c>/)
    assert.ok(sheet.includes('<mergeCell ref="A3:B4"/>'))
})

test('HTML: a size that is not good gives the default size and one message', async () => {
    const messages: string[] = []
    const file = await written({ logger: message => messages.push(message) }, async writer => {
        for (const [index, size] of ['19', '1001', 'abc', '', '-20', '30.5'].entries()) {
            await writer.writeChunk(`<tr><td data-comment="n${index}" data-comment-width="${size}" data-comment-height="${size}">a</td></tr>`)
        }
        await writer.writeChunk('<tr><td data-comment="good" data-comment-width="20" data-comment-height="1000">a</td></tr>')
    })
    const boxes = boxSizes(file).sort((a, b) => a.row - b.row)
    assert.deepEqual(boxes.map(box => [box.width, box.height]), [...new Array(6).fill([160, 80]), [20, 1000]])
    assert.equal(messages.filter(message => /comment size/.test(message)).length, 1)
})

test('convertToBuffer and createStreamProcessor keep data-comment, also on two sheets', async () => {
    const table = '<table><tr><td data-comment="one" data-comment-width="bad">a</td></tr></table>'
    assert.deepEqual(notes(await convertToBuffer(table)).map(note => note.text), ['one'])
    const output = path.join(newFolder(), 'processor.xlsx')
    const processor = createStreamProcessor(output)
    processor.writeHeader('<tr><th data-comment="head">h</th></tr>')
    processor.writeRow('<tr><td data-comment="two">a</td></tr>')
    await processor.finalize()
    assert.deepEqual(notes(fs.readFileSync(output)).map(note => note.text), ['head', 'two'])
    const both = await convertToBuffer(table + table.replace('one', 'second'))
    assert.deepEqual([...notes(both, 1), ...notes(both, 2)].map(note => note.text), ['one', 'second'])
})

test('1,023, 1,024 and 1,025 comments: shape numbers, blocks, and the next sheet starts a new block', async () => {
    for (const count of [1023, 1024, 1025]) {
        const rows: RowInput[] = []
        for (let index = 0; index < count; index++) rows.push(row(noted(index)))
        const file = await written({}, async writer => {
            await writer.writeRows(rows)
            await writer.addSheet('two')
            await writer.writeRows([row(noted(1))])
            await writer.addSheet('three')
            await writer.writeRows([row('no comment')])
            await writer.addSheet('four')
            await writer.writeRows([row(noted(1))])
        })
        const ids = shapes(file).map(shape => shape.id).sort((a, b) => a - b)
        assert.deepEqual([ids.length, ids[0], ids[ids.length - 1]], [count, 1025, 1024 + count])
        const lastBlock = Math.floor((1024 + count) / 1024)
        const data = (sheet: number) => /data="([\d,]+)"/.exec(parts(file)[`xl/drawings/vmlDrawing${sheet}.vml`])?.[1]
        assert.equal(data(1), lastBlock === 1 ? '1' : '1,2')
        assert.equal(data(2), String(lastBlock + 1))
        assert.equal(shapes(file, 2)[0].id, (lastBlock + 1) * 1024 + 1)
        assert.equal(data(4), String(lastBlock + 2))
        assert.equal(parts(file)['xl/comments3.xml'], undefined)
        assert.equal(notes(file).length, count)
    }
})

test('the box has the size of the request with tall rows, gaps, narrow columns and images in the rows', async () => {
    let seed = 1
    const random = (limit: number) => {
        seed = (seed * 48271) % 2147483647
        return seed % limit
    }
    for (const options of [{}, { columnWidths: [0.1, 0.1, 80, 0.1, 3] }, { autoWidth: false }] as XlsxWriterOptions[]) {
        const wanted = new Map<string, [number, number]>()
        const file = await written({ ...options, widthSampleRows: 50 }, async writer => {
            let rowIndex = 0
            const rows: RowInput[] = []
            for (let index = 0; index < 300; index++) {
                const skipRows = random(5) === 0 ? 1 + random(30) : undefined
                rowIndex += skipRows ?? 0
                const cells: CellInput[] = []
                for (let column = 0; column < 6; column++) {
                    if (random(6) === 0) {
                        const size: [number, number] = [20 + random(981), 20 + random(981)]
                        wanted.set(`${rowIndex},${column}`, size)
                        cells.push(noted('v', { text: 'n', width: size[0], height: size[1] }))
                    } else if (random(8) === 0) {
                        cells.push({ value: 'word '.repeat(random(200)), style: { fontSize: 6 + random(60) } })
                    } else {
                        cells.push({ value: 'v', image: random(20) === 0 ? { source: PNG, width: 60, height: 90 } : undefined })
                    }
                }
                rows.push({ cells, skipRows })
                rowIndex++
            }
            await writer.writeRows(rows)
        })
        const boxes = boxSizes(file)
        assert.equal(boxes.length, wanted.size)
        for (const box of boxes) assert.deepEqual([box.width, box.height], wanted.get(`${box.row},${box.column}`), `row ${box.row} column ${box.column}`)
    }
})

test('each row of the writer has 20 pixels or more, which the queue needs', async () => {
    const file = await written({ maxRowHeight: 15, autoWidth: false }, writer => writer.writeRows([row(''), row({ value: 'a', style: { fontSize: 1 } })]))
    const heights = Array.from(parts(file)['xl/worksheets/sheet1.xml'].matchAll(/<row r="\d+" ht="([^"]+)"/g), found => Number(found[1]))
    assert.ok(heights.every(height => height >= 15), String(heights))
})

test('a comment in the last column goes to the left of the cell', async () => {
    const cells: CellInput[] = new Array(16383).fill({ value: null })
    cells.push(noted('XFD', { text: 'n', width: 300 }))
    const file = await written({ autoWidth: false }, writer => writer.writeRows([{ sparse: true, cells }]))
    const [shape] = shapes(file)
    assert.equal(shape.column, 16383)
    assert.ok(shape.anchor[4] < 16383 && shape.anchor[0] < shape.anchor[4])
    assert.equal(boxSizes(file)[0].width, 300)
})

test('a comment in the last rows moves up, so that no anchor is below the last row', async () => {
    const file = await written({ autoWidth: false }, async writer => {
        await writer.writeRows([
            { skipRows: 1048576 - 62, cells: [{ value: 'tall', style: { fontSize: 60 } }] },
            { skipRows: 55, cells: [noted('near', { text: 'a', height: 400 })] },
            row({ value: 'tall', style: { fontSize: 60 } }),
            row({ value: 'tall', style: { fontSize: 30 } }),
            row('x'), row('x'),
            row(noted('last', { text: 'b', height: 1000 }))
        ])
        assert.equal(writer.remainingRows, 0)
    })
    const boxes = boxSizes(file).sort((a, b) => a.row - b.row)
    assert.deepEqual(boxes.map(box => [box.row, box.height, box.bottomRow]), [[1048570, 400, 1048575], [1048575, 1000, 1048575]])
    const only = await written({}, writer => writer.writeRows([{ skipRows: 1048575, cells: [noted('a', { text: 'n', height: 20 })] }]))
    assert.deepEqual(boxSizes(only).map(box => [box.height, box.bottomRow]), [[20, 1048575]])
})

test('the text is cut at 32,767 units and the author at 255, and no surrogate pair is cut', async () => {
    const cases: [number, string, number][] = [[32766, '', 32766], [32767, '', 32767], [32768, '', 32767], [32766, '\u{1F600}', 32766], [32765, '\u{1F600}', 32767]]
    const file = await written({ autoWidth: false }, writer => writer.writeRows(cases.map(([length, tail]) => row(noted(1, { text: 't'.repeat(length) + tail })))))
    assert.deepEqual(notes(file).map(note => note.text.length).sort(), cases.map(([, , length]) => length).sort())
    for (const note of notes(file)) assert.doesNotMatch(note.text, /[\ud800-\udbff]$/)
    const authors = [254, 255, 256].map(length => 'a'.repeat(length))
    const named = await written({}, writer => writer.writeRows([row(...authors.map(author => noted(1, { text: 'n', author })), noted(1, { text: 'n', author: 'a'.repeat(254) + '\u{1F600}' }))]))
    assert.deepEqual(notes(named).map(note => note.author.length), [254, 255, 255, 254])
})

test('1,024 different authors on a sheet at most, and the next sheet starts again', async () => {
    const authored = (count: number): RowInput[] => {
        const rows: RowInput[] = []
        for (let index = 0; index < count; index++) rows.push(row(noted(1, { text: 'n', author: `a${index}` })))
        return rows
    }
    for (const count of [1023, 1024]) {
        const file = await written({}, async writer => {
            await writer.writeRows(authored(count))
            await writer.writeRows(authored(count))
            await writer.addSheet('two')
            await writer.writeRows(authored(count))
        })
        assert.equal(notes(file, 2).length, count)
        assert.equal(new Set(notes(file, 1).map(note => note.author)).size, count)
    }
    const writer = createXlsxWriter(collect().stream)
    await assert.rejects(writer.writeRows(authored(1025)), { name: 'WorkbookLimitError', code: 'LIMIT', message: /1024 different comment authors/ })
})

test('65,536 comments in a workbook at most, over all sheets', async () => {
    const rows = (count: number): RowInput[] => {
        const cell = noted(1)
        const full: RowInput = { cells: new Array(16).fill(cell) }
        const all: RowInput[] = new Array(Math.floor(count / 16)).fill(full)
        if (count % 16 > 0) all.push({ cells: new Array(count % 16).fill(cell) })
        return all
    }
    for (const last of [32767, 32768]) {
        const file = await written({ autoWidth: false }, async writer => {
            await writer.writeRows(rows(32768))
            await writer.addSheet('two')
            await writer.writeRows(rows(last))
        })
        assert.equal(shapes(file, 2).length, last)
        assert.equal(shapes(file, 1).length, 32768)
    }
    const output = path.join(newFolder(), 'old.xlsx')
    fs.writeFileSync(output, 'old')
    const writer = createXlsxWriter(output, { autoWidth: false })
    await writer.writeRows(rows(32768))
    await writer.addSheet('two')
    await assert.rejects(writer.writeRows(rows(32769)), { name: 'WorkbookLimitError', code: 'LIMIT', message: /65536 comments/ })
    assert.equal(fs.readFileSync(output, 'utf8'), 'old')
    assert.deepEqual(fs.readdirSync(path.dirname(output)), ['old.xlsx'])
})

test('the texts of all comments have 67,108,864 units at most, also when they are one string', async () => {
    const shared = 's'.repeat(32767)
    const rows = (last: number): RowInput[] => {
        const all: RowInput[] = new Array(2048).fill(row(noted(1, shared)))
        all.push(row(noted(1, 'x'.repeat(last))))
        return all
    }
    const free = 67108864 - 2048 * 32767
    for (const last of [free - 1, free]) {
        const writer = createXlsxWriter(new Writable({ write: (_chunk, _encoding, done) => done() }), { autoWidth: false })
        await writer.writeRows(rows(last))
        await writer.end()
    }
    const writer = createXlsxWriter(new Writable({ write: (_chunk, _encoding, done) => done() }), { autoWidth: false })
    await assert.rejects(writer.writeRows(rows(free + 1)), { name: 'WorkbookLimitError', code: 'LIMIT', message: /67108864 UTF-16 units/ })
})

test('the comment parts count to the limits of the zip entries and of an entry', async () => {
    const images: Buffer[] = []
    for (let index = 0; index < 3612; index++) images.push(Buffer.concat([PNG, Buffer.from(String(index))]))
    const build = async (imageCount: number): Promise<number> => {
        const file = await written({}, async writer => {
            await writer.writeRows([row(noted(1))])
            for (let index = 0; index < imageCount; index++) await writer.addImage(images[index], { cell: 'A1' })
            for (let sheet = 2; sheet <= 4096; sheet++) {
                await writer.addSheet(`s${sheet}`)
                await writer.writeRows([row(noted(1))])
            }
        })
        return Object.keys(unzipSync(file)).length
    }
    // The writer reserves a drawing for the open sheet, so it stops 2 entries before the file reaches the limit.
    const free = MAX_ZIP_ENTRIES - (5 + 4096 + 3 * 4096 + 2) - 2
    assert.equal(await build(free), MAX_ZIP_ENTRIES - 2)
    await assert.rejects(build(free + 1), { code: 'LIMIT', message: /zip entries/ })
    const writer = openXlsxWriter(collect().stream, { maxEntryBytes: 100000, autoWidth: false } as XlsxWriterOptions)
    for (let index = 0; index < 4; index++) await writer.writeRows([row(noted(1, 'x'.repeat(30000)))])
    await assert.rejects(writer.end())
})

test('65,536 comments on narrow columns stay below a limit of processor time', async () => {
    const cell = noted(1, { text: 'n', width: 1000, height: 1000 })
    const rows: RowInput[] = new Array(4096).fill({ cells: new Array(16).fill(cell) })
    const { milliseconds } = await cpuTimed(async () => {
        const writer = createXlsxWriter(new Writable({ write: (_chunk, _encoding, done) => done() }), { columnWidths: new Array<number>(255).fill(0.1) })
        await writer.writeRows(rows)
        await writer.end()
    })
    assert.ok(milliseconds < 20000, `${milliseconds} ms`)
})

async function everything(options: XlsxWriterOptions): Promise<Buffer> {
    return written({
        richText: true, protection: true, conditionalFormats: [{ type: 'dataBar', range: 'B1:B', color: '#638ec6' }], ...options
    }, async writer => {
        const rows: RowInput[] = []
        for (let index = 0; index < 2000; index++) {
            rows.push({ cells: [noted(richText([{ text: 'a', bold: true }]), `long ${'x'.repeat(100)} ${index}`), { value: index }, { value: 'v', image: index % 500 === 0 ? { source: PNG } : undefined }] })
        }
        await writer.writeRows(rows)
        await writer.addImage(PNG, { cell: 'E1' })
        await writer.addChart({ type: 'column', series: [{ values: 'B1:B10' }], cell: 'F5' })
        await writer.addSheet('two')
        await writer.writeChunk('<tr><td data-comment="second" data-locked="false" colspan="2">b</td></tr>')
        await writer.addSheet('three')
        await writer.addImage(PNG, { cell: 'A1' })
    })
}

test('comments with protection, conditional formats, rich text, images and a chart', async () => {
    const file = await everything({})
    const all = parts(file)
    const sheet = all['xl/worksheets/sheet1.xml']
    assert.match(sheet, /<sheetProtection [^>]*\/>.*<conditionalFormatting .*<drawing r:id="rId1"\/><legacyDrawing r:id="rId2"\/><\/worksheet>$/s)
    const relationships = all['xl/worksheets/_rels/sheet1.xml.rels']
    assert.deepEqual(Array.from(relationships.matchAll(/Id="(rId\d)"/g), found => found[1]), ['rId1', 'rId2', 'rId3'])
    assert.equal(notes(file, 1).length, 2000)
    assert.equal(notes(file, 2).length, 1)
    assert.equal(all['xl/comments3.xml'], undefined)
    assert.ok(all['xl/drawings/drawing1.xml'].includes('<xdr:pic>'))
    assertStrictParts(file)
    const background = await everything({ backgroundCompression: true })
    const again = parts(background)
    assert.deepEqual(Object.keys(again).sort(), Object.keys(all).sort())
    for (const name of Object.keys(all)) assert.equal(again[name], all[name], name)
})

test('a comment does not change the calculated widths', async () => {
    const rows = (commented: boolean): RowInput[] => [row(commented ? noted('abc', 'a long note '.repeat(50)) : 'abc', 'second column text')]
    const columns = (file: Buffer) => /<cols>.*<\/cols>/.exec(parts(file)['xl/worksheets/sheet1.xml'])?.[0]
    assert.equal(columns(await written({}, writer => writer.writeRows(rows(true)))), columns(await written({}, writer => writer.writeRows(rows(false)))))
})

test('a password export holds the comments, and no temporary file holds their text', async () => {
    const secret = 'Confidential comment text'
    const search = async (password: string | undefined) => {
        const tempDir = newFolder()
        const output = path.join(newFolder(), 'out.xlsx')
        const writer = createXlsxWriter(output, { password, tempDir })
        for (let index = 0; index < 3000; index++) await writer.writeRows([row(noted('v', { text: `${secret} ${index}`, author: `${secret} author` }))])
        const found: string[] = []
        let spools = 0
        for (const entry of fs.readdirSync(tempDir, { recursive: true, withFileTypes: true })) {
            if (!entry.isFile()) continue
            const file = path.join((entry as unknown as { parentPath?: string, path: string }).parentPath ?? (entry as unknown as { path: string }).path, entry.name)
            if (/^(comments|shapes)-/.test(entry.name)) spools++
            const bytes = fs.readFileSync(file)
            if (bytes.includes(secret) || bytes.includes('<v:shape')) found.push(entry.name)
        }
        await writer.end()
        assert.deepEqual(fs.readdirSync(tempDir), [])
        return { found, spools, file: fs.readFileSync(output) }
    }
    const plain = await search(undefined)
    assert.equal(plain.spools, 2)
    assert.deepEqual(plain.found.filter(name => /^(comments|shapes)-/.test(name)).sort(), ['comments-1.tmp', 'shapes-1.tmp'])
    const protectedExport = await search('secret password')
    assert.ok(protectedExport.spools >= 2)
    assert.deepEqual(protectedExport.found, [])
    const opened = decryptFile(protectedExport.file, 'secret password').plain
    assert.deepEqual(notes(opened), notes(plain.file))
    assert.deepEqual(shapes(opened), shapes(plain.file))
})

test('abort and a stream that fails leave no temporary file', async () => {
    const big = (writer: XlsxWriter) => writer.writeRows(new Array<RowInput>(500).fill(row(noted('v', 'x'.repeat(1000)))))
    const tempDir = newFolder()
    const output = path.join(newFolder(), 'old.xlsx')
    fs.writeFileSync(output, 'old')
    for (const backgroundCompression of [false, true]) {
        const writer = createXlsxWriter(output, { tempDir, backgroundCompression, autoWidth: false })
        await big(writer)
        assert.notDeepEqual(fs.readdirSync(tempDir), [])
        await writer.abort()
        assert.deepEqual(fs.readdirSync(tempDir), [])
        assert.equal(fs.readFileSync(output, 'utf8'), 'old')

        let written = 0
        const failing = new Writable({
            write: (chunk: Buffer, _encoding, done) => {
                written += chunk.length
                done(written > 3000 ? new Error('disk full') : null)
            }
        })
        failing.on('error', () => {})
        const second = createXlsxWriter(failing, { tempDir, backgroundCompression, autoWidth: false })
        await assert.rejects(async () => {
            await big(second)
            await second.addSheet('two')
            await big(second)
            await second.end()
        }, /disk full/)
        await second.abort()
        assert.deepEqual(fs.readdirSync(tempDir), [])
    }
})

test('a comment in a template fails with UNSUPPORTED_FEATURE', async () => {
    const source = await written({}, writer => writer.writeRows([row('head'), row('{{a}}'), row('{{total}}')]))
    const unsupported = (error: unknown) => error instanceof TemplateError && error.code === 'UNSUPPORTED_FEATURE' && /omment/.test(error.message)
    const template = await openTemplate(source)
    const writers = [
        (writer: { writeRows(rows: RowInput[]): Promise<void> }) => writer.writeRows([row(noted(1))]),
        (writer: { writeObjects(objects: Record<string, unknown>[]): Promise<void> }) => writer.writeObjects([{ a: comment(1, 'n') }]),
        (writer: { writeChunk(html: string): Promise<void> }) => writer.writeChunk('<tr><td data-comment="n">1</td></tr>')
    ]
    for (const write of writers) {
        const writer = template.createWriter(collect().stream, { values: { total: 1 } })
        await assert.rejects(async () => {
            await write(writer)
            await writer.end()
        }, unsupported)
    }
    await assert.rejects(async () => {
        const writer = template.createWriter(collect().stream, { values: { total: comment(1, 'n') } })
        await writer.writeObjects([{ a: 1 }])
        await writer.end()
    }, unsupported)
    await template.close()
})

test('the CSV writer refuses a comment', async () => {
    const writer = createCsvWriter(collect().stream)
    await assert.rejects(writer.addRow([comment(1, 'n') as never]), { code: 'BAD_VALUE' })
})
