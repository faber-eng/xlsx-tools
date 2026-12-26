import * as fs from 'fs'
import * as path from 'path'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { RichTextRun, createXlsxWriter, openTemplate, richText } from '../../index'
import { prefixElements } from '../../src/xml-rewriter'

/**
 * Writes the files and manifest.json for check-rich-text.ps1: node -r ts-node/register test/excel/make-rich-text-fixtures.ts <folder>
 * The manifest holds the text of each cell and the expected font of each part of it. It has file names only.
 */

interface Font {
    name: string
    size: number
    color: string
    bold: boolean
    italic: boolean
    underline: 'none' | 'single' | 'double'
    strike: boolean
    superscript: boolean
    subscript: boolean
}

type Part = [string, Partial<Font>?]

interface ExpectedCell {
    sheet: string
    address: string
    text: string
    parts: (Font & { start: number, length: number })[]
}

interface Fixture {
    file: string
    cells: ExpectedCell[]
}

const CALIBRI: Font = { name: 'Calibri', size: 11, color: '#000000', bold: false, italic: false, underline: 'none', strike: false, superscript: false, subscript: false }
const STYLE = { fontSize: 20, fontWeight: 'bold' as const, color: '#0070C0', underline: true }
const STYLED: Font = { ...CALIBRI, size: 20, color: '#0070C0', bold: true, underline: 'single' }
const EMOJI = '\u{1F600}'

const folder = path.resolve(process.argv[2])
const fixtures: Fixture[] = []

function expected(sheet: string, address: string, cellFont: Font, parts: Part[]): ExpectedCell {
    let text = ''
    const found: ExpectedCell['parts'] = []
    for (const [piece, font] of parts) {
        found.push({ ...cellFont, ...font, start: text.length + 1, length: piece.length })
        text += piece
    }
    return { sheet, address, text, parts: found }
}

const SETTINGS: RichTextRun[] = [
    { text: 'plain ' },
    { text: 'bold ', bold: true },
    { text: 'italic ', italic: true },
    { text: 'under ', underline: true },
    { text: 'strike ', strike: true },
    { text: 'red ', color: '#c00000' },
    { text: 'big ', fontSize: 26 },
    { text: 'small ', fontSize: 8 },
    { text: 'x' },
    { text: '2', verticalAlign: 'superscript' },
    { text: ' H' },
    { text: '2', verticalAlign: 'subscript' },
    { text: 'O ' },
    { text: 'all', bold: true, italic: true, underline: true, strike: true, color: '#00b050', fontSize: 14 }
]

const SETTING_PARTS: Part[] = [
    ['plain '], ['bold ', { bold: true }], ['italic ', { italic: true }], ['under ', { underline: 'single' }], ['strike ', { strike: true }],
    ['red ', { color: '#C00000' }], ['big ', { size: 26 }], ['small ', { size: 8 }], ['x'], ['2', { superscript: true }], [' H'], ['2', { subscript: true }],
    ['O '], ['all', { bold: true, italic: true, underline: 'single', strike: true, color: '#00B050', size: 14 }]
]

async function objects(): Promise<void> {
    const file = 'objects.xlsx'
    const writer = createXlsxWriter(path.join(folder, file), { columnWidths: [60, 60, 40], protection: true })
    const off: RichTextRun[] = [{ text: 'cell style ' }, { text: 'not bold ', bold: false }, { text: 'no line ', underline: false }, { text: 'italic ', italic: true }, { text: 'own', color: '#ff0000', fontSize: 9 }]
    const escapes: RichTextRun[] = [{ text: 'say "a" & <b> ', bold: true }, { text: '_x0041_ ', italic: true }, { text: '_x00' }, { text: '42_ ', strike: true }, { text: '_x005F_', underline: true }, { text: ' tail\u0001' }]
    const pairs: RichTextRun[] = [{ text: 'a' + EMOJI[0], bold: true }, { text: EMOJI[1] + 'b', italic: true }, { text: EMOJI }, { text: ' é€', color: '#7030a0' }]
    const many: RichTextRun[] = []
    for (let index = 0; index < 1024; index++) many.push(index % 2 === 0 ? { text: 'a', bold: true } : { text: 'b' })
    await writer.writeRows([
        { cells: [{ value: richText(SETTINGS) }, { value: richText(SETTINGS), style: STYLE }, { value: richText(off), style: STYLE }] },
        { cells: [{ value: richText(escapes) }, { value: richText(pairs) }, { value: richText([{ text: 'no format ' }, { text: 'at all' }]), style: STYLE }] },
        { cells: [{ value: richText(many) }, { value: richText([{ text: 'a'.repeat(32757) }, { text: 'b'.repeat(20), bold: true }]) }, { value: richText([{ text: 'merged ' , bold: true }, { text: 'span', italic: true }]), colspan: 2 }] }
    ])
    await writer.end()
    const manyParts: Part[] = []
    for (let index = 0; index < 1024; index++) manyParts.push(index % 2 === 0 ? ['a', { bold: true }] : ['b'])
    const sheet = 'Sheet1'
    fixtures.push({ file, cells: [
        expected(sheet, 'A1', CALIBRI, SETTING_PARTS),
        expected(sheet, 'B1', STYLED, SETTING_PARTS.map(([text, font]): Part => [text, font])),
        expected(sheet, 'C1', STYLED, [['cell style '], ['not bold ', { bold: false }], ['no line ', { underline: 'none' }], ['italic ', { italic: true }], ['own', { color: '#FF0000', size: 9 }]]),
        expected(sheet, 'A2', CALIBRI, [['say "a" & <b> ', { bold: true }], ['_x0041_ ', { italic: true }], ['_x00'], ['42_ ', { strike: true }], ['_x005F_', { underline: 'single' }], [' tail']]),
        expected(sheet, 'B2', CALIBRI, [['a' + EMOJI, { bold: true }], ['b', { italic: true }], [EMOJI], [' é€', { color: '#7030A0' }]]),
        expected(sheet, 'C2', STYLED, [['no format at all']]),
        expected(sheet, 'A3', CALIBRI, manyParts),
        expected(sheet, 'B3', CALIBRI, [['a'.repeat(32757)], ['b'.repeat(10), { bold: true }]]),
        expected(sheet, 'C3', CALIBRI, [['merged ', { bold: true }], ['span', { italic: true }]])
    ] })
}

async function html(): Promise<void> {
    const file = 'html.xlsx'
    const writer = createXlsxWriter(path.join(folder, file), { richText: true, columnWidths: [60, 60] })
    await writer.writeHeader('<tr><th><b>Head</b> <i>one</i></th><th>Two</th></tr>')
    await writer.writeChunk('<tr><td>Pay <b>before <i>Friday</i></b>, H<sub>2</sub>O and x<sup>2</sup></td>'
        + '<td><strong>a</strong><em>b</em><ins>c</ins><u>d</u><s>e</s><strike>f</strike><del>g</del></td></tr>'
        + '<tr><td style="font-size:20px; font-weight:bold; color:#0070C0; text-decoration:underline">cell <span style="font-weight:normal; color:red">span</span> <i>in</i></td>'
        + '<td><span style="color:rgb(0,176,80); font-style:italic; text-decoration:line-through; font-size:16px">styled</span> <b><i>open</td></tr>')
    await writer.end()
    fixtures.push({ file, cells: [
        expected('Sheet1', 'A1', CALIBRI, [['Head', { bold: true }], [' '], ['one', { italic: true }]]),
        expected('Sheet1', 'A2', CALIBRI, [['Pay '], ['before ', { bold: true }], ['Friday', { bold: true, italic: true }], [', H'], ['2', { subscript: true }], ['O and x'], ['2', { superscript: true }]]),
        expected('Sheet1', 'B2', CALIBRI, [['a', { bold: true }], ['b', { italic: true }], ['cd', { underline: 'single' }], ['efg', { strike: true }]]),
        expected('Sheet1', 'A3', STYLED, [['cell '], ['span', { bold: false, color: '#FF0000' }], [' '], ['in', { italic: true }]]),
        expected('Sheet1', 'B3', CALIBRI, [['styled', { color: '#00B050', italic: true, strike: true, size: 16 }], [' '], ['open', { bold: true, italic: true }]])
    ] })
}

const ARIAL: Font = { ...CALIBRI, name: 'Arial', size: 20, color: '#C00000', bold: true }
const GEORGIA: Font = { ...CALIBRI, name: 'Georgia', size: 14, color: '#00B050', italic: true, underline: 'double', strike: true }

/** A template of the library writer with two other fonts in its area row. */
async function templateSource(prefix: string): Promise<Buffer> {
    const source = path.join(folder, `template-source${prefix}.xlsx`)
    const writer = createXlsxWriter(source, { columnWidths: [60, 60] })
    await writer.writeRows([
        { cells: [{ value: 'Items' }] },
        { cells: [{ value: '{{a}}', style: { fontSize: 20, fontWeight: 'bold', color: '#C00000' } }, { value: '{{b}}', style: { fontSize: 14, color: '#00B050' } }] }
    ])
    await writer.end()
    const files = unzipSync(fs.readFileSync(source))
    fs.rmSync(source)
    let styles = strFromU8(files['xl/styles.xml'])
    styles = styles.replace('<font><b/><sz val="20"/><color rgb="FFC00000"/><name val="Calibri"/></font>',
        '<font><b/><sz val="20"/><color rgb="FFC00000"/><name val="Arial"/><family val="2"/></font>')
    styles = styles.replace('<font><sz val="14"/><color rgb="FF00B050"/><name val="Calibri"/></font>',
        '<font><i/><strike/><u val="double"/><sz val="14"/><color rgb="FF00B050"/><name val="Georgia"/><family val="1"/></font>')
    if (!styles.includes('Arial') || !styles.includes('Georgia')) throw new Error('The fonts of the template are not in the styles')
    files['xl/styles.xml'] = strToU8(styles)
    if (prefix !== '') {
        const sheet = strFromU8(files['xl/worksheets/sheet1.xml'])
        const body = sheet.substring(sheet.indexOf('<worksheet'))
        const moved = prefixElements(body, prefix).replace('xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', `xmlns:${prefix}="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`)
        files['xl/worksheets/sheet1.xml'] = strToU8(sheet.substring(0, sheet.indexOf('<worksheet')) + moved)
    }
    return Buffer.from(zipSync(files))
}

async function templates(prefix: string): Promise<void> {
    const file = prefix === '' ? 'template.xlsx' : 'template-prefix.xlsx'
    const template = await openTemplate(await templateSource(prefix))
    const writer = template.createWriter(path.join(folder, file), { richText: true })
    const value = richText([{ text: 'cell ' }, { text: 'red ', color: '#ff0000' }, { text: 'small ', fontSize: 9 }, { text: 'off', bold: false, italic: false, strike: false, underline: false }, { text: '2', verticalAlign: 'superscript' }])
    await writer.writeRows([{ cells: [{ value }, { value }] }])
    await writer.writeObjects([{ a: value, b: richText([{ text: 'no format' }]) }])
    await writer.writeChunk('<tr><td>h <b>b</b> <i>i</i></td><td><sub>s</sub> <span style="color:#7030A0">c</span></td></tr>')
    await writer.end()
    await template.close()
    const parts = (cellFont: Font): Part[] => [['cell '], ['red ', { color: '#FF0000' }], ['small ', { size: 9 }], ['off', { bold: false, italic: false, strike: false, underline: 'none' }], ['2', { superscript: true }]]
    fixtures.push({ file, cells: [
        expected('Sheet1', 'A2', ARIAL, parts(ARIAL)),
        expected('Sheet1', 'B2', GEORGIA, parts(GEORGIA)),
        expected('Sheet1', 'A3', ARIAL, parts(ARIAL)),
        expected('Sheet1', 'B3', GEORGIA, [['no format']]),
        expected('Sheet1', 'A4', ARIAL, [['h '], ['b', { bold: true }], [' '], ['i', { italic: true }]]),
        expected('Sheet1', 'B4', GEORGIA, [['s', { subscript: true }], [' '], ['c', { color: '#7030A0' }]])
    ] })
}

async function main(): Promise<void> {
    fs.mkdirSync(folder, { recursive: true })
    await objects()
    await html()
    await templates('')
    await templates('x')
    fs.writeFileSync(path.join(folder, 'manifest.json'), JSON.stringify(fixtures, null, 2))
}

main().catch(error => {
    console.error(error)
    process.exit(1)
})
