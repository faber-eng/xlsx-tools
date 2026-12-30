import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { unzipSync } from 'fflate'
import { comment, createXlsxWriter, CellInput, csvToXlsx, formula, jsonToXlsx, link, openTemplate, richText, xlsToXlsx, XlsxWriter, XlsxWriterOptions } from '../index'
import { CellStyle } from '../src/style-registry'
import { XmlAttributes, XmlHandler, XmlScanner } from '../src/xml-scanner'
import { buildOds, odsTable } from './support/build-ods'
import { buildXls, cell as xlsCell } from './support/build-xls'
import { written } from './support/properties'

const TEXT = '"/><x a=" & < \' ]]>' as never
const SHEET_NAME = 'a"><x a=" & \'<b'
const HTML_TEXT = (TEXT as string).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')
const ODS_ROW = `<table:table-row><table:table-cell office:value-type="string"><text:p>${HTML_TEXT.replace(/>/g, '&gt;')}</text:p></table:table-cell></table:table-row>`
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')

class ForeignElements implements XmlHandler {
    readonly wantsText = false
    found = 0

    open(name: string, attributes: XmlAttributes): void {
        if (name === 'x' && attributes.get('a') !== undefined) this.found++
    }

    text(): void {}

    close(): void {}
}

function assertCleanParts(file: Buffer, name: string): void {
    const parts = unzipSync(file)
    for (const part of Object.keys(parts)) {
        if (!/\.(xml|rels|vml)$/.test(part)) continue
        const elements = new ForeignElements()
        const scanner = new XmlScanner(elements, `${name}: ${part}`, { strict: true })
        scanner.write(Buffer.from(parts[part]).toString('utf8'))
        scanner.end()
        assert.equal(elements.found, 0, `${name}: ${part} has an element from the text`)
    }
}

type Outcome = 'refused' | 'kept'

async function outcomeOf(name: string, make: () => Promise<Buffer>): Promise<Outcome> {
    let file: Buffer
    try {
        file = await make()
    } catch (error) {
        assert.ok(error instanceof Error, name)
        return 'refused'
    }
    assertCleanParts(file, name)
    return 'kept'
}

const withOptions = (options: Partial<XlsxWriterOptions>) => (): Promise<Buffer> => written(options, async writer => {
    await writer.writeHeader([{ cells: [{ value: 'a' }, { value: 'b' }] }])
    await writer.writeRows([{ cells: [{ value: 1 }, { value: 'text' }] }])
})
const withWriter = (use: (writer: XlsxWriter) => Promise<unknown>) => (): Promise<Buffer> => written({}, use)
const withCell = (cell: Partial<CellInput>) => withWriter(async writer => {
    await writer.writeHeader([{ cells: [{ value: 'a' }] }])
    await writer.writeRows([{ cells: [{ value: 1, ...cell } as CellInput] }])
})
const withStyle = (style: Partial<CellStyle>) => withCell({ style })
const withFormat = (format: object) => withOptions({ conditionalFormats: [format as never] })
const withImage = (options: object) => withWriter(async writer => {
    await writer.writeRows([{ cells: [{ value: 1 }] }])
    await writer.addImage(PNG, { cell: 'A1', ...options })
})
const withChart = (options: object) => withWriter(async writer => {
    await writer.writeHeader([{ cells: [{ value: 'a' }, { value: 'b' }] }])
    await writer.writeRows([{ cells: [{ value: 'c' }, { value: 1 }] }])
    await writer.addChart({ type: 'column', cell: 'D2', categories: 'A', series: [{ values: 'B' }], ...options })
})
const withColumn = (column: object) => withWriter(writer => writer.writeObjects([{ a: 1 }], [{ key: 'a', ...column }]))
const cellValue = { type: 'cellValue', range: 'A2:A9', operator: 'greaterThan', value: 1, style: { color: '#ff0000' } }
const scale = { type: 'colorScale', range: 'A2:A9', min: { color: '#ff0000' }, max: { color: '#00ff00' } }

async function filled(options: object, value: unknown, markers = '{{a}}'): Promise<Buffer> {
    const source = await written({}, writer => writer.writeRows([
        { cells: [{ value: '{{title}}' }] },
        { cells: [{ value: markers }] }
    ]))
    const template = await openTemplate(source)
    try {
        const chunks: Buffer[] = []
        const { PassThrough } = await import('node:stream')
        const output = new PassThrough()
        output.on('data', (chunk: Buffer) => chunks.push(chunk))
        const writer = template.createWriter(output, { values: { title: 'x' }, ...options })
        await writer.writeObjects([{ a: value }])
        await writer.end()
        return Buffer.concat(chunks)
    } finally {
        await template.close()
    }
}

async function converted(convert: (output: NodeJS.WritableStream) => Promise<unknown>): Promise<Buffer> {
    const { PassThrough } = await import('node:stream')
    const chunks: Buffer[] = []
    const output = new PassThrough()
    output.on('data', (chunk: Buffer) => chunks.push(chunk))
    await convert(output)
    return Buffer.concat(chunks)
}

const CASES: [string, Outcome, () => Promise<Buffer>][] = [
    ['style.textAlign', 'refused', withStyle({ textAlign: TEXT })],
    ['style.verticalAlign', 'refused', withStyle({ verticalAlign: TEXT })],
    ['style.borderStyle', 'refused', withStyle({ borderStyle: TEXT })],
    ['style.fontSize', 'refused', withStyle({ fontSize: TEXT })],
    ['style.color', 'kept', withStyle({ color: TEXT })],
    ['style.backgroundColor', 'kept', withStyle({ backgroundColor: TEXT })],
    ['style.borderColor', 'kept', withStyle({ borderColor: TEXT })],
    ['style.fontWeight', 'kept', withStyle({ fontWeight: TEXT })],
    ['style.numberFormat', 'kept', withStyle({ numberFormat: TEXT })],
    ['style.wrapText', 'kept', withStyle({ wrapText: TEXT })],
    ['style.underline', 'kept', withStyle({ underline: TEXT })],
    ['style.locked', 'kept', withStyle({ locked: TEXT })],
    ['cell.value', 'kept', withCell({ value: TEXT })],
    ['cell.type', 'kept', withCell({ type: TEXT })],
    ['cell.formula', 'kept', withCell({ formula: TEXT })],
    ['cell.arrayRange', 'kept', withCell({ formula: 'A1', arrayRange: TEXT } as never)],
    ['cell.link', 'kept', withCell({ value: TEXT, link: `https://example.com/${TEXT as string}` })],
    ['cell.list', 'kept', withCell({ list: [TEXT] })],
    ['cell.listFormula', 'kept', withCell({ listFormula: TEXT })],
    ['cell.colspan', 'kept', withCell({ colspan: TEXT })],
    ['cell.rowspan', 'kept', withCell({ rowspan: TEXT })],
    ['richText text', 'kept', withCell({ value: richText([{ text: TEXT, bold: true }]) })],
    ['richText color', 'refused', async () => withCell({ value: richText([{ text: 'a', color: TEXT }]) })()],
    ['richText fontSize', 'refused', async () => withCell({ value: richText([{ text: 'a', fontSize: TEXT }]) })()],
    ['richText verticalAlign', 'refused', async () => withCell({ value: richText([{ text: 'a', verticalAlign: TEXT }]) })()],
    ['comment text', 'kept', async () => withCell({ value: comment(1, TEXT) })()],
    ['comment author', 'kept', async () => withCell({ value: comment(1, { text: 'a', author: TEXT }) })()],
    ['formula()', 'kept', async () => withCell({ value: formula(TEXT, TEXT) as never })()],
    ['link()', 'kept', withColumn({}) && withWriter(writer => writer.writeObjects([{ a: link(`https://example.com/${TEXT as string}`, TEXT) }]))],
    ['sheetName', 'refused', withOptions({ sheetName: TEXT })],
    ['sheetName with permitted characters', 'kept', withOptions({ sheetName: SHEET_NAME })],
    ['sheetState', 'refused', withOptions({ sheetState: TEXT })],
    ['addSheet name', 'kept', withWriter(async writer => { await writer.addSheet(SHEET_NAME); await writer.writeRows([{ cells: [{ value: 1 }] }]) })],
    ['addSheet state', 'refused', withWriter(async writer => {
        await writer.addSheet('a')
        await writer.addSheet('b', { state: TEXT })
        await writer.writeRows([{ cells: [{ value: 1 }] }])
    })],
    ['columnWidths', 'refused', withOptions({ columnWidths: [TEXT] })],
    ['columns.width', 'refused', withOptions({ columns: [{ width: TEXT }] })],
    ['columns.wrap', 'refused', withOptions({ columns: [{ wrap: TEXT }] })],
    ['columns.verticalAlign', 'refused', withOptions({ columns: [{ verticalAlign: TEXT }] })],
    ['columns.locked', 'refused', withOptions({ columns: [{ locked: TEXT }] })],
    ['freezeRows', 'refused', withOptions({ freezeRows: TEXT })],
    ['autoFilter', 'kept', withOptions({ autoFilter: TEXT })],
    ['maxRowHeight', 'refused', withOptions({ maxRowHeight: TEXT })],
    ['maxColumnWidth', 'refused', withOptions({ autoWidth: true, maxColumnWidth: TEXT })],
    ['protection.password', 'kept', withOptions({ protection: { password: TEXT } })],
    ['protection.allow', 'refused', withOptions({ protection: { allow: { sort: TEXT } } })],
    ['conditional range', 'refused', withFormat({ ...cellValue, range: TEXT })],
    ['conditional operator', 'refused', withFormat({ ...cellValue, operator: TEXT })],
    ['conditional value', 'kept', withFormat({ ...cellValue, value: TEXT })],
    ['conditional formula', 'kept', withFormat({ ...cellValue, value: { formula: TEXT } })],
    ['conditional type', 'refused', withFormat({ ...cellValue, type: TEXT })],
    ['conditional stopIfTrue', 'refused', withFormat({ ...cellValue, stopIfTrue: TEXT })],
    ['conditional color', 'refused', withFormat({ ...cellValue, style: { color: TEXT } })],
    ['conditional fontWeight', 'refused', withFormat({ ...cellValue, style: { fontWeight: TEXT } })],
    ['scale color', 'refused', withFormat({ ...scale, min: { color: TEXT } })],
    ['scale type', 'refused', withFormat({ ...scale, min: { color: '#ff0000', type: TEXT, value: 1 } })],
    ['scale value', 'refused', withFormat({ ...scale, min: { color: '#ff0000', type: 'num', value: TEXT } })],
    ['scale formula', 'kept', withFormat({ ...scale, min: { color: '#ff0000', type: 'formula', value: { formula: TEXT } } })],
    ['data bar color', 'refused', withFormat({ type: 'dataBar', range: 'A2:A9', color: TEXT })],
    ['image alt', 'kept', withImage({ alt: TEXT })],
    ['image cell', 'refused', withImage({ cell: TEXT })],
    ['image width', 'refused', withImage({ width: TEXT })],
    ['image offsetX', 'refused', withImage({ offsetX: TEXT })],
    ['chart title', 'kept', withChart({ title: TEXT })],
    ['chart xAxisTitle', 'kept', withChart({ xAxisTitle: TEXT })],
    ['chart yAxisTitle', 'kept', withChart({ yAxisTitle: TEXT })],
    ['chart numberFormat', 'kept', withChart({ numberFormat: TEXT })],
    ['chart type', 'refused', withChart({ type: TEXT })],
    ['chart grouping', 'refused', withChart({ grouping: TEXT })],
    ['chart legend', 'refused', withChart({ legend: TEXT })],
    ['chart dataLabels', 'refused', withChart({ dataLabels: TEXT })],
    ['chart cell', 'refused', withChart({ cell: TEXT })],
    ['chart width', 'refused', withChart({ width: TEXT })],
    ['chart offsetY', 'refused', withChart({ offsetY: TEXT })],
    ['chart dataSheet', 'refused', withChart({ dataSheet: TEXT })],
    ['chart categories', 'refused', withChart({ categories: TEXT })],
    ['chart markers', 'refused', withChart({ type: 'line', markers: TEXT })],
    ['chart gridlines', 'refused', withChart({ gridlines: TEXT })],
    ['series name', 'kept', withChart({ series: [{ values: 'B', name: TEXT }] })],
    ['series color', 'refused', withChart({ series: [{ values: 'B', color: TEXT }] })],
    ['series values', 'refused', withChart({ series: [{ values: TEXT }] })],
    ['column.header', 'kept', withColumn({ header: TEXT })],
    ['column.format', 'kept', withColumn({ format: TEXT })],
    ['column.type', 'kept', withColumn({ type: TEXT })],
    ['column.list', 'kept', withColumn({ list: [TEXT] })],
    ['column.listFormula', 'kept', withColumn({ listFormula: TEXT })],
    ['column.listLastRow', 'refused', withColumn({ list: ['a'], listLastRow: TEXT })],
    ['object key', 'kept', withWriter(writer => writer.writeObjects([{ [TEXT as string]: TEXT }]))],
    ['template value', 'kept', () => filled({}, TEXT)],
    ['template single value', 'kept', () => filled({ values: { title: TEXT } }, 1)],
    ['template formula', 'kept', () => filled({}, formula(TEXT))],
    ['template link', 'kept', () => filled({}, link(`https://example.com/${TEXT as string}`, TEXT))],
    ['template rich text', 'kept', () => filled({}, richText([{ text: TEXT, bold: true }]))],
    ['HTML class and style', 'kept', withWriter(writer => writer.writeChunk(`<tr class="${HTML_TEXT}"><td class="${HTML_TEXT}" style="text-align:${HTML_TEXT};border-style:${HTML_TEXT}">1</td></tr>`))],
    ['.xls cell', 'kept', () => converted(output => xlsToXlsx(buildXls({ sheets: [{ name: 'S', records: [xlsCell.label(0, 0, 'a'), xlsCell.label(1, 0, TEXT)] }] }), output as never))],
    ['.ods cell', 'kept', () => converted(output => xlsToXlsx(buildOds(odsTable('S', ODS_ROW)), output as never))],
    ['CSV field', 'kept', () => converted(output => csvToXlsx(Buffer.from(`"${(TEXT as string).replace(/"/g, '""')}"\n`), output as never))],
    ['JSON key and value', 'kept', () => converted(output => jsonToXlsx(Buffer.from(JSON.stringify([{ [TEXT as string]: TEXT }])), output as never))]
]

test('no text of an option adds an element to a part', async () => {
    const problems: string[] = []
    for (const [name, expected, make] of CASES) {
        try {
            const outcome = await outcomeOf(name, make)
            if (outcome !== expected) problems.push(`${name}: ${outcome}, expected ${expected}`)
        } catch (error) {
            problems.push(`${name}: ${(error as Error).message}`)
        }
    }
    assert.deepEqual(problems, [])
})

const STYLE_VALUES: [keyof CellStyle, unknown[]][] = [
    ['textAlign', ['left', 'center', 'right', 'justify', 'fill', 'general', 'centerContinuous', 'distributed', '', undefined, null]],
    ['borderStyle', ['none', 'thin', 'medium', 'thick', 'hair', 'dotted', 'dashed', 'double', 'dashDot', 'dashDotDot', 'mediumDashed', 'mediumDashDot',
        'mediumDashDotDot', 'slantDashDot', '', undefined, null]],
    ['fontSize', [1, 10.5, 409, '12', '', undefined, null]]
]
const WRONG_VALUES: [keyof CellStyle, unknown[]][] = [
    ['textAlign', ['middle', 'Left', 5]],
    ['borderStyle', ['wavy', 'solid', 1]],
    ['fontSize', [0, -5, 0.5, 410, Number.NaN, Infinity, 'big', '12px']]
]

test('a style takes each value of the schema and refuses the others', async () => {
    for (const [key, values] of STYLE_VALUES) {
        for (const value of values) assertCleanParts(await withStyle({ [key]: value })(), `${key} ${String(value)}`)
    }
    for (const [key, values] of WRONG_VALUES) {
        for (const value of values) await assert.rejects(withStyle({ [key]: value })(), new RegExp(`Cell style: ${key} must be`), `${key} ${String(value)}`)
    }
})
