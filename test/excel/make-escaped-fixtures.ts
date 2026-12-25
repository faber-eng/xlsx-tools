import * as fs from 'fs'
import * as path from 'path'
import { createXlsxWriter, csvToXlsx, formula, link, openTemplate, RowInput, XlsxWriter, XlsxWriterOptions } from '../../index'
import { columnName } from '../../src/xml'
import { buildPackage, CT, MAIN_NS, rels, REL_NS, STYLES } from '../support/build-template'
import { colorPng } from '../support/real-image'

/**
 * Writes the files and manifest.json for check-escaped.ps1: node -r ts-node/register test/excel/make-escaped-fixtures.ts <folder>
 * Each check names a place in a file and the text that Excel must have there. It has file names only.
 */

interface Check {
    kind: 'value' | 'formula' | 'sheetName' | 'numberFormat' | 'list' | 'rule' | 'point' | 'series' | 'title' | 'axis' | 'alt' | 'format'
    sheet: number
    address?: string
    index?: number
    text: string
}

interface Fixture {
    file: string
    password?: string
    checks: Check[]
}

const FORMS = [
    '_x0041_', '_x005F_x0041_', '_x00e9_', '_x00E9_', '_x000d_', '_X0041_', '_x0041_x0042_', '_x005F_', '__x0041_', '_xD83D__xDE00_',
    '_x041_', '_x00041_', '_x005F_x005F_x0041_', '_xD800_', '_x0000_', '_xFFFF_', '_x005F_x0041_x0042_', '_x00G1_', '_x005f_x0041_',
    '_x0041__x0042_', 'a_x0041_b', 'file_x0020_name', 'x_x0041_&<"y">', '_x00_x0041_41_'
]
const UNQUOTED = FORMS.filter(form => form.indexOf('"') === -1)

const folder = path.resolve(process.argv[2])
const fixtures: Fixture[] = []

function quoted(text: string): string {
    return `"${text.replace(/"/g, '""')}"`
}

async function make(file: string, options: XlsxWriterOptions, run: (writer: XlsxWriter) => Promise<void>, checks: Check[]): Promise<void> {
    const writer = createXlsxWriter(path.join(folder, file), options)
    await run(writer)
    await writer.end()
    fixtures.push({ file, password: options.password, checks })
}

function textRows(): RowInput[] {
    return FORMS.map(value => ({ cells: [{ value, type: 'text' as const }] }))
}

function columnChecks(sheet: number, column: string, firstRow: number, texts: readonly string[]): Check[] {
    return texts.map((text, index) => ({ kind: 'value', sheet, address: `${column}${firstRow + index}`, text }))
}

async function cells(): Promise<void> {
    const checks: Check[] = [...columnChecks(1, 'A', 2, FORMS), ...columnChecks(2, 'A', 2, FORMS), ...columnChecks(3, 'A', 1, FORMS)]
    FORMS.forEach((text, index) => checks.push({ kind: 'value', sheet: 1, address: `${columnName(index + 1)}1`, text }))
    FORMS.forEach((text, index) => {
        checks.push({ kind: 'formula', sheet: 4, address: `A${index + 2}`, text: `=T(${quoted(text)})` })
        checks.push({ kind: 'value', sheet: 4, address: `A${index + 2}`, text })
        checks.push({ kind: 'formula', sheet: 4, address: `B${index + 2}`, text: `=HYPERLINK("https://example.com/a_x0020_b",${quoted(text)})` })
        checks.push({ kind: 'value', sheet: 4, address: `B${index + 2}`, text })
    })
    await make('cells.xlsx', {}, async writer => {
        await writer.writeHeader([{ cells: [{ value: 'h' }, ...FORMS.map(value => ({ value }))] }])
        await writer.writeRows(textRows())
        await writer.addSheet('objects')
        await writer.writeObjects(FORMS.map(value => ({ _x0041_: value })))
        await writer.addSheet('html')
        for (const value of FORMS) await writer.writeChunk(`<tr><td data-type="text">${value.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</td></tr>`)
        await writer.addSheet('formulas')
        await writer.writeObjects(FORMS.map(value => ({ f: formula(`T(${quoted(value)})`, value), l: link('https://example.com/a_x0020_b', value) })))
    }, checks)
    await make('password.xlsx', { password: 'escaped' }, writer => writer.writeRows(textRows()), columnChecks(1, 'A', 1, FORMS))
}

async function packed(): Promise<void> {
    const forms = UNQUOTED
    await csvToXlsx(Buffer.from(forms.map(value => `${value},,,,${value}`).join('\n')), path.join(folder, 'packed.xlsx'), { delimiter: ',', header: false, typed: false } as never)
    fixtures.push({ file: 'packed.xlsx', checks: [...columnChecks(1, 'A', 1, forms), ...columnChecks(1, 'E', 1, forms)] })
}

async function sheetNames(): Promise<void> {
    const names = UNQUOTED.map((form, index) => `${index}${form}`)
    const checks: Check[] = []
    names.forEach((name, index) => {
        checks.push({ kind: 'sheetName', sheet: index + 1, text: name })
        checks.push({ kind: 'value', sheet: names.length + 1, address: `A${index + 1}`, text: 'x' })
        checks.push({ kind: 'list', sheet: names.length + 1, address: `${columnName(index + 1)}2`, text: `='${name}'!$A$2:$A$2` })
    })
    await make('sheets.xlsx', { sheetName: names[0], autoFilter: true }, async writer => {
        for (let index = 0; index < names.length; index++) {
            if (index > 0) await writer.addSheet(names[index])
            await writer.writeHeader([{ cells: [{ value: 'h' }] }])
            await writer.writeRows([{ cells: [{ value: 'x' }] }])
        }
        await writer.addSheet('references', { autoFilter: false })
        await writer.writeHeader([{ cells: [{ value: 'h' }, ...names.map(name => ({ value: 'v', listFormula: `'${name}'!$A$2:$A$2` }))] }])
        const rows: RowInput[] = names.map(name => ({ cells: [{ value: null, formula: `'${name}'!A2` }] }))
        await writer.writeRows(rows)
    }, checks.map(check => check.kind === 'value' ? { ...check, address: `A${Number(check.address!.slice(1)) + 1}` } : check))
}

async function rules(): Promise<void> {
    const checks: Check[] = []
    UNQUOTED.forEach((text, index) => {
        checks.push({ kind: 'list', sheet: 1, address: `${columnName(index)}2`, text: `${text},z` })
        checks.push({ kind: 'numberFormat', sheet: 1, address: `${columnName(index)}2`, text: `"${text}"0` })
    })
    FORMS.forEach((text, index) => {
        checks.push({ kind: 'rule', sheet: 2, address: `A${index + 1}`, text: `=${quoted(text)}` })
        checks.push({ kind: 'point', sheet: 2, address: `B${index + 1}`, text: `=${quoted(text)}` })
    })
    const formats = FORMS.flatMap((text, index) => [
        { type: 'cellValue' as const, range: `A${index + 1}:A${index + 1}`, operator: 'equal' as const, value: { formula: quoted(text) }, style: { color: '#ff0000' } },
        { type: 'colorScale' as const, range: `B${index + 1}:B${index + 1}`, min: { type: 'formula' as const, value: { formula: quoted(text) }, color: '#ff0000' }, max: { color: '#00ff00' } }
    ])
    await make('rules.xlsx', {}, async writer => {
        await writer.writeHeader([{ cells: UNQUOTED.map(value => ({ value: 'h', list: [value, 'z'] })) }])
        await writer.writeRows([{ cells: UNQUOTED.map(value => ({ value: 1, style: { numberFormat: `"${value}"0` } })) }])
        await writer.addSheet('rules', { conditionalFormats: formats })
        await writer.writeRows(FORMS.map(() => ({ cells: [{ value: 1 }, { value: 2 }] })))
    }, checks)
}

async function objects(): Promise<void> {
    const checks: Check[] = []
    UNQUOTED.forEach((text, index) => {
        checks.push({ kind: 'series', sheet: 1, index, text })
        checks.push({ kind: 'title', sheet: 1, index, text })
        checks.push({ kind: 'axis', sheet: 1, index, text })
        checks.push({ kind: 'format', sheet: 1, index, text: `"${text}"0` })
        checks.push({ kind: 'alt', sheet: 1, index, text })
    })
    await make('objects.xlsx', {}, async writer => {
        await writer.writeRows([{ cells: [{ value: 1 }, { value: 2 }] }])
        for (let index = 0; index < UNQUOTED.length; index++) {
            const text = UNQUOTED[index]
            await writer.addImage(colorPng(2, 2, index), { cell: `D${index + 1}`, alt: text })
            await writer.addChart({ cell: `F${index * 16 + 1}`, type: 'column', title: text, xAxisTitle: text, numberFormat: `"${text}"0`, series: [{ values: 'A1:B1', name: text }] })
        }
    }, checks)
}

function handTemplate(prefix: string): Buffer {
    const p = prefix === '' ? '' : `${prefix}:`
    const namespace = prefix === '' ? `xmlns="${MAIN_NS}"` : `xmlns:${prefix}="${MAIN_NS}"`
    const cell = (reference: string, type: string, body: string): string => `<${p}c r="${reference}"${type}>${body}</${p}c>`
    const text = (reference: string, runs: string): string => cell(reference, ' t="inlineStr"', `<${p}is>${runs.replace(/(<\/?)/g, `$1${p}`)}</${p}is>`)
    const sheet = `<?xml version="1.0"?><${p}worksheet ${namespace}><${p}sheetData>`
        + `<${p}row r="1">${text('A1', '<t>a_x005F_x0041_b</t>')}${text('B1', '<t>{{one}}</t>')}${text('C1', '<t>_x005F_x0041_{{one}}</t>')}</${p}row>`
        + `<${p}row r="2">${text('A2', '<t>{{key_x005F_x0041_}}</t>')}${text('B2', '<t>c_x005F_x0041_d</t>')}${text('C2', '<r><t>_x00</t></r><r><t>41_</t></r>')}`
        + `${cell('D2', ' t="str"', `<${p}v>_x005F_x0042_</${p}v>`)}${cell('E2', '', `<${p}f>"_x005F_x0041_"&amp;A2</${p}f>`)}</${p}row>`
        + `</${p}sheetData></${p}worksheet>`
    return buildPackage({
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="s_x005F_x0041_" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL_NS}/styles" Target="styles.xml"/>`),
            'xl/styles.xml': STYLES,
            'xl/worksheets/sheet1.xml': sheet
        },
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml`, 'xl/styles.xml': `${CT}.spreadsheetml.styles+xml` }
    })
}

async function templates(): Promise<void> {
    for (const prefix of ['', 'x']) {
        const file = prefix === '' ? 'fill.xlsx' : 'fill-prefix.xlsx'
        const template = await openTemplate(handTemplate(prefix))
        const writer = template.createWriter(path.join(folder, file), { values: { one: '_x0041_' } })
        await writer.writeObjects(FORMS.map(value => ({ key_x0041_: value })))
        await writer.end()
        await template.close()
        const checks: Check[] = [
            { kind: 'sheetName', sheet: 1, text: 's_x0041_' },
            { kind: 'value', sheet: 1, address: 'A1', text: 'a_x0041_b' },
            { kind: 'value', sheet: 1, address: 'B1', text: '_x0041_' },
            { kind: 'value', sheet: 1, address: 'C1', text: '_x0041_{{one}}' },
            ...columnChecks(1, 'A', 2, FORMS)
        ]
        for (let index = 0; index < FORMS.length; index++) {
            checks.push(
                { kind: 'value', sheet: 1, address: `B${index + 2}`, text: 'c_x0041_d' },
                { kind: 'value', sheet: 1, address: `C${index + 2}`, text: '_x0041_' },
                { kind: 'value', sheet: 1, address: `D${index + 2}`, text: '_x0042_' },
                { kind: 'formula', sheet: 1, address: `E${index + 2}`, text: `="_x0041_"&A${index + 2}` }
            )
        }
        fixtures.push({ file, checks })
    }
}

async function main(): Promise<void> {
    fs.mkdirSync(folder, { recursive: true })
    await cells()
    await packed()
    await sheetNames()
    await rules()
    await objects()
    await templates()
    fs.writeFileSync(path.join(folder, 'manifest.json'), JSON.stringify(fixtures, null, 1))
}

main().catch(error => {
    console.error(error)
    process.exit(1)
})
