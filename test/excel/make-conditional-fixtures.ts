import * as fs from 'fs'
import * as path from 'path'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { ConditionalFormat, ConditionalOperator, ConditionalValue, createXlsxWriter, csvToXlsx, RowInput, XlsxWriterOptions } from '../../index'
import { columnName } from '../../src/xml'

/**
 * Writes the files and manifest.json for check-conditional.ps1: node -r ts-node/register test/excel/make-conditional-fixtures.ts <folder>
 * The manifest holds the expected rules in the order of their priority and the expected look of some cells. It has file names only.
 */

interface ExpectedRule {
    type: 'cellValue' | 'colorScale' | 'dataBar'
    range: string
    operator?: ConditionalOperator
    formula1?: string
    formula2?: string
    stopIfTrue?: boolean
    points?: { type: string, value?: string, color: string }[]
    color?: string
}

interface ExpectedCell {
    address: string
    fill?: string
    font?: string
    bold?: boolean
    italic?: boolean
    underline?: boolean
    strike?: boolean
}

interface ExpectedSheet {
    name: string
    rules: ExpectedRule[]
    cells: ExpectedCell[]
}

interface Fixture {
    file: string
    password?: string
    excelRefuses?: boolean
    sheets: ExpectedSheet[]
}

const RED = '#FF0000'
const GREEN = '#00B050'
const BLUE = '#0070C0'
const YELLOW = '#FFFF00'
const WHITE = '#FFFFFF'
const NONE = 'none'
const redFill = { backgroundColor: RED }
const OPERATORS: ConditionalOperator[] = ['lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'between', 'notBetween']

const folder = path.resolve(process.argv[2])
const fixtures: Fixture[] = []

async function make(file: string, options: XlsxWriterOptions, rows: RowInput[], sheet: Omit<ExpectedSheet, 'name'>, fixture: Omit<Fixture, 'file' | 'sheets'> = {}): Promise<void> {
    const writer = createXlsxWriter(path.join(folder, file), options)
    await writer.writeRows(rows)
    await writer.end()
    fixtures.push({ file, ...fixture, sheets: [{ name: 'Sheet1', ...sheet }] })
}

function row(...values: (string | number | boolean | Date | null)[]): RowInput {
    return { cells: values.map(value => ({ value })) }
}

function matches(operator: ConditionalOperator, cell: number | string, first: number | string, second: number | string): boolean {
    switch (operator) {
        case 'lessThan': return cell < first
        case 'lessThanOrEqual': return cell <= first
        case 'equal': return cell === first
        case 'notEqual': return cell !== first
        case 'greaterThanOrEqual': return cell >= first
        case 'greaterThan': return cell > first
        case 'between': return cell >= first && cell <= second
        case 'notBetween': return cell < first || cell > second
    }
}

const date = (day: number): Date => new Date(Date.UTC(2026, 0, day))
const serial = (day: number): number => 46022 + day

interface Kind {
    name: string
    cells: (string | number | boolean | Date)[]
    order: (number | string)[]
    value: ConditionalValue
    value2: ConditionalValue
    bounds: [number | string, number | string]
    formulas: [string, string]
}

const KINDS: Kind[] = [
    { name: 'number', cells: [-1, 5, 7, 9], order: [-1, 5, 7, 9], value: 5, value2: 7, bounds: [5, 7], formulas: ['=5', '=7'] },
    { name: 'text', cells: ['a', 'c', 'e', 'g'], order: ['a', 'c', 'e', 'g'], value: 'c', value2: 'e', bounds: ['c', 'e'], formulas: ['="c"', '="e"'] },
    { name: 'quotes', cells: ['a', 'c "x" & <y>', 'e', 'g'], order: ['a', 'c', 'e', 'g'], value: 'c "x" & <y>', value2: 'e', bounds: ['c', 'e'], formulas: ['="c ""x"" & <y>"', '="e"'] },
    { name: 'boolean', cells: [false, true, true, false], order: [0, 1, 1, 0], value: true, value2: true, bounds: [1, 1], formulas: ['=TRUE', '=TRUE'] },
    { name: 'date', cells: [date(1), date(5), date(7), date(9)], order: [1, 5, 7, 9], value: date(5), value2: date(7), bounds: [5, 7], formulas: [`=${serial(5)}`, `=${serial(7)}`] },
    { name: 'formula', cells: [1, 5, 7, 9], order: [1, 5, 7, 9], value: { formula: '=$BA$1' }, value2: { formula: '$BB$1' }, bounds: [5, 7], formulas: ['=$BA$1', '=$BB$1'] }
]

async function operators(): Promise<void> {
    const conditionalFormats: ConditionalFormat[] = []
    const rules: ExpectedRule[] = []
    const cells: ExpectedCell[] = []
    const rows: RowInput[] = [0, 1, 2, 3, 4].map(() => ({ cells: [] as { value: string | number | boolean | Date | null, style?: object }[] }))
    let column = 0
    for (const kind of KINDS) {
        for (const operator of OPERATORS) {
            const letter = columnName(column)
            const two = operator === 'between' || operator === 'notBetween'
            conditionalFormats.push({ type: 'cellValue', range: `${letter}2:${letter}`, operator, value: kind.value, ...(two ? { value2: kind.value2 } : {}), style: redFill })
            rules.push({ type: 'cellValue', range: `${letter}2:${letter}5`, operator, formula1: kind.formulas[0], ...(two ? { formula2: kind.formulas[1] } : {}) })
            rows[0].cells!.push({ value: `${kind.name} ${operator}` })
            for (let index = 0; index < 4; index++) {
                rows[index + 1].cells!.push({ value: kind.cells[index] })
                const match = matches(operator, kind.order[index], kind.bounds[0], kind.bounds[1])
                cells.push({ address: `${letter}${index + 2}`, fill: match ? RED : NONE })
            }
            column++
        }
    }
    while (rows[0].cells!.length < 52) rows[0].cells!.push({ value: null })
    rows[0].cells!.push({ value: 5 }, { value: 7 })
    await make('operators.xlsx', { conditionalFormats, dateTimeZone: 'utc' }, rows, { rules, cells })
}

async function scales(): Promise<void> {
    const low = { color: '#F8696B' }
    const high = { color: '#63BE7B' }
    const middle = '#FFEB84'
    const rows = [0, 1, 2].map(index => row(index * 50, index * 50, index + 1, index * 50, index * 50, date(1 + index), index * 50, index === 0 ? 50 : null))
    const ends = (letter: string): ExpectedCell[] => [{ address: `${letter}1`, fill: low.color }, { address: `${letter}3`, fill: high.color }]
    const three = (letter: string): ExpectedCell[] => [...ends(letter), { address: `${letter}2`, fill: middle }]
    const scale = (letter: string, points: ExpectedRule['points']): ExpectedRule => ({ type: 'colorScale', range: `${letter}1:${letter}3`, points })
    const colors = (type: string, value?: string) => [{ type: 'min', color: low.color }, { type, value, color: middle }, { type: 'max', color: high.color }]
    await make('scales.xlsx', {
        dateTimeZone: 'utc',
        conditionalFormats: [
            { type: 'colorScale', range: 'A1:A', min: low, max: high },
            { type: 'colorScale', range: 'B1:B', min: low, mid: { type: 'num', value: 50, color: middle }, max: high },
            { type: 'colorScale', range: 'C1:C', min: low, mid: { type: 'percentile', value: 50, color: middle }, max: high },
            { type: 'colorScale', range: 'D1:D', min: low, mid: { type: 'percent', value: 50, color: middle }, max: high },
            { type: 'colorScale', range: 'E1:E', min: low, mid: { type: 'formula', value: { formula: '$H$1' }, color: middle }, max: high },
            { type: 'colorScale', range: 'F1:F', min: { type: 'num', value: date(1), ...low }, max: { type: 'num', value: date(3), ...high } },
            { type: 'dataBar', range: 'G1:G', color: '#638EC6' }
        ]
    }, rows, {
        rules: [
            scale('A', [{ type: 'min', color: low.color }, { type: 'max', color: high.color }]),
            scale('B', colors('num', '50')),
            scale('C', colors('percentile', '50')),
            scale('D', colors('percent', '50')),
            scale('E', colors('formula', '=$H$1')),
            scale('F', [{ type: 'num', value: String(serial(1)), color: low.color }, { type: 'num', value: String(serial(3)), color: high.color }]),
            { type: 'dataBar', range: 'G1:G3', color: '#638EC6' }
        ],
        cells: [...ends('A'), ...three('B'), ...three('C'), ...three('D'), ...three('E'), ...ends('F')]
    })
}

async function styles(): Promise<void> {
    await make('styles.xlsx', {
        conditionalFormats: [
            { type: 'cellValue', range: 'A1:A1', operator: 'equal', value: 1, style: { color: '#9C0006', backgroundColor: '#FFC7CE', fontWeight: 'bold', italic: true, underline: true, strike: true } },
            { type: 'cellValue', range: 'B1:B1', operator: 'equal', value: 1, style: { color: '00F' } },
            { type: 'cellValue', range: 'C1:C1', operator: 'equal', value: 1, style: { fontWeight: 'normal', italic: false, underline: false, strike: false, backgroundColor: '#FFFF00' } }
        ]
    }, [{ cells: [{ value: 1 }, { value: 1 }, { value: 1, style: { fontWeight: 'bold', underline: true } }] }], {
        rules: ['A1', 'B1', 'C1'].map(address => ({ type: 'cellValue', range: address, operator: 'equal', formula1: '=1' })),
        cells: [
            { address: 'A1', fill: '#FFC7CE', font: '#9C0006', bold: true, italic: true, underline: true, strike: true },
            { address: 'B1', fill: NONE, font: '#0000FF', bold: false },
            { address: 'C1', fill: YELLOW, bold: false, underline: false }
        ]
    })
}

async function priorities(): Promise<void> {
    const rule = (range: string, style: object, extra: object = {}): ConditionalFormat => ({ type: 'cellValue', range, operator: 'greaterThan', value: 0, style, ...extra })
    const expected = (range: string, stopIfTrue = false): ExpectedRule => ({ type: 'cellValue', range, operator: 'greaterThan', formula1: '=0', stopIfTrue })
    await make('priorities.xlsx', {
        conditionalFormats: [
            rule('A1:A1', redFill),
            rule('A1:A1', { backgroundColor: GREEN, color: WHITE }),
            rule('B1:B1', { color: BLUE }, { stopIfTrue: true }),
            rule('B1:B1', { backgroundColor: YELLOW }),
            rule('C1:C1', { color: BLUE }),
            // Excel joins two rules with the same condition and style into one, so no two styles here are the same as above.
            rule('C1:C1', { backgroundColor: GREEN }),
            rule('D1:D3', { color: BLUE }, { stopIfTrue: true, value: 2 }),
            { type: 'colorScale', range: 'D1:D3', min: { color: RED }, max: { color: GREEN } }
        ]
    }, [row(1, 1, 1, 1), row(null, null, null, 2), row(null, null, null, 3)], {
        rules: [
            expected('A1'), expected('A1'), expected('B1', true), expected('B1'), expected('C1'), expected('C1'),
            { type: 'cellValue', range: 'D1:D3', operator: 'greaterThan', formula1: '=2', stopIfTrue: true },
            { type: 'colorScale', range: 'D1:D3', points: [{ type: 'min', color: RED }, { type: 'max', color: GREEN }] }
        ],
        cells: [
            { address: 'A1', fill: RED, font: WHITE },
            { address: 'B1', fill: NONE, font: BLUE },
            { address: 'C1', fill: GREEN, font: BLUE },
            { address: 'D1', fill: RED }, { address: 'D3', fill: NONE, font: BLUE }
        ]
    })
}

async function openRanges(): Promise<void> {
    const rule = (range: string | string[]): ConditionalFormat => ({ type: 'cellValue', range, operator: 'greaterThan', value: 0, style: redFill })
    const expected = (range: string): ExpectedRule => ({ type: 'cellValue', range, operator: 'greaterThan', formula1: '=0' })
    await make('open-ranges.xlsx', { conditionalFormats: [rule('A2:B'), rule(['C5:C', 'D1:D', 'F1:F20']), rule('E9:E'), { type: 'dataBar', range: 'G3:G', color: BLUE }] },
        [row(1, 1, 1, 1, 1, 1, 1), row(1, 1, 1, 1, 1, 1, 2), row(1, 1, 1, 1, 1, 1, 3), row(1, 1, 1, 1, 1, 1, 4)], {
            rules: [expected('A2:B4'), expected('D1:D4,F1:F20'), { type: 'dataBar', range: 'G3:G4', color: BLUE }],
            cells: [{ address: 'A1', fill: NONE }, { address: 'A2', fill: RED }, { address: 'B4', fill: RED }, { address: 'C1', fill: NONE }, { address: 'D4', fill: RED }, { address: 'E1', fill: NONE }]
        })
    await make('one-row.xlsx', { conditionalFormats: [rule('A1:A'), rule('A2:A')] }, [row(1)], { rules: [expected('A1')], cells: [{ address: 'A1', fill: RED }] })
    await make('empty.xlsx', { conditionalFormats: [rule('A1:A'), { type: 'dataBar', range: 'B1:B', color: BLUE }] }, [], { rules: [], cells: [] })
}

async function relative(): Promise<void> {
    const rows: RowInput[] = []
    for (let number = 1; number <= 12; number++) {
        const values: number[] = []
        for (let column = 0; column < 8; column++) values.push(number * 100 + column)
        rows.push(row(...values))
    }
    rows[1] = row(200, 201, 7, 203, 204, 205, 7)
    rows[9] = row(8, 901, 902, 903, 8)
    await make('relative.xlsx', { conditionalFormats: [{ type: 'cellValue', range: ['C2:C4', 'A10:A12'], operator: 'equal', value: { formula: 'E2' }, style: redFill }] }, rows, {
        rules: [{ type: 'cellValue', range: 'C2:C4,A10:A12', operator: 'equal' }],
        cells: [{ address: 'C2', fill: RED }, { address: 'A10', fill: RED }, { address: 'C3', fill: NONE }]
    })
}

/** A formula of `length` characters that is true, from texts of 255 characters at most. */
function longFormula(length: number): string {
    const texts: string[] = []
    for (let index = 0; index < 30; index++) texts.push(`"${'a'.repeat(250)}"`)
    const formula = `LEN(${texts.join('&')})>0`
    return formula.slice(0, -2) + ' '.repeat(length - formula.length) + '>0'
}

function patched(file: string, copy: string, change: (xml: string) => string): void {
    const parts = unzipSync(fs.readFileSync(path.join(folder, file)))
    const xml = strFromU8(parts['xl/worksheets/sheet1.xml'])
    const changed = change(xml)
    if (changed === xml) throw new Error(`No change in ${copy}`)
    parts['xl/worksheets/sheet1.xml'] = strToU8(changed)
    fs.writeFileSync(path.join(folder, copy), Buffer.from(zipSync(parts)))
    fixtures.push({ file: copy, excelRefuses: true, sheets: [] })
}

async function texts(): Promise<void> {
    const values = ['b'.repeat(255), '"'.repeat(255), '<a> & "b"', 'tab\there', 'line\nbreak', 'con\u0001trol', '_x0041_']
    const conditionalFormats: ConditionalFormat[] = values.map((value, index) => {
        const letter = columnName(index)
        return { type: 'cellValue', range: `${letter}1:${letter}1`, operator: 'equal', value, style: redFill }
    })
    await make('texts.xlsx', { conditionalFormats }, [row(...values)], {
        rules: values.map((_, index) => ({ type: 'cellValue', range: `${columnName(index)}1`, operator: 'equal' })),
        cells: values.map((_, index) => ({ address: `${columnName(index)}1`, fill: RED }))
    })
    await make('formula-8192.xlsx', { conditionalFormats: [{ type: 'cellValue', range: 'A1:A1', operator: 'notEqual', value: { formula: longFormula(8192) }, style: redFill }] }, [row(5)], {
        rules: [{ type: 'cellValue', range: 'A1', operator: 'notEqual' }],
        cells: [{ address: 'A1', fill: RED }]
    })
    patched('formula-8192.xlsx', 'refused-formula-8193.xlsx', xml => xml.replace('&gt;0</formula>', ' &gt;0</formula>'))
    patched('texts.xlsx', 'refused-text-256.xlsx', xml => xml.replace(`&quot;${'b'.repeat(255)}&quot;`, `&quot;${'b'.repeat(256)}&quot;`))
}

async function combined(): Promise<void> {
    await make('combined.xlsx', {
        password: 'open 123',
        protection: true,
        autoFilter: true,
        conditionalFormats: [{ type: 'cellValue', range: 'A2:A', operator: 'greaterThan', value: 1, style: redFill }]
    }, [{ cells: [{ value: 'n' }, { value: 'list' }] }, { cells: [{ value: 1 }, { value: 'x', list: ['x', 'y'] }] }, { cells: [{ value: 2, colspan: 2 }] }, { cells: [{ value: 'site', link: 'https://example.com' }] }], {
        rules: [{ type: 'cellValue', range: 'A2:A4', operator: 'greaterThan', formula1: '=1' }],
        cells: [{ address: 'A2', fill: NONE }, { address: 'A3', fill: RED }]
    }, { password: 'open 123' })
}

async function overflow(): Promise<void> {
    const file = 'overflow.xlsx'
    await csvToXlsx(Buffer.from('n\n1\n2\n3\n4\n5\n'), path.join(folder, file), {
        maxRows: 3,
        sheetOverflow: 'newSheet',
        conditionalFormats: [{ type: 'cellValue', range: 'A2:A', operator: 'greaterThan', value: 0, style: redFill }]
    })
    const sheet = (name: string, last: number): ExpectedSheet => ({
        name,
        rules: [{ type: 'cellValue', range: last === 2 ? 'A2' : `A2:A${last}`, operator: 'greaterThan', formula1: '=0' }],
        cells: [{ address: 'A1', fill: NONE }, { address: `A${last}`, fill: RED }]
    })
    fixtures.push({ file, sheets: [sheet('Sheet1', 3), sheet('Sheet1 (2)', 3), sheet('Sheet1 (3)', 2)] })
}

async function main(): Promise<void> {
    fs.mkdirSync(folder, { recursive: true })
    await operators()
    await scales()
    await styles()
    await priorities()
    await openRanges()
    await relative()
    await texts()
    await combined()
    await overflow()
    fs.writeFileSync(path.join(folder, 'manifest.json'), JSON.stringify(fixtures, null, 2))
}

main().catch(error => {
    console.error(error)
    process.exit(1)
})
