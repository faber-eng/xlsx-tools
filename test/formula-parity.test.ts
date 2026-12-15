import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { unzipSync, strFromU8 } from 'fflate'
import { CellValue, FormulaValue, ReadCellValue, readRows } from '../index'

interface GoldenCell {
    address: string
    kind: 'formula' | 'dataTable'
    formula: string
    formulaR1C1: string
    array: string | null
    value: CellValue
}

const directory = path.join(__dirname, 'fixtures', 'read', 'formulas')
const golden: Record<string, GoldenCell[]> = JSON.parse(fs.readFileSync(path.join(directory, 'formulas.json'), 'utf8'))
const files = ['formulas.xlsx', 'formulas.xml']

function columnIndex(letters: string): number {
    let index = 0
    for (let i = 0; i < letters.length; i++) index = index * 26 + letters.charCodeAt(i) - 64
    return index - 1
}

function split(address: string): { column: number, row: number } {
    const match = /^([A-Z]+)(\d+)$/.exec(address)
    assert.ok(match, address)
    return { column: columnIndex(match[1]), row: Number(match[2]) }
}

function normalized(text: string): string {
    return text.replace(/_xlfn\.|_xlws\./g, '').replace(/[A-Za-z_][A-Za-z0-9_.]*\[\[#This Row\],\[([^\]]+)\]\]/g, '[@$1]')
}

/** Excel shows a reference to a deleted sheet as #REF!A1 but saves #REF!. SpreadsheetML has no tables, so Excel saves #REF! for a structured reference. */
function expectedText(file: string, formula: string): string {
    const text = formula.slice(1).replace(/#REF!\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?/g, '#REF!')
    if (file !== 'formulas.xml') return text
    return text.replace(/[A-Za-z]*\[@[^\]]+\]|[A-Za-z]+\[[^\]]+\]/g, '#REF!')
}

async function readSheet(file: string, sheet: string): Promise<Map<number, ReadCellValue[]>> {
    const rows = new Map<number, ReadCellValue[]>()
    for await (const row of readRows(path.join(directory, file), { formulas: true, dates: false, sheet })) rows.set(row.number, row.values)
    return rows
}

for (const file of files) {
    for (const sheet of Object.keys(golden)) {
        test(`${file}, sheet ${sheet}: the reader gives the formula and the result of Excel for each cell`, async () => {
            const rows = await readSheet(file, sheet)
            const cells = golden[sheet] ?? []
            assert.ok(cells.length > 0 || sheet === 'Temp')
            for (const cell of cells) {
                const { column, row } = split(cell.address)
                const value = rows.get(row)?.[column]
                const where = `${sheet}!${cell.address} (${cell.formula})`
                if (cell.kind === 'dataTable') {
                    assert.ok(!(value instanceof FormulaValue), where)
                    assert.equal(value, cell.value, where)
                    continue
                }
                assert.ok(value instanceof FormulaValue, `${where}: expected a FormulaValue, got ${String(value)}`)
                assert.equal(normalized(value.formula), expectedText(file, cell.formula), where)
                assert.equal(value.result ?? '', cell.value ?? '', where)
                assert.equal(value.array ?? null, cell.array, where)
            }
        })
    }
}

test('the xlsx fixture writes every shared master before its dependants', () => {
    const entries = unzipSync(fs.readFileSync(path.join(directory, 'formulas.xlsx')))
    let sharedCells = 0
    for (const name of Object.keys(entries)) {
        if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(name)) continue
        const masters = new Set<string>()
        const cellPattern = /<f t="shared"([^>]*?)\/?>/g
        const xml = strFromU8(entries[name])
        for (let match = cellPattern.exec(xml); match !== null; match = cellPattern.exec(xml)) {
            const si = /si="(\d+)"/.exec(match[1])?.[1]
            assert.ok(si, name)
            sharedCells++
            if (/ref="/.test(match[1])) masters.add(si)
            else assert.ok(masters.has(si), `${name}: a dependant of si ${si} comes before its master`)
        }
    }
    assert.ok(sharedCells > 40)
})
