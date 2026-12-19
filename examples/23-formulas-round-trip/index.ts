import * as path from 'path'
import { FormulaValue, ReadCellValue, createXlsxWriter, readRows } from '../../index'
import { outputPath } from '../shared/output-path'

type Grid = ReadCellValue[][]

const RISKY_FUNCTION = /\b(WEBSERVICE|HYPERLINK|CALL|REGISTER|EXEC|DDE)\s*\(/i
const EXTERNAL_REFERENCE = /\[\d+\]|'?[A-Za-z]:\\/

function isRisky(formulaText: string): boolean {
    return RISKY_FUNCTION.test(formulaText) || EXTERNAL_REFERENCE.test(formulaText)
}

function cellName(rowNumber: number, column: number): string {
    return String.fromCharCode(65 + column) + rowNumber
}

async function readGrid(file: string): Promise<Grid> {
    const grid: Grid = []
    for await (const row of readRows(file, { formulas: true })) grid.push(row.values)
    return grid
}

function replaceRiskyFormulas(grid: Grid): string[] {
    const replaced: string[] = []
    for (let index = 0; index < grid.length; index++) {
        for (let column = 0; column < grid[index].length; column++) {
            const value = grid[index][column]
            if (value instanceof FormulaValue && isRisky(value.formula)) {
                replaced.push(`${cellName(index + 1, column)} ${value.formula}`)
                grid[index][column] = value.result
            }
        }
    }
    return replaced
}

function setResult(grid: Grid, rowIndex: number, column: number, result: number): void {
    const old = grid[rowIndex][column] as FormulaValue
    grid[rowIndex][column] = new FormulaValue(old.formula, result, old.array)
}

function round2(value: number): number {
    return Math.round(value * 100) / 100
}

function changeInputs(grid: Grid): void {
    grid[1][1] = 3
    grid[2][2] = 14
    grid[3][1] = 6

    let quantity = 0
    let lineTotal = 0
    let withTax = 0
    for (let index = 1; index <= 3; index++) {
        const line = (grid[index][1] as number) * (grid[index][2] as number)
        const taxed = round2(line * 1.1)
        setResult(grid, index, 3, line)
        if (index === 1) {
            setResult(grid, index, 4, taxed)
        } else {
            grid[index][4] = taxed
        }
        quantity += grid[index][1] as number
        lineTotal += line
        withTax += taxed
    }
    setResult(grid, 4, 1, quantity)
    setResult(grid, 4, 3, lineTotal)
    setResult(grid, 4, 4, round2(withTax))
}

async function writeGrid(file: string, grid: Grid): Promise<void> {
    const writer = createXlsxWriter(file, { sheetName: 'Quote' })
    try {
        const rows = []
        for (const line of grid) {
            const cells = []
            for (const value of line) cells.push({ value })
            rows.push({ cells })
        }
        await writer.writeRows(rows)
        await writer.end()
    } catch (error) {
        await writer.abort(error as Error)
        throw error
    }
}

async function printFormulas(file: string): Promise<void> {
    for await (const row of readRows(file, { formulas: true })) {
        for (let column = 0; column < row.values.length; column++) {
            const value = row.values[column]
            if (value instanceof FormulaValue) {
                const range = value.array ? ` (array ${value.array})` : ''
                console.log(`${cellName(row.number, column)}  =${value.formula}${range}  result ${value.result}`)
            }
        }
    }
}

async function main(): Promise<void> {
    const quote = await readGrid(path.join(__dirname, 'input', 'template.xlsx'))
    console.log('risky formulas in template.xlsx:', replaceRiskyFormulas(quote).length)
    changeInputs(quote)
    const quoteFile = outputPath('23-quote.xlsx')
    await writeGrid(quoteFile, quote)
    console.log('23-quote.xlsx')
    await printFormulas(quoteFile)

    const supplier = await readGrid(path.join(__dirname, 'input', 'untrusted.xlsx'))
    const replaced = replaceRiskyFormulas(supplier)
    console.log('risky formulas in untrusted.xlsx:', replaced.length)
    for (const entry of replaced) console.log('  replaced by its result:', entry)
    const copyFile = outputPath('23-untrusted-copy.xlsx')
    await writeGrid(copyFile, supplier)
    console.log('23-untrusted-copy.xlsx')
    await printFormulas(copyFile)
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
