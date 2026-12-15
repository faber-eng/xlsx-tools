import { FormulaValue, readRows, XlsxReadError } from '../../index'

const limits = { maxSourceBytes: 50_000_000, maxUncompressedBytes: 500_000_000, maxTextChars: 200_000_000, maxCells: 200_000_000 }

async function main(): Promise<void> {
    let rows = 0
    let characters = 0
    try {
        for await (const row of readRows(process.argv[2], { formulas: true, ...limits })) {
            rows++
            for (const value of row.values) if (value instanceof FormulaValue) characters += value.formula.length
        }
        console.log(JSON.stringify({ rows, characters }))
    } catch (error) {
        if (!(error instanceof XlsxReadError)) throw error
        console.log(JSON.stringify({ code: error.code }))
    }
}

main()
