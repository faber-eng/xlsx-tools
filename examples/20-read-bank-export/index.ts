import * as fs from 'fs'
import * as path from 'path'
import { openWorkbook } from '../../index'
import { outputPath } from '../shared/output-path'

const files = ['bank-html.xls', 'bank-spreadsheetml.xls', 'bank-tab.xls']

const limits = { maxSourceBytes: 10_000_000, maxUncompressedBytes: 50_000_000, maxCells: 1_000_000, maxTextChars: 20_000_000 }

function describe(value: unknown): string {
    if (value === null) return 'null'
    if (value instanceof Date) return `Date ${value.toISOString().slice(0, 10)}`
    return `${typeof value} ${JSON.stringify(value)}`
}

async function main(): Promise<void> {
    const report: Record<string, { format: string, rows: string[] }> = {}

    for (const name of files) {
        const file = path.join(__dirname, 'input', name)
        const workbook = await openWorkbook(file, limits)
        const rows: string[] = []
        let format: string
        try {
            format = workbook.format
            for await (const row of workbook.rows(0, { dateTimeZone: 'utc' })) {
                let line = `row ${row.number}: `
                for (let index = 0; index < row.values.length; index++) {
                    if (index > 0) line += ' | '
                    line += describe(row.values[index])
                }
                rows.push(line)
            }
        } finally {
            await workbook.close()
        }
        report[name] = { format, rows }
        console.log(`${name}: format ${format}, ${rows.length} rows`)
    }

    fs.writeFileSync(outputPath('20-bank-export.json'), JSON.stringify(report, null, 2) + '\n')
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
