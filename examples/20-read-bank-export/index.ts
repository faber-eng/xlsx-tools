import * as fs from 'fs'
import * as path from 'path'
import { openWorkbook, readRows } from '../../index'
import { outputPath } from '../shared/output-path'

const files = ['bank-html.xls', 'bank-spreadsheetml.xls', 'bank-tab.xls']

function describe(value: unknown): string {
    if (value === null) return 'null'
    if (value instanceof Date) return `Date ${value.toISOString().slice(0, 10)}`
    return `${typeof value} ${JSON.stringify(value)}`
}

async function main(): Promise<void> {
    const report: Record<string, { format: string, rows: string[] }> = {}

    for (const name of files) {
        const file = path.join(__dirname, 'input', name)
        const workbook = await openWorkbook(file)
        let format: string
        try {
            format = workbook.format
        } finally {
            await workbook.close()
        }

        const rows: string[] = []
        for await (const row of readRows(file, { dateTimeZone: 'utc' })) {
            const cells: string[] = []
            for (const value of row.values) cells.push(describe(value))
            rows.push(`row ${row.number}: ${cells.join(' | ')}`)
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
