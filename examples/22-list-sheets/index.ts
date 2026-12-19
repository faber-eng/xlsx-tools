import * as fs from 'fs'
import * as path from 'path'
import { openWorkbook } from '../../index'
import { outputPath } from '../shared/output-path'

interface SheetReport {
    index: number
    name: string
    state: string
}

async function main(): Promise<void> {
    const workbook = await openWorkbook(path.join(__dirname, 'input', 'workbook.xlsx'))
    const report: { sheets: SheetReport[], byName: unknown[], byIndex: unknown[] } = { sheets: [], byName: [], byIndex: [] }

    try {
        for (const sheet of workbook.sheets) {
            console.log(sheet.index, sheet.name, sheet.state)
            report.sheets.push({ index: sheet.index, name: sheet.name, state: sheet.state })
        }

        for await (const row of workbook.rows('Customers')) {
            console.log('By name:', row.number, row.values)
            report.byName.push(row)
        }

        for await (const row of workbook.rows(2)) {
            console.log('By index:', row.number, row.values)
            report.byIndex.push(row)
        }
    } finally {
        await workbook.close()
    }

    fs.writeFileSync(outputPath('22-sheets.json'), JSON.stringify(report, null, 2) + '\n')
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
