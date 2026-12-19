import * as path from 'path'
import { openWorkbook, readRows, xlsToXlsx } from '../../index'
import { outputPath } from '../shared/output-path'

async function main(): Promise<void> {
    const source = path.join(__dirname, 'input', 'old.xls')
    const destination = outputPath('21-new.xlsx')

    const workbook = await openWorkbook(source)
    try {
        console.log(`old.xls: format ${workbook.format}`)
        for await (const row of workbook.rows(0, { dateTimeZone: 'utc' })) {
            console.log(row.number, row.values)
        }
    } finally {
        await workbook.close()
    }

    const result = await xlsToXlsx(source, destination)
    console.log('rows written:', result.rows)

    for await (const row of readRows(destination, { dateTimeZone: 'utc' })) {
        console.log(row.number, row.values)
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
