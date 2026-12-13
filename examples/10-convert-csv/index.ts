import * as fs from 'fs'
import { once } from 'events'
import { ConvertError, csvToXlsx, jsonToXlsx, xlsxToCsv, xlsxToJson } from '../../index'
import { outputPath } from '../shared/output-path'

const ROW_COUNT = 100000

async function writeSourceCsv(file: string): Promise<void> {
    const stream = fs.createWriteStream(file)
    stream.write('id,customer,ordered,amount,note\n')
    for (let id = 1; id <= ROW_COUNT; id++) {
        const day = String(1 + (id % 28)).padStart(2, '0')
        const line = `${id},Customer ${id},2024-03-${day},${((id * 13.37) % 10000).toFixed(2)},"Line ${id}, with a comma"\n`
        if (!stream.write(line)) await once(stream, 'drain')
    }
    stream.end()
    await once(stream, 'finish')
}

async function main(): Promise<void> {
    const sourceCsv = outputPath('10-source.csv')
    const workbook = outputPath('10-convert-csv.xlsx')
    const backCsv = outputPath('10-back.csv')
    const ndjson = outputPath('10-orders.ndjson')
    const fromNdjson = outputPath('10-from-ndjson.xlsx')

    await writeSourceCsv(sourceCsv)

    const written = await csvToXlsx(sourceCsv, workbook, { sheetName: 'Orders' })
    console.log(`csvToXlsx: ${written.rows} rows in ${written.sheets.length} sheet`)

    const toCsv = await xlsxToCsv(workbook, backCsv, { sheet: 'Orders', bom: true })
    console.log(`xlsxToCsv: ${toCsv.rows} rows from the sheet ${toCsv.sheet}`)

    const toJson = await xlsxToJson(workbook, ndjson, { format: 'ndjson' })
    console.log(`xlsxToJson: ${toJson.rows} objects`)

    const again = await jsonToXlsx(ndjson, fromNdjson, { types: true })
    console.log(`jsonToXlsx: ${again.rows} rows`)

    try {
        await csvToXlsx(Buffer.from('a,b\n1,"a quote that never closes\n'), outputPath('10-bad.xlsx'))
    } catch (error) {
        if (!(error instanceof ConvertError)) throw error
        console.log(`Bad input: ${error.code}, record ${error.record}: ${error.message}`)
    }
}

main().catch(error => {
    console.error(error)
    process.exit(1)
})
