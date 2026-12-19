import * as path from 'path'
import { createXlsxWriter, formula } from '../../index'

const BOLD = { fontWeight: 'bold' as const }
const MONEY = { numberFormat: '#,##0' }

async function main(): Promise<void> {
    const writer = createXlsxWriter(path.join(__dirname, 'input', 'template.xlsx'), { sheetName: 'Invoice', columnWidths: [30, 12, 16, 16, 10] })
    await writer.writeRows([
        { cells: [{ value: 'Invoice', style: BOLD }] },
        { cells: [{ value: 'Customer' }, { value: '{{customer}}' }] },
        { cells: [{ value: 'Invoice number' }, { value: '{{number}}' }] },
        { cells: [{ value: 'Date' }, { value: '{{date}}' }] },
        { cells: [{ value: 'Grand total', style: BOLD }, { value: null }, { value: null }, { value: formula('SUM(D8:D8)'), style: { ...BOLD, ...MONEY } }] },
        { cells: [{ value: 'Item', style: BOLD }, { value: 'Quantity', style: BOLD }, { value: 'Unit price', style: BOLD }, { value: 'Line total', style: BOLD }, { value: 'Share', style: BOLD }], skipRows: 1 },
        {
            cells: [
                { value: '{{item}}' },
                { value: '{{quantity}}' },
                { value: '{{price}}', style: MONEY },
                { value: null, formula: 'B8*C8', style: MONEY },
                { value: null, formula: 'D8/$D$9', style: { numberFormat: '0.0%' } }
            ]
        },
        { cells: [{ value: 'Total', style: BOLD }, { value: formula('SUM(B8:B8)'), style: BOLD }, { value: null }, { value: formula('SUM(D8:D8)'), style: { ...BOLD, ...MONEY } }] }
    ])
    await writer.end()
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
