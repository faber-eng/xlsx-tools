import { createXlsxWriter, html, HtmlFragment } from '../../index'
import { keysetPages, loadTable, RegionSales } from '../shared/fake-db'
import { outputPath } from '../shared/output-path'

const headerStyle = 'background-color:#007bff; color:#ffffff; font-weight:bold'
const quarters = ['Q1', 'Q2', 'Q3', 'Q4']

function formatMoney(value: number): string {
    return value.toLocaleString('en-US')
}

async function main(): Promise<void> {
    const file = outputPath('02-multi-level-header.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'Sales 2026' })

    try {
        const quarterCells: HtmlFragment[] = []
        for (const quarter of quarters) quarterCells.push(html`<th style="${headerStyle}">${quarter}</th>`)

        await writer.writeHeader(html`
            <tr><th colspan="7" style="font-size:16px; font-weight:bold">Sales by branch, 2026 (IDR)</th></tr>
            <tr>
                <th rowspan="2" style="${headerStyle}">Region</th>
                <th rowspan="2" style="${headerStyle}">Branch</th>
                <th colspan="4" style="${headerStyle}">Quarterly sales</th>
                <th rowspan="2" style="${headerStyle}">Total</th>
            </tr>
            <tr>${quarterCells}</tr>`)

        const table = loadTable<RegionSales>('sales-by-region')
        for await (const page of keysetPages(table, 4)) {
            let rowsHtml = ''
            for (const sales of page) {
                const total = sales.q1 + sales.q2 + sales.q3 + sales.q4
                rowsHtml += html`
                    <tr>
                        <td class="text-left">${sales.region}</td>
                        <td class="text-left">${sales.branch}</td>
                        <td class="text-right">${formatMoney(sales.q1)}</td>
                        <td class="text-right">${formatMoney(sales.q2)}</td>
                        <td class="text-right">${formatMoney(sales.q3)}</td>
                        <td class="text-right">${formatMoney(sales.q4)}</td>
                        <td class="text-right font-bold">${formatMoney(total)}</td>
                    </tr>`
            }
            await writer.writeChunk(rowsHtml)
        }

        const result = await writer.end()
        console.log(`Wrote ${result.rows} rows to ${file}`)
    } catch (error) {
        await writer.abort(error as Error)
        throw error
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
