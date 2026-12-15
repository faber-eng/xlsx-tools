import * as fs from 'fs'
import * as path from 'path'
import { createXlsxWriter } from '../../index'
import type { AddChartOptions } from '../../index'
import { buildPng } from '../support/build-image'

interface Fixture {
    file: string
    sheet: number
    charts: { type: number, points: number, series: number }[]
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']

function monthRows(): Record<string, unknown>[] {
    const rows: Record<string, unknown>[] = []
    for (let index = 0; index < MONTHS.length; index++) {
        rows.push({ month: MONTHS[index], revenue: 100 + index * 10, cost: 60 + index * 5, profit: 40 + index * 5 })
    }
    return rows
}

const columns = [
    { key: 'month', header: 'Month' },
    { key: 'revenue', header: 'Revenue', format: '#,##0' },
    { key: 'cost', header: 'Cost', format: '#,##0' },
    { key: 'profit', header: 'Profit', format: '#,##0' }
]

async function single(folder: string, name: string, chart: AddChartOptions, expected: Fixture['charts'][number]): Promise<Fixture> {
    const file = path.join(folder, `${name}.xlsx`)
    const writer = createXlsxWriter(file, { sheetName: 'Data' })
    await writer.writeObjects(monthRows(), columns)
    await writer.addChart(chart)
    await writer.end()
    return { file, sheet: 1, charts: [expected] }
}

async function main(): Promise<void> {
    const folder = process.argv[2]
    fs.mkdirSync(folder, { recursive: true })
    const fixtures: Fixture[] = []
    const base = { cell: 'G2', categories: 'A' }
    fixtures.push(await single(folder, 'column-clustered', { ...base, type: 'column', series: [{ values: 'B' }, { values: 'C' }], title: 'Revenue and cost', xAxisTitle: 'Month', yAxisTitle: 'Amount' }, { type: 51, points: 12, series: 2 }))
    fixtures.push(await single(folder, 'column-stacked', { ...base, type: 'column', grouping: 'stacked', series: [{ values: 'C' }, { values: 'D' }], legend: 'bottom' }, { type: 52, points: 12, series: 2 }))
    fixtures.push(await single(folder, 'bar-clustered', { ...base, type: 'bar', series: [{ values: 'B', color: '#FF0000' }], dataLabels: true, numberFormat: '#,##0', legend: 'none' }, { type: 57, points: 12, series: 1 }))
    fixtures.push(await single(folder, 'bar-stacked', { ...base, type: 'bar', grouping: 'stacked', series: [{ values: 'C' }, { values: 'D' }], gridlines: false }, { type: 58, points: 12, series: 2 }))
    fixtures.push(await single(folder, 'line-markers', { ...base, type: 'line', series: [{ values: 'B', name: 'Sales' }, { values: 'C' }, { values: 'D' }], title: 'Trend' }, { type: 65, points: 12, series: 3 }))
    fixtures.push(await single(folder, 'line-plain', { ...base, type: 'line', markers: false, series: [{ values: 'B' }] }, { type: 4, points: 12, series: 1 }))
    fixtures.push(await single(folder, 'pie', { ...base, type: 'pie', series: [{ values: 'B' }], dataLabels: 'percent', title: 'Share', legend: 'bottom' }, { type: 5, points: 12, series: 1 }))
    fixtures.push(await single(folder, 'key-and-range', { cell: 'G2', type: 'column', categories: 'A2:A7', series: [{ values: { key: 'revenue' } }, { values: 'C2:C7', name: 'Cost' }] }, { type: 51, points: 12, series: 2 }))

    const dashboard = path.join(folder, 'dashboard.xlsx')
    const writer = createXlsxWriter(dashboard, { sheetName: 'Data' })
    await writer.writeObjects(monthRows(), columns)
    await writer.addSheet("Team's <summary> & more", { position: 0 })
    await writer.writeRows([{ cells: [{ value: 'Summary' }] }])
    await writer.addChart({ type: 'column', cell: 'A3', dataSheet: 'Data', categories: 'A', series: [{ values: 'B' }] })
    await writer.addChart({ type: 'line', cell: 'A22', dataSheet: 'Data', categories: 'A', series: [{ values: 'C' }], width: 320, height: 200 })
    await writer.end()
    fixtures.push({ file: dashboard, sheet: 1, charts: [{ type: 51, points: 12, series: 1 }, { type: 65, points: 12, series: 1 }] })

    const mixed = path.join(folder, 'mixed.xlsx')
    const mixedWriter = createXlsxWriter(mixed, { sheetName: 'Data' })
    await mixedWriter.writeObjects(monthRows(), columns)
    await mixedWriter.addImage(buildPng(40, 30), { cell: 'G2' })
    await mixedWriter.addChart({ type: 'bar', cell: 'G6', categories: 'A', series: [{ values: 'B' }] })
    await mixedWriter.addImage(buildPng(20, 20), { cell: 'G30' })
    await mixedWriter.end()
    fixtures.push({ file: mixed, sheet: 1, charts: [{ type: 57, points: 12, series: 1 }] })

    fs.writeFileSync(path.join(folder, 'manifest.json'), JSON.stringify(fixtures, null, 2))
}

main().catch(error => {
    console.error(error)
    process.exit(1)
})
