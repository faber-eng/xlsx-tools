import * as fs from 'fs'
import * as path from 'path'
import { buildXls, cell } from '../../test/support/build-xls'

const DATE_XF = 1
const MILLISECONDS_PER_DAY = 86400000
const EXCEL_EPOCH = Date.UTC(1899, 11, 30)

function serialOf(year: number, month: number, day: number): number {
    return (Date.UTC(year, month - 1, day) - EXCEL_EPOCH) / MILLISECONDS_PER_DAY
}

const header = ['Date', 'Product', 'Units', 'Amount']
const sales = [
    { date: serialOf(2026, 11, 3), product: 'Laptop', units: 4, amount: 5198 },
    { date: serialOf(2026, 11, 7), product: 'Monitor', units: 10, amount: 2990.5 },
    { date: serialOf(2026, 11, 12), product: 'Dock', units: 7, amount: 1043.75 }
]

const records: Buffer[] = []
for (let column = 0; column < header.length; column++) records.push(cell.label(0, column, header[column]))
for (let index = 0; index < sales.length; index++) {
    const row = index + 1
    records.push(cell.number(row, 0, sales[index].date, DATE_XF))
    records.push(cell.label(row, 1, sales[index].product))
    records.push(cell.number(row, 2, sales[index].units))
    records.push(cell.number(row, 3, sales[index].amount))
}

const file = buildXls({ sheets: [{ name: 'Sales', records }], xfFormats: [0, 14] })
fs.writeFileSync(path.join(__dirname, 'input', 'old.xls'), file)
