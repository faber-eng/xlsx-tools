const fs = require('fs')
const lib = process.argv[2]
const rows = Number(process.argv[3])
const out = require('path').join(require('os').tmpdir(), `xlsx-compare-${lib}-${rows}.xlsx`)

let peak = 0
const timer = setInterval(() => { peak = Math.max(peak, process.memoryUsage().rss) }, 20)

function row(index) {
    return [index, `Customer ${index}`, `customer${index}@example.com`, (index * 13.37) % 10000, index % 2 === 0 ? 'paid' : 'open']
}
const header = ['ID', 'Name', 'Email', 'Amount', 'Status']
const BATCH = 1000

async function ours() {
    const { createXlsxWriter } = require('../../dist/index.js')
    const writer = createXlsxWriter(out)
    await writer.writeRows([{ cells: header.map(value => ({ value })) }])
    for (let start = 0; start < rows; start += BATCH) {
        const batch = []
        for (let index = start; index < Math.min(start + BATCH, rows); index++) {
            const values = row(index)
            const cells = []
            for (const value of values) cells.push({ value })
            batch.push({ cells })
        }
        await writer.writeRows(batch)
    }
    await writer.end()
}

async function sheetjs() {
    const XLSX = require('xlsx')
    const data = [header]
    for (let index = 0; index < rows; index++) data.push(row(index))
    const sheet = XLSX.utils.aoa_to_sheet(data)
    const book = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(book, sheet, 'Sheet1')
    XLSX.writeFile(book, out, { compression: true })
}

async function exceljsStream() {
    const ExcelJS = require('exceljs')
    const book = new ExcelJS.stream.xlsx.WorkbookWriter({ filename: out, useStyles: true, useSharedStrings: false })
    const sheet = book.addWorksheet('Sheet1')
    sheet.addRow(header).commit()
    for (let index = 0; index < rows; index++) sheet.addRow(row(index)).commit()
    sheet.commit()
    await book.commit()
}

const runners = { ours, sheetjs, exceljs: exceljsStream }
const started = Date.now()
runners[lib]().then(() => {
    clearInterval(timer)
    peak = Math.max(peak, process.memoryUsage().rss)
    console.log(JSON.stringify({ lib, rows, seconds: (Date.now() - started) / 1000, peakRssMB: Math.round(peak / 1048576), sizeMB: +(fs.statSync(out).size / 1048576).toFixed(2) }))
    fs.unlinkSync(out)
}).catch(error => { console.log(JSON.stringify({ lib, rows, error: String(error.message).slice(0, 120) })); process.exit(1) })
