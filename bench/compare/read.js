const fs = require('fs')
const os = require('os')
const path = require('path')
const { execFileSync } = require('child_process')

const arg = process.argv[2]

function row(index) {
    return [index, `Customer ${index}`, `customer${index}@example.com`, (index * 13.37) % 10000, index % 2 === 0 ? 'paid' : 'open']
}
const header = ['ID', 'Name', 'Email', 'Amount', 'Status']

function inputPath(kind, rows) {
    return path.join(os.tmpdir(), `xlsx-compare-read-${kind}-${rows}.xlsx`)
}

async function writePlain(file, rows) {
    const { createXlsxWriter } = require('../../dist/index.js')
    const writer = createXlsxWriter(file)
    const headerCells = []
    for (const value of header) headerCells.push({ value })
    await writer.writeRows([{ cells: headerCells }])
    for (let start = 0; start < rows; start += 1000) {
        const batch = []
        for (let index = start; index < Math.min(start + 1000, rows); index++) {
            const cells = []
            for (const value of row(index)) cells.push({ value })
            batch.push({ cells })
        }
        await writer.writeRows(batch)
    }
    await writer.end()
}

async function writeSharedStrings(file, rows) {
    const ExcelJS = require('exceljs')
    const book = new ExcelJS.stream.xlsx.WorkbookWriter({ filename: file, useStyles: false, useSharedStrings: true })
    const sheet = book.addWorksheet('Sheet1')
    sheet.addRow(header).commit()
    for (let index = 0; index < rows; index++) sheet.addRow(row(index)).commit()
    sheet.commit()
    await book.commit()
}

function ensureInput(kind, rows) {
    const file = inputPath(kind, rows)
    if (!fs.existsSync(file)) {
        execFileSync(process.execPath, [__filename, kind === 'plain' ? 'make-plain' : 'make-shared', String(rows)], { stdio: 'inherit' })
    }
    return file
}

async function ours(file) {
    const { readRows } = require('../../dist/index.js')
    let count = 0
    for await (const row of readRows(file)) count += row.values.length > 0 ? 1 : 0
    return count
}

async function exceljsStream(file) {
    const ExcelJS = require('exceljs')
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(file, { worksheets: 'emit', sharedStrings: 'cache', hyperlinks: 'ignore', styles: 'ignore' })
    let count = 0
    for await (const sheet of reader) {
        for await (const row of sheet) count += row.values.length > 0 ? 1 : 0
    }
    return count
}

async function exceljsReadFile(file) {
    const ExcelJS = require('exceljs')
    const book = new ExcelJS.Workbook()
    await book.xlsx.readFile(file)
    let count = 0
    book.worksheets[0].eachRow(() => { count++ })
    return count
}

async function sheetjsReadFile(file) {
    const XLSX = require('xlsx')
    const book = XLSX.readFile(file)
    const rows = XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1 })
    return rows.length
}

const runners = {
    ours,
    'exceljs-stream': exceljsStream,
    'exceljs-readFile': exceljsReadFile,
    'sheetjs-readFile': sheetjsReadFile
}

function median(values) {
    const sorted = [...values].sort((a, b) => a - b)
    return sorted[Math.floor(sorted.length / 2)]
}

function runOnce(runner, kind, rows) {
    try {
        return JSON.parse(execFileSync(process.execPath, [__filename, runner, String(rows), kind], { encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'] }).trim())
    } catch {
        return { error: 'out of memory or crash' }
    }
}

function runAll() {
    const plans = [{ rows: 100000, runs: 3 }, { rows: 1000000, runs: 3 }]
    const kinds = process.argv[3] ? [process.argv[3]] : ['plain', 'shared']
    const names = Object.keys(runners)
    for (const kind of kinds) {
        for (const plan of plans) {
            ensureInput(kind, plan.rows)
            console.log(`\n${kind === 'plain' ? 'Plain input (our writer, inline strings)' : 'Shared strings input (exceljs writer)'}, ${plan.rows} rows, median of ${plan.runs}`)
            console.log('| Runner | Seconds | Peak RSS (MB) | Rows counted |')
            console.log('|---|---|---|---|')
            for (const name of names) {
                const results = []
                for (let run = 0; run < plan.runs; run++) {
                    const result = runOnce(name, kind, plan.rows)
                    if (result.error) { results.length = 0; console.log(`| ${name} | ${result.error} | | |`); break }
                    results.push(result)
                }
                if (results.length === 0) continue
                console.log(`| ${name} | ${median(results.map(item => item.seconds)).toFixed(2)} | ${median(results.map(item => item.peakRssMB))} | ${results[0].counted} |`)
            }
            fs.rmSync(inputPath(kind, plan.rows), { force: true })
        }
    }
}

if (arg === 'all') {
    runAll()
} else if (arg === 'make-plain') {
    writePlain(inputPath('plain', Number(process.argv[3])), Number(process.argv[3])).catch(error => { console.error(error); process.exit(1) })
} else if (arg === 'make-shared') {
    writeSharedStrings(inputPath('shared', Number(process.argv[3])), Number(process.argv[3])).catch(error => { console.error(error); process.exit(1) })
} else {
    const rows = Number(process.argv[3])
    const kind = process.argv[4] || 'plain'
    const file = ensureInput(kind, rows)
    let peak = 0
    const timer = setInterval(() => { peak = Math.max(peak, process.memoryUsage().rss) }, 20)
    const started = Date.now()
    runners[arg](file).then(counted => {
        clearInterval(timer)
        peak = Math.max(peak, process.memoryUsage().rss)
        console.log(JSON.stringify({ lib: arg, kind, rows, seconds: (Date.now() - started) / 1000, peakRssMB: Math.round(peak / 1048576), counted }))
    }).catch(error => { console.log(JSON.stringify({ lib: arg, rows, error: String(error.message).slice(0, 120) })); process.exit(1) })
}
