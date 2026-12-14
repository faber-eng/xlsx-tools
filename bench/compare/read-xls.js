const fs = require('fs')
const os = require('os')
const path = require('path')
const { execFileSync } = require('child_process')

const arg = process.argv[2]
const ROWS_PER_SHEET = 65536

function row(index) {
    return [index, `Customer ${index}`, `customer${index}@example.com`, (index * 13.37) % 10000, index % 2 === 0 ? 'paid' : 'open']
}

function inputPath(kind, sheets) {
    return path.join(os.tmpdir(), `xlsx-compare-read-xls-${kind}-${sheets}.xls`)
}

function writeWithSheetjs(file, sheets, sharedStrings) {
    const XLSX = require('xlsx')
    const book = XLSX.utils.book_new()
    for (let sheetIndex = 0; sheetIndex < sheets; sheetIndex++) {
        const rows = [['ID', 'Name', 'Email', 'Amount', 'Status']]
        for (let index = 1; index < ROWS_PER_SHEET; index++) rows.push(row(index))
        XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(rows), `Sheet${sheetIndex + 1}`)
    }
    XLSX.writeFile(book, file, { bookType: 'biff8', bookSST: sharedStrings })
}

function ensureInput(kind, sheets) {
    const file = inputPath(kind, sheets)
    if (!fs.existsSync(file)) {
        execFileSync(process.execPath, ['--max-old-space-size=12288', __filename, 'make', String(sheets), kind], { stdio: 'inherit' })
    }
    return file
}

async function ours(file) {
    const { openWorkbook } = require('../../dist/index.js')
    const workbook = await openWorkbook(file)
    let count = 0
    try {
        for (const sheet of workbook.sheets) {
            for await (const row of workbook.rows(sheet.index)) count += row.values.length > 0 ? 1 : 0
        }
    } finally {
        await workbook.close()
    }
    return count
}

async function sheetjsReadFile(file) {
    const XLSX = require('xlsx')
    const book = XLSX.readFile(file)
    let count = 0
    for (const name of book.SheetNames) count += XLSX.utils.sheet_to_json(book.Sheets[name], { header: 1 }).length
    return count
}

async function sheetjsDense(file) {
    const XLSX = require('xlsx')
    const book = XLSX.readFile(file, { dense: true })
    let count = 0
    for (const name of book.SheetNames) count += XLSX.utils.sheet_to_json(book.Sheets[name], { header: 1 }).length
    return count
}

const runners = { ours, 'sheetjs-readFile': sheetjsReadFile, 'sheetjs-dense': sheetjsDense }

function median(values) {
    const sorted = [...values].sort((a, b) => a - b)
    return sorted[Math.floor(sorted.length / 2)]
}

function runOnce(runner, kind, sheets) {
    try {
        return JSON.parse(execFileSync(process.execPath, ['--max-old-space-size=12288', __filename, runner, String(sheets), kind], { encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'] }).trim())
    } catch {
        return { error: 'out of memory or crash' }
    }
}

function runAll() {
    const plans = [{ sheets: 1, runs: 3 }, { sheets: 16, runs: 3 }]
    const kinds = process.argv[3] ? [process.argv[3]] : ['plain', 'shared']
    const names = Object.keys(runners)
    for (const kind of kinds) {
        for (const plan of plans) {
            const file = ensureInput(kind, plan.sheets)
            const size = (fs.statSync(file).size / 1048576).toFixed(1)
            console.log(`\n${kind === 'plain' ? 'Text in LABEL records' : 'Shared strings (SST)'}, ${plan.sheets} sheet(s) of ${ROWS_PER_SHEET} rows = ${plan.sheets * ROWS_PER_SHEET} rows, ${size} MB file, median of ${plan.runs}`)
            console.log('| Runner | Seconds | Peak RSS (MB) | Rows counted |')
            console.log('|---|---|---|---|')
            for (const name of names) {
                const results = []
                for (let run = 0; run < plan.runs; run++) {
                    const result = runOnce(name, kind, plan.sheets)
                    if (result.error) { results.length = 0; console.log(`| ${name} | ${result.error} | | |`); break }
                    results.push(result)
                }
                if (results.length === 0) continue
                console.log(`| ${name} | ${median(results.map(item => item.seconds)).toFixed(2)} | ${median(results.map(item => item.peakRssMB))} | ${results[0].counted} |`)
            }
            fs.rmSync(file, { force: true })
        }
    }
}

if (arg === 'all') {
    runAll()
} else if (arg === 'make') {
    const sheets = Number(process.argv[3])
    const kind = process.argv[4]
    writeWithSheetjs(inputPath(kind, sheets), sheets, kind === 'shared')
} else {
    const sheets = Number(process.argv[3])
    const kind = process.argv[4] || 'plain'
    const file = ensureInput(kind, sheets)
    let peak = 0
    const timer = setInterval(() => { peak = Math.max(peak, process.memoryUsage().rss) }, 20)
    const started = Date.now()
    runners[arg](file).then(counted => {
        clearInterval(timer)
        peak = Math.max(peak, process.memoryUsage().rss)
        console.log(JSON.stringify({ lib: arg, kind, sheets, seconds: (Date.now() - started) / 1000, peakRssMB: Math.round(peak / 1048576), counted }))
    }).catch(error => { console.log(JSON.stringify({ lib: arg, sheets, error: String(error.message).slice(0, 120) })); process.exit(1) })
}
