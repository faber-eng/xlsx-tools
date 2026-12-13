const fs = require('fs')
const os = require('os')
const path = require('path')
const { spawnSync } = require('child_process')

const operation = process.argv[2]
const rows = Number(process.argv[3] || 1000000)

const files = {
    xlsx: path.join(os.tmpdir(), `xlsx-compare-convert-${rows}.xlsx`),
    csv: path.join(os.tmpdir(), `xlsx-compare-convert-${rows}.csv`),
    ndjson: path.join(os.tmpdir(), `xlsx-compare-convert-${rows}.ndjson`)
}
const outputs = {
    xlsx: path.join(os.tmpdir(), `xlsx-compare-convert-out-${rows}.xlsx`),
    csv: path.join(os.tmpdir(), `xlsx-compare-convert-out-${rows}.csv`),
    ndjson: path.join(os.tmpdir(), `xlsx-compare-convert-out-${rows}.ndjson`)
}

const header = ['ID', 'Name', 'Email', 'Amount', 'Status']

function row(index) {
    return [index, `Customer ${index}`, `customer${index}@example.com`, (index * 13.37) % 10000, index % 2 === 0 ? 'paid' : 'open']
}

async function prepare() {
    const { createXlsxWriter, xlsxToCsv, xlsxToJson } = require('../../dist/index.js')
    const writer = createXlsxWriter(files.xlsx)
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
    await xlsxToCsv(files.xlsx, files.csv)
    await xlsxToJson(files.xlsx, files.ndjson, { format: 'ndjson' })
}

const runners = {
    'ours xlsx to csv': async () => require('../../dist/index.js').xlsxToCsv(files.xlsx, outputs.csv),
    'ours csv to xlsx': async () => require('../../dist/index.js').csvToXlsx(files.csv, outputs.xlsx),
    'ours xlsx to ndjson': async () => require('../../dist/index.js').xlsxToJson(files.xlsx, outputs.ndjson, { format: 'ndjson' }),
    'ours ndjson to xlsx': async () => require('../../dist/index.js').jsonToXlsx(files.ndjson, outputs.xlsx),
    'sheetjs xlsx to csv': async () => {
        const XLSX = require('xlsx')
        const book = XLSX.readFile(files.xlsx)
        fs.writeFileSync(outputs.csv, XLSX.utils.sheet_to_csv(book.Sheets[book.SheetNames[0]]))
    },
    'sheetjs csv to xlsx': async () => {
        const XLSX = require('xlsx')
        const book = XLSX.readFile(files.csv)
        XLSX.writeFile(book, outputs.xlsx, { compression: true })
    }
}

async function measure() {
    let peak = 0
    const timer = setInterval(() => { peak = Math.max(peak, process.memoryUsage().rss) }, 20)
    const started = Date.now()
    await runners[operation]()
    clearInterval(timer)
    peak = Math.max(peak, process.memoryUsage().rss)
    const target = operation.endsWith('csv') ? outputs.csv : operation.endsWith('ndjson') ? outputs.ndjson : outputs.xlsx
    console.log(JSON.stringify({ operation, rows, seconds: (Date.now() - started) / 1000, peakRssMB: Math.round(peak / 1048576), outputMB: +(fs.statSync(target).size / 1048576).toFixed(1) }))
    fs.unlinkSync(target)
}

function runAll() {
    if (!fs.existsSync(files.xlsx) || !fs.existsSync(files.csv) || !fs.existsSync(files.ndjson)) {
        const made = spawnSync(process.execPath, [__filename, 'prepare', String(rows)], { stdio: 'inherit' })
        if (made.status !== 0) process.exit(1)
    }
    const results = []
    for (const name of Object.keys(runners)) {
        const child = spawnSync(process.execPath, [__filename, name, String(rows)], { encoding: 'utf8', timeout: 1800000 })
        const lastLine = (child.stdout || '').trim().split('\n').pop()
        if (child.status === 0 && lastLine) {
            results.push(JSON.parse(lastLine))
        } else {
            const reason = /heap|memory|allocation/i.test(child.stderr || '') ? 'out of memory' : `exit ${child.status}`
            results.push({ operation: name, rows, failed: reason })
        }
        console.log(JSON.stringify(results[results.length - 1]))
    }
    console.log('\n| Operation | Seconds | Peak RSS (MB) | Output (MB) |\n|---|---|---|---|')
    for (const result of results) {
        console.log(result.failed
            ? `| ${result.operation} | failed: ${result.failed} | | |`
            : `| ${result.operation} | ${result.seconds} | ${result.peakRssMB} | ${result.outputMB} |`)
    }
}

if (operation === 'prepare') prepare().catch(error => { console.error(error); process.exit(1) })
else if (operation === 'all') runAll()
else if (runners[operation]) measure().catch(error => { console.error(error); process.exit(1) })
else {
    console.error(`Usage: node convert.js all|prepare|<operation> [rows]\nOperations: ${Object.keys(runners).join(', ')}`)
    process.exit(2)
}
