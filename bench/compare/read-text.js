const fs = require('fs')
const os = require('os')
const path = require('path')
const { execFileSync } = require('child_process')

const arg = process.argv[2]
const ROWS = Number(process.argv[3] || 1048576)

function inputPath(kind) {
    return path.join(os.tmpdir(), `xlsx-compare-read-text-${kind}-${ROWS}.${kind === 'html' ? 'xls' : 'xml'}`)
}

function textOf(index) {
    return `Customer ${index} with a longer name`
}

function dateOf(index) {
    const day = 1 + (index % 28)
    return `2021-03-${String(day).padStart(2, '0')}T00:00:00.000`
}

function writeSpreadsheetMl(file) {
    const handle = fs.openSync(file, 'w')
    fs.writeSync(handle, '<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Styles><Style ss:ID="d"><NumberFormat ss:Format="Short Date"/></Style></Styles><Worksheet ss:Name="Data"><Table>')
    let block = ''
    for (let index = 1; index <= ROWS; index++) {
        block += `<Row><Cell><Data ss:Type="Number">${index}</Data></Cell><Cell><Data ss:Type="String">${textOf(index)}</Data></Cell><Cell><Data ss:Type="String">customer${index}@example.com</Data></Cell>` +
            `<Cell><Data ss:Type="Number">${(index * 13.37) % 10000}</Data></Cell><Cell><Data ss:Type="String">${index % 2 === 0 ? 'paid' : 'open'}</Data></Cell>` +
            `<Cell ss:StyleID="d"><Data ss:Type="DateTime">${dateOf(index)}</Data></Cell><Cell><Data ss:Type="Boolean">${index % 2}</Data></Cell>` +
            `<Cell><Data ss:Type="String">Region ${index % 17}</Data></Cell><Cell><Data ss:Type="Number">${index * 3}</Data></Cell><Cell><Data ss:Type="String">note ${index}</Data></Cell></Row>\n`
        if (block.length > 1000000) {
            fs.writeSync(handle, block)
            block = ''
        }
    }
    fs.writeSync(handle, `${block}</Table></Worksheet></Workbook>`)
    fs.closeSync(handle)
}

function writeHtml(file) {
    const handle = fs.openSync(file, 'w')
    fs.writeSync(handle, '<html><head><meta charset="utf-8"></head><body><table>')
    let block = ''
    for (let index = 1; index <= ROWS; index++) {
        block += `<tr><td>${index}</td><td>${textOf(index)}</td><td>customer${index}@example.com</td><td>${((index * 13.37) % 10000).toFixed(2)}</td>` +
            `<td>${index % 2 === 0 ? 'paid' : 'open'}</td><td>${dateOf(index).substring(0, 10)}</td><td>${index % 2 ? 'TRUE' : 'FALSE'}</td>` +
            `<td>Region ${index % 17}</td><td>${index * 3}</td><td>note ${index}</td></tr>\n`
        if (block.length > 1000000) {
            fs.writeSync(handle, block)
            block = ''
        }
    }
    fs.writeSync(handle, `${block}</table></body></html>`)
    fs.closeSync(handle)
}

function ensureInput(kind) {
    const file = inputPath(kind)
    if (!fs.existsSync(file)) {
        if (kind === 'html') writeHtml(file)
        else writeSpreadsheetMl(file)
    }
    return file
}

async function ours(file) {
    const { readRows } = require('../../dist/index.js')
    let count = 0
    for await (const row of readRows(file)) count += row.values.length > 0 ? 1 : 0
    return count
}

async function sheetjsReadFile(file) {
    const XLSX = require('xlsx')
    const book = XLSX.readFile(file)
    return XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1 }).length
}

async function sheetjsDense(file) {
    const XLSX = require('xlsx')
    const book = XLSX.readFile(file, { dense: true })
    return XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1 }).length
}

const runners = { ours, 'sheetjs-readFile': sheetjsReadFile, 'sheetjs-dense': sheetjsDense }

function median(values) {
    const sorted = [...values].sort((a, b) => a - b)
    return sorted[Math.floor(sorted.length / 2)]
}

function runOnce(runner, kind) {
    try {
        return JSON.parse(execFileSync(process.execPath, ['--max-old-space-size=12288', __filename, runner, String(ROWS), kind], { encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'], maxBuffer: 1048576 }).trim())
    } catch {
        return { error: 'out of memory or crash' }
    }
}

function runAll() {
    const names = Object.keys(runners)
    for (const kind of ['spreadsheetml', 'html']) {
        const file = ensureInput(kind)
        const size = (fs.statSync(file).size / 1048576).toFixed(1)
        console.log(`\n${kind === 'html' ? 'HTML table' : 'SpreadsheetML 2003'}, ${ROWS} rows of 10 cells, ${size} MB file, median of 3`)
        console.log('| Runner | Seconds | Peak RSS (MB) | Rows counted |')
        console.log('|---|---|---|---|')
        for (const name of names) {
            const results = []
            for (let run = 0; run < 3; run++) {
                const result = runOnce(name, kind)
                if (result.error) { results.length = 0; console.log(`| ${name} | ${result.error} | | |`); break }
                results.push(result)
            }
            if (results.length === 0) continue
            console.log(`| ${name} | ${median(results.map(item => item.seconds)).toFixed(2)} | ${median(results.map(item => item.peakRssMB))} | ${results[0].counted} |`)
        }
        fs.rmSync(file, { force: true })
    }
}

if (arg === 'all') {
    runAll()
} else {
    const kind = process.argv[4] || 'spreadsheetml'
    const file = ensureInput(kind)
    let peak = 0
    const timer = setInterval(() => { peak = Math.max(peak, process.memoryUsage().rss) }, 20)
    const started = Date.now()
    runners[arg](file).then(counted => {
        clearInterval(timer)
        peak = Math.max(peak, process.memoryUsage().rss)
        console.log(JSON.stringify({ lib: arg, kind, seconds: (Date.now() - started) / 1000, peakRssMB: Math.round(peak / 1048576), counted }))
    }).catch(error => { console.log(JSON.stringify({ lib: arg, error: String(error.message).slice(0, 120) })); process.exit(1) })
}
