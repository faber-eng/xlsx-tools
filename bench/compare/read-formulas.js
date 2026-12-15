const fs = require('fs')
const os = require('os')
const path = require('path')
const { execFileSync } = require('child_process')

const [operation, rowsArgument, kind = 'plain'] = process.argv.slice(2)
const columns = 5

function inputPath(name, rows) {
    return path.join(os.tmpdir(), `xlsx-compare-formulas-${name}-${rows}.xlsx`)
}

function formulaFor(row, column) {
    const letter = String.fromCharCode(65 + column)
    return `$A${row}*${column + 2}+${letter}${row}+SUM(B${row}:C${row})`
}

async function writeFormulas(file, rows) {
    const { createXlsxWriter, FormulaValue } = require('../../dist/index.js')
    const writer = createXlsxWriter(file)
    for (let start = 0; start < rows; start += 1000) {
        const batch = []
        const end = Math.min(start + 1000, rows)
        for (let index = start; index < end; index++) {
            const row = index + 1
            const cells = []
            for (let column = 0; column < columns; column++) {
                cells.push({ value: new FormulaValue(formulaFor(row, column), row * (column + 1)) })
            }
            batch.push({ cells })
        }
        await writer.writeRows(batch)
    }
    await writer.end()
}

function writeSharedFile(file, rows) {
    const { Zip, ZipDeflate, strToU8 } = require('../../node_modules/fflate')
    const output = fs.createWriteStream(file)
    const zip = new Zip((error, chunk, final) => {
        if (error) throw error
        output.write(chunk)
        if (final) output.end()
    })
    const add = (name, text) => {
        const entry = new ZipDeflate(name, { level: 1 })
        zip.add(entry)
        entry.push(strToU8(text), true)
    }
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const packageRel = 'http://schemas.openxmlformats.org/package/2006/relationships'
    add('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>')
    add('_rels/.rels', `<?xml version="1.0"?><Relationships xmlns="${packageRel}"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
    add('xl/workbook.xml', `<?xml version="1.0"?><workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`)
    add('xl/_rels/workbook.xml.rels', `<?xml version="1.0"?><Relationships xmlns="${packageRel}"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`)
    const sheet = new ZipDeflate('xl/worksheets/sheet1.xml', { level: 1 })
    zip.add(sheet)
    sheet.push(strToU8(`<?xml version="1.0"?><worksheet xmlns="${main}"><sheetData>`))
    for (let start = 1; start <= rows; start += 1000) {
        let text = ''
        const end = Math.min(start + 999, rows)
        for (let row = start; row <= end; row++) {
            text += `<row r="${row}">`
            for (let column = 0; column < columns; column++) {
                const letter = String.fromCharCode(65 + column)
                const cell = `${letter}${row}`
                if (row === 1) text += `<c r="${cell}"><f t="shared" si="${column}" ref="${letter}1:${letter}${rows}">$A1*${column + 2}+${letter}1</f><v>${column + 1}</v></c>`
                else text += `<c r="${cell}"><f t="shared" si="${column}"/><v>${row * (column + 1)}</v></c>`
            }
            text += '</row>'
        }
        sheet.push(strToU8(text))
    }
    sheet.push(strToU8('</sheetData></worksheet>'), true)
    zip.end()
    return new Promise((resolve, reject) => { output.on('finish', resolve); output.on('error', reject) })
}

async function makeInput(kindName, rows) {
    const file = inputPath(kindName, rows)
    if (kindName === 'shared') await writeSharedFile(file, rows)
    else await writeFormulas(file, rows)
    return file
}

async function readAll(file) {
    const { readRows } = require('../../dist/index.js')
    let count = 0
    for await (const row of readRows(file, { formulas: true })) count += row.values.length > 0 ? 1 : 0
    return count
}

async function writeAll(rows) {
    const target = path.join(os.tmpdir(), `xlsx-compare-formulas-written-${rows}.xlsx`)
    await writeFormulas(target, rows)
    return target
}

async function measure(action) {
    let peak = 0
    const timer = setInterval(() => { peak = Math.max(peak, process.memoryUsage().rss) }, 20)
    const started = Date.now()
    const result = await action()
    clearInterval(timer)
    peak = Math.max(peak, process.memoryUsage().rss)
    return { seconds: (Date.now() - started) / 1000, peakRssMB: Math.round(peak / 1048576), result }
}

async function main() {
    const rows = Number(rowsArgument)
    if (operation === 'make') {
        await makeInput(kind, rows)
        return
    }
    if (operation === 'read') {
        const file = inputPath(kind, rows)
        if (!fs.existsSync(file)) execFileSync(process.execPath, [__filename, 'make', String(rows), kind], { stdio: 'inherit' })
        const result = await measure(() => readAll(file))
        console.log(JSON.stringify({ operation, kind, rows, seconds: result.seconds, peakRssMB: result.peakRssMB, counted: result.result, inputMB: +(fs.statSync(file).size / 1048576).toFixed(1) }))
        return
    }
    if (operation === 'write') {
        const result = await measure(() => writeAll(rows))
        console.log(JSON.stringify({ operation, rows, seconds: result.seconds, peakRssMB: result.peakRssMB, outputMB: +(fs.statSync(result.result).size / 1048576).toFixed(1) }))
        fs.rmSync(result.result, { force: true })
        return
    }
    throw new Error('usage: node read-formulas.js read|write|make <rows> [plain|shared]')
}

main().catch(error => { console.error(error); process.exit(1) })
