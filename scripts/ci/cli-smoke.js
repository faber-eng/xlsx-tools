const { spawnSync } = require('child_process')
const fs = require('fs')
const os = require('os')
const path = require('path')

const root = path.join(__dirname, '..', '..')
const cli = path.join(root, 'dist', 'cli.js')
const fixtures = path.join(root, 'test', 'fixtures', 'read')
const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-smoke-'))
let failures = 0

function run(label, args, expectedStatus, expectedOutput) {
    const result = spawnSync(process.execPath, [cli, ...args], { encoding: 'utf8', timeout: 120000 })
    const outputOk = !expectedOutput || (fs.existsSync(expectedOutput) && fs.statSync(expectedOutput).size > 0)
    if (result.status === expectedStatus && (expectedStatus !== 0 || outputOk)) {
        console.log(`ok   ${label}`)
        return
    }
    failures++
    console.error(`FAIL ${label}: exit ${result.status}, expected ${expectedStatus}, output ${outputOk ? 'present' : 'missing'}\n${result.stderr}`)
}

const csvFromXlsx = path.join(folder, 'from-xlsx.csv')
const xlsxFromCsv = path.join(folder, 'from-csv.xlsx')
const xlsxFromJson = path.join(folder, 'from-json.xlsx')
const xlsxFromXls = path.join(folder, 'from-xls.xlsx')
const jsonInput = path.join(folder, 'input.json')
const badInput = path.join(folder, 'bad.xlsx')
fs.writeFileSync(jsonInput, JSON.stringify([{ id: 1, name: 'a' }, { id: 2, name: 'b' }]))
fs.writeFileSync(badInput, 'this is not a workbook')

run('xlsx to csv', ['convert', path.join(fixtures, 'excel.xlsx'), csvFromXlsx], 0, csvFromXlsx)
run('csv to xlsx', ['convert', csvFromXlsx, xlsxFromCsv], 0, xlsxFromCsv)
run('json to xlsx', ['convert', jsonInput, xlsxFromJson], 0, xlsxFromJson)
run('xls to xlsx', ['convert', path.join(fixtures, 'excel.xls'), xlsxFromXls], 0, xlsxFromXls)
run('sheets', ['sheets', xlsxFromJson], 0)
run('bad input exits with 1', ['convert', badInput, path.join(folder, 'bad.csv')], 1)

fs.rmSync(folder, { recursive: true, force: true })
if (failures) process.exit(1)
