import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as path from 'path'
import { unzipSync } from 'fflate'
import { openWorkbook } from '../index'

const examplesDirectory = __dirname
const rootDirectory = path.join(__dirname, '..')
const outputDirectory = path.join(examplesDirectory, 'output')
const runsOnBun = typeof process.versions.bun === 'string'
const runnerArguments = runsOnBun ? [] : ['-r', 'ts-node/register/transpile-only']

/** For each example, the files that it writes to `examples/output/`. An `.xlsx` file is compared as cell values, any other file as exact bytes. */
const checkedOutputs: Record<string, string[]> = {
    '13-merged-header-and-groups': ['13-orders.xlsx'],
    '14-sales-charts': ['14-sales-charts.xlsx'],
    '15-product-catalog-pictures': ['15-catalog.xlsx'],
    '16-order-form-with-lists': ['16-order-form.xlsx'],
    '17-split-across-sheets': ['17-orders.xlsx'],
    '18-xlsx-to-buffer': ['18-stock.xlsx'],
    '19-import-objects': ['19-import-result.json'],
    '20-read-bank-export': ['20-bank-export.json'],
    '21-convert-old-xls': ['21-new.xlsx'],
    '22-list-sheets': ['22-sheets.json'],
    '23-formulas-round-trip': ['23-quote.xlsx', '23-untrusted-copy.xlsx'],
    '24-workbook-to-json': ['24-orders.json', '24-orders.ndjson'],
    '25-json-to-xlsx': ['25-orders.xlsx', '25-events.xlsx', '25-errors.json'],
    '26-stop-export-on-timeout': ['26-stop-export.json', '26-orders.xlsx'],
    '27-web-frameworks': ['27-orders.xlsx']
}

const update = process.argv.includes('--update')

function isWorkbook(name: string): boolean {
    return name.endsWith('.xlsx')
}

function expectedName(outputName: string): string {
    return isWorkbook(outputName) ? `${outputName}.json` : outputName
}

function countParts(bytes: Buffer, prefix: string): number {
    let count = 0
    unzipSync(bytes, {
        filter: file => {
            if (file.name.startsWith(prefix) && !file.name.endsWith('/') && !file.name.includes('_rels/')) count++
            return false
        }
    })
    return count
}

/** The cell values of each sheet, as this library reads them, with the number of charts and pictures. */
async function describeWorkbook(file: string): Promise<Buffer> {
    const workbook = await openWorkbook(file)
    const sheets: unknown[] = []
    try {
        for (const sheet of workbook.sheets) {
            const rows: unknown[] = []
            for await (const row of workbook.rows(sheet.index, { formulas: true, dateTimeZone: 'utc' })) rows.push(row)
            sheets.push({ name: sheet.name, state: sheet.state, rows })
        }
    } finally {
        await workbook.close()
    }
    const bytes = fs.readFileSync(file)
    const description = { sheets, charts: countParts(bytes, 'xl/charts/'), pictures: countParts(bytes, 'xl/media/') }
    return Buffer.from(JSON.stringify(description, null, 2) + '\n')
}

async function actualBytes(outputName: string): Promise<Buffer> {
    const file = path.join(outputDirectory, outputName)
    if (!fs.existsSync(file)) throw new Error(`the example did not write ${outputName}`)
    return isWorkbook(outputName) ? describeWorkbook(file) : fs.readFileSync(file)
}

function firstDifference(expected: Buffer, actual: Buffer): string {
    const expectedLines = expected.toString('utf8').split('\n')
    const actualLines = actual.toString('utf8').split('\n')
    const count = Math.max(expectedLines.length, actualLines.length)
    for (let index = 0; index < count; index++) {
        if (expectedLines[index] !== actualLines[index]) {
            return `line ${index + 1}\n    expected: ${expectedLines[index] ?? '(no line)'}\n    actual:   ${actualLines[index] ?? '(no line)'}`
        }
    }
    return `byte ${expected.length === actual.length ? 'content' : 'length'} (expected ${expected.length} bytes, actual ${actual.length} bytes)`
}

function runExample(name: string): string | undefined {
    const result = spawnSync(process.execPath, [...runnerArguments, path.join(examplesDirectory, name, 'index.ts')], { cwd: rootDirectory, encoding: 'utf8', timeout: 120000 })
    if (result.status === 0) return undefined
    return `the program stopped with exit code ${result.status}\n${result.stderr}`
}

async function main(): Promise<void> {
    let failures = 0
    for (const name of Object.keys(checkedOutputs).sort()) {
        const outputs = checkedOutputs[name]
        for (const outputName of outputs) fs.rmSync(path.join(outputDirectory, outputName), { force: true })

        const failure = runExample(name)
        if (failure !== undefined) {
            failures++
            console.error(`FAIL ${name}: ${failure}`)
            continue
        }

        for (const outputName of outputs) {
            const expectedFile = path.join(examplesDirectory, name, 'expected', expectedName(outputName))
            try {
                const actual = await actualBytes(outputName)
                if (update) {
                    fs.mkdirSync(path.dirname(expectedFile), { recursive: true })
                    fs.writeFileSync(expectedFile, actual)
                    console.log(`updated ${name}/expected/${expectedName(outputName)}`)
                    continue
                }
                if (!fs.existsSync(expectedFile)) throw new Error(`the file ${path.relative(rootDirectory, expectedFile)} is missing`)
                const expected = fs.readFileSync(expectedFile)
                if (expected.equals(actual)) {
                    console.log(`ok   ${name}/${outputName}`)
                } else {
                    failures++
                    console.error(`FAIL ${name}/${outputName}: first difference at ${firstDifference(expected, actual)}`)
                }
            } catch (error) {
                failures++
                console.error(`FAIL ${name}/${outputName}: ${(error as Error).message}`)
            }
        }
    }
    if (failures > 0) {
        console.error(`${failures} check(s) failed`)
        process.exit(1)
    }
}

main().catch(error => {
    console.error(error)
    process.exit(1)
})
