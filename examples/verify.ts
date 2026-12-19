import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as path from 'path'
import { strFromU8, unzipSync } from 'fflate'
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
    '27-web-frameworks': ['27-orders.xlsx'],
    '28-fill-template': ['28-invoice.xlsx']
}

const update = process.argv.includes('--update')

function isWorkbook(name: string): boolean {
    return name.endsWith('.xlsx')
}

function expectedName(outputName: string): string {
    return isWorkbook(outputName) ? `${outputName}.json` : outputName
}

function countParts(entries: Record<string, Uint8Array>, prefix: string): number {
    let count = 0
    for (const name of Object.keys(entries)) {
        if (name.startsWith(prefix) && !name.endsWith('/') && !name.includes('_rels/')) count++
    }
    return count
}

function attributeOf(tag: string, name: string): string | undefined {
    const match = new RegExp(`\\s${name}="([^"]*)"`).exec(tag)
    return match === null ? undefined : match[1]
}

function tagsOf(xml: string, tagName: string): string[] {
    const tags: string[] = []
    for (const match of xml.matchAll(new RegExp(`<${tagName}(?=[\\s/>])[^>]*>`, 'g'))) tags.push(match[0])
    return tags
}

function entryText(entries: Record<string, Uint8Array>, name: string): string {
    const entry = entries[name]
    return entry === undefined ? '' : strFromU8(entry)
}

function relationshipTargets(entries: Record<string, Uint8Array>, name: string): Record<string, string> {
    const targets: Record<string, string> = {}
    for (const tag of tagsOf(entryText(entries, name), 'Relationship')) {
        targets[attributeOf(tag, 'Id') ?? ''] = attributeOf(tag, 'Target') ?? ''
    }
    return targets
}

function sheetPaths(entries: Record<string, Uint8Array>): Record<string, string> {
    const targets = relationshipTargets(entries, 'xl/_rels/workbook.xml.rels')
    const paths: Record<string, string> = {}
    for (const tag of tagsOf(entryText(entries, 'xl/workbook.xml'), 'sheet')) {
        const target = targets[attributeOf(tag, 'r:id') ?? '']
        if (target !== undefined) paths[attributeOf(tag, 'name') ?? ''] = target.startsWith('/') ? target.slice(1) : `xl/${target}`
    }
    return paths
}

/** Features that the reader does not give. Each value comes from the XML of the sheet. */
function describeFeatures(entries: Record<string, Uint8Array>, sheetPath: string | undefined): Record<string, unknown> {
    if (sheetPath === undefined) return {}
    const xml = entryText(entries, sheetPath)
    const slash = sheetPath.lastIndexOf('/')
    const targets = relationshipTargets(entries, `${sheetPath.slice(0, slash)}/_rels/${sheetPath.slice(slash + 1)}.rels`)

    const merged: string[] = []
    for (const tag of tagsOf(xml, 'mergeCell')) merged.push(attributeOf(tag, 'ref') ?? '')
    const validations: string[] = []
    for (const tag of tagsOf(xml, 'dataValidation')) validations.push(`${attributeOf(tag, 'type') ?? ''} ${attributeOf(tag, 'sqref') ?? ''}`)
    const hyperlinks: string[] = []
    for (const tag of tagsOf(xml, 'hyperlink')) {
        const id = attributeOf(tag, 'r:id')
        hyperlinks.push(`${attributeOf(tag, 'ref') ?? ''} ${id === undefined ? attributeOf(tag, 'location') ?? '' : targets[id] ?? ''}`)
    }
    const panes: string[] = []
    for (const tag of tagsOf(xml, 'pane')) {
        panes.push(`x ${attributeOf(tag, 'xSplit') ?? 0} y ${attributeOf(tag, 'ySplit') ?? 0} ${attributeOf(tag, 'state') ?? ''}`)
    }
    const filters: string[] = []
    for (const tag of tagsOf(xml, 'autoFilter')) filters.push(attributeOf(tag, 'ref') ?? '')
    return { merged, validations, hyperlinks, frozenPanes: panes, autoFilters: filters }
}

function describeDefinedNames(entries: Record<string, Uint8Array>): string[] {
    const names: string[] = []
    for (const match of entryText(entries, 'xl/workbook.xml').matchAll(/<definedName(\s[^>]*)>([^<]*)<\/definedName>/g)) {
        const scope = attributeOf(match[1], 'localSheetId')
        const hidden = attributeOf(match[1], 'hidden') === '1' ? ' hidden' : ''
        names.push(`${attributeOf(match[1], 'name') ?? ''}${scope === undefined ? '' : ` sheet ${scope}`}${hidden} = ${match[2]}`)
    }
    return names
}

/** The cell values and features of each sheet, as this library reads them, with the number of charts and pictures, and the defined names. */
async function describeWorkbook(file: string): Promise<Buffer> {
    const bytes = fs.readFileSync(file)
    const entries = unzipSync(bytes)
    const paths = sheetPaths(entries)
    const workbook = await openWorkbook(file)
    const sheets: unknown[] = []
    try {
        for (const sheet of workbook.sheets) {
            const rows: unknown[] = []
            for await (const row of workbook.rows(sheet.index, { formulas: true, dateTimeZone: 'utc' })) rows.push(row)
            sheets.push({ name: sheet.name, state: sheet.state, ...describeFeatures(entries, paths[sheet.name]), rows })
        }
    } finally {
        await workbook.close()
    }
    const definedNames = describeDefinedNames(entries)
    const description = { sheets, charts: countParts(entries, 'xl/charts/'), pictures: countParts(entries, 'xl/media/'), ...(definedNames.length > 0 ? { definedNames } : {}) }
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

function coverageFailures(): string[] {
    const failures: string[] = []
    for (const folder of fs.readdirSync(examplesDirectory).sort()) {
        const expectedDirectory = path.join(examplesDirectory, folder, 'expected')
        if (!/^\d\d-/.test(folder) || !fs.existsSync(expectedDirectory)) continue
        const outputs = checkedOutputs[folder]
        if (outputs === undefined) {
            failures.push(`the example ${folder} has an expected/ folder, but it is not in checkedOutputs in verify.ts`)
            continue
        }
        const compared = new Set<string>()
        for (const outputName of outputs) compared.add(expectedName(outputName))
        for (const file of fs.readdirSync(expectedDirectory).sort()) {
            if (!compared.has(file)) failures.push(`the file ${folder}/expected/${file} is not compared by verify.ts`)
        }
    }
    for (const name of Object.keys(checkedOutputs)) {
        if (!fs.existsSync(path.join(examplesDirectory, name))) failures.push(`checkedOutputs in verify.ts lists ${name}, but the folder does not exist`)
    }
    return failures
}

async function main(): Promise<void> {
    const coverage = coverageFailures()
    if (coverage.length > 0) {
        for (const message of coverage) console.error(`FAIL ${message}`)
        console.error(`${coverage.length} coverage check(s) failed`)
        process.exit(1)
    }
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
