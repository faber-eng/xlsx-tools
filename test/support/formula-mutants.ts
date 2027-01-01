import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openWorkbook, XlsxReadError } from '../../index'
import { assertWithin, startClock, type Elapsed } from './cpu-time'
import { collectGarbage } from './runtime'

export const iterations = Number(process.env.FORMULA_FUZZ_ITERATIONS ?? 20000)
const partCount = 4

export function createRandom(seed: number): () => number {
    let state = seed >>> 0
    return () => {
        state = (state + 0x6D2B79F5) >>> 0
        let mixed = state
        mixed = Math.imul(mixed ^ (mixed >>> 15), mixed | 1)
        mixed ^= mixed + Math.imul(mixed ^ (mixed >>> 7), mixed | 61)
        return ((mixed ^ (mixed >>> 14)) >>> 0) / 4294967296
    }
}

const formulaFixtures = path.join(__dirname, '..', 'fixtures', 'read', 'formulas')
const READER_TIME_LIMIT_MS = 2000
const READER_HEAP_GROWTH_LIMIT = 64 * 1024 * 1024 / partCount
const COLLECT_AT_HEAP_GROWTH = 16 * 1024 * 1024

const typeValues = ['shared', 'array', 'dataTable', 'normal', '', 'x', 'SHARED', 'shared ']
const indexValues = ['0', '1', '2', '3', '65535', '65536', '2147483647', '2147483648', '4294967296', '-1', '1e3', '', ' 1', '0x1', '99999999999999999999', '007']
const rangeValues = ['A1', 'A1:A1', 'A1:A1048576', 'A1:XFD1048576', 'A1048577', 'XFE1', 'B2:A1', 'A:A', '1:1', '', 'A1:B2:C3', '$A$1:$B$2', 'ZZZ1', 'A0', 'A1:', ':A1', 'R1C1']
const textValues = ['A1', 'A1+B1', 'SUM(', '"', "'", '#REF!', '[', 'A1:A1048576', 'R[1]C', '\u0000', '$$$', '1E3', 'Sheet1!A1', '_xlfn.X(A1)', 'A1+'.repeat(2730), 'A1+'.repeat(3000), 'ZZ1'.repeat(4000)]
const xmlInsertions = [
    '<f t="shared" si="0"/>', '<f t="shared" si="0" ref="A1:A5">A1</f>', '<f t="shared" si="9999999999"/>', '<f t="array" ref="A1:A1048576">A1</f>', '<f t="dataTable" ref="A1:B2" dt2D="1" dtr="1" r1="A1" r2="B1"/>',
    '<f/>', '<f t="shared"/>', '<f t="shared" ref="A1:XFD1048576" si="0">A1</f>', '</f>', '<f>', '<c r="A1"><f t="shared" si="0"/></c>', '<c r="XFD1048576"><f t="shared" si="0"/></c>',
    '<row r="1048576"><c r="A1048576"><f t="shared" si="0"/></c></row>', '<row r="1">', '</row>', '<c>', '</c>', '<![CDATA[', ']]>', '<v>', '</v>', '&#0;', '&amp', '<f t="shared" ref="A1:A2" si="0">A1</f><f t="shared" si="0">B1</f>'
]
const spreadsheetInsertions = [
    '<Cell ss:Formula="=R[-9999999]C+RC[20000]+R[', '<Cell ss:Formula="=SUM(R[1]C:R[2]C)" ss:ArrayRange="R[0]C:R[2]C">', ' ss:ArrayRange="R[-1]C"', ' ss:Formula="="',
    ' ss:Formula="=R[-1]C[-1]&quot;R1C1&apos;!RC:"', ' ss:Formula="=R[R[R[C[C[[[[$$$$"', '<Cell ss:Index="16384" ss:Formula="=RC[1]"/>', '<Cell ss:MergeAcross="99999" ss:Formula="=RC"/>',
    '<Row ss:Index="1048576"><Cell ss:Formula="=R[1]C"/></Row>', ' ss:ArrayRange="R1C1:R1048576C16384"', ' ss:ArrayRange="RC:RC[1]"', '<Data ss:Type="Number">', '<Cell ss:Formula="=', '"'
]
const spreadsheetFormulaValues = ['=RC', '=R[-1]C', '=R[1048576]C', '=RC[16384]', '=R1C1:R1048576C16384', '=SUM(R[-1]C:R[1]C)', '=', '', 'R[', '=R[-', '=' + 'RC[1]+'.repeat(5000), '=' + 'R1C1+'.repeat(6000), '="R1C1"', "='A'!RC"]
const spreadsheetRangeValues = ['RC', 'RC:R[1]C', 'R[0]C:R[2]C', 'R[-1]C', 'R1C1:R1048576C16384', 'R1C1:R2C2', 'R', '', 'RC:RC:RC', 'R[1]C[1]:R[1]C[1]']

function pick<T>(random: () => number, items: readonly T[]): T {
    return items[Math.floor(random() * items.length)]
}

interface Found {
    index: number
    match: RegExpExecArray
}

function findAny(random: () => number, text: string, pattern: RegExp): Found | null {
    const matches: RegExpExecArray[] = []
    const copy = new RegExp(pattern.source, pattern.flags + 'g')
    let match = copy.exec(text)
    while (match !== null) {
        matches.push(match)
        if (match[0].length === 0) copy.lastIndex++
        match = copy.exec(text)
    }
    if (matches.length === 0) return null
    const chosen = matches[Math.floor(random() * matches.length)]
    return { index: chosen.index, match: chosen }
}

function replaceFound(text: string, found: Found, replacement: string): string {
    return text.substring(0, found.index) + replacement + text.substring(found.index + found.match[0].length)
}

function flipCharacters(random: () => number, text: string): string {
    const characters = text.split('')
    const count = 1 + Math.floor(random() * 6)
    for (let flip = 0; flip < count; flip++) characters[Math.floor(random() * characters.length)] = String.fromCharCode(Math.floor(random() * 256))
    return characters.join('')
}

function insertAt(random: () => number, text: string, insertion: string): string {
    const at = Math.floor(random() * text.length)
    return text.substring(0, at) + insertion + text.substring(at)
}

function mutateXlsxSheet(random: () => number, sheet: string): string {
    const roll = Math.floor(random() * 14)
    if (roll === 0) {
        const found = findAny(random, sheet, /(<f[^>]*?) t="[^"]*"/)
        if (found) return replaceFound(sheet, found, `${found.match[1]} t="${pick(random, typeValues)}"`)
    } else if (roll === 1) {
        const found = findAny(random, sheet, /(<f[^>]*?) si="[^"]*"/)
        if (found) return replaceFound(sheet, found, `${found.match[1]} si="${pick(random, indexValues)}"`)
    } else if (roll === 2) {
        const found = findAny(random, sheet, /(<f[^>]*?) ref="[^"]*"/)
        if (found) return replaceFound(sheet, found, `${found.match[1]} ref="${pick(random, rangeValues)}"`)
    } else if (roll === 3) {
        const found = findAny(random, sheet, /(<f[^>]*>)[^<]*(<\/f>)/)
        if (found) return replaceFound(sheet, found, `${found.match[1]}${pick(random, textValues)}${found.match[2]}`)
    } else if (roll === 4) {
        const found = findAny(random, sheet, /<c [^>]*>(<f[^>]*\/>|<f[^>]*>[^<]*<\/f>)(<v>[^<]*<\/v>)?<\/c>/)
        if (found) return replaceFound(sheet, found, '')
    } else if (roll === 5) {
        const found = findAny(random, sheet, /<row [^>]*>.*?<\/row>/)
        if (found) return sheet.substring(0, found.index) + found.match[0] + found.match[0] + sheet.substring(found.index)
    } else if (roll === 6) {
        const rows = sheet.match(/<row [^>]*>.*?<\/row>/g)
        if (rows && rows.length > 1) {
            const first = rows[Math.floor(random() * rows.length)]
            const second = rows[Math.floor(random() * rows.length)]
            return sheet.replace(first, '\u0001').replace(second, first).replace('\u0001', second)
        }
    } else if (roll === 7) {
        const found = findAny(random, sheet, /<\/row>/)
        if (found) {
            const count = 1 + Math.floor(random() * 3000)
            const kind = Math.floor(random() * 3)
            let cells = ''
            for (let index = 0; index < count; index++) {
                if (kind === 0) cells += `<c r="A${index + 1}"><f t="shared" si="${index}" ref="A${index + 1}:A${index + 5}">B1</f></c>`
                else if (kind === 1) cells += `<c><f t="shared" si="${index % 7}"/></c>`
                else cells += `<c r="B${index + 1}"><f t="array" ref="B${index + 1}:C${index + 2}">A1</f></c>`
            }
            return sheet.substring(0, found.index) + cells + sheet.substring(found.index)
        }
    } else if (roll === 8) {
        return insertAt(random, sheet, pick(random, xmlInsertions))
    } else if (roll === 9) {
        return sheet.substring(0, Math.floor(random() * sheet.length))
    } else if (roll === 10) {
        return flipCharacters(random, sheet)
    } else if (roll === 11) {
        const found = findAny(random, sheet, /<f[ >][^>]*>/)
        if (found) return sheet.substring(0, found.index) + found.match[0] + found.match[0] + sheet.substring(found.index)
    } else if (roll === 12) {
        const found = findAny(random, sheet, /<c r="[A-Z]+\d+"/)
        if (found) return replaceFound(sheet, found, `<c r="${pick(random, ['A1', 'XFD1', 'XFE1', 'A1048577', 'A0', 'B', '1', ''])}"`)
    } else {
        const found = findAny(random, sheet, /<f[^>]*>/)
        if (found) return replaceFound(sheet, found, `<f t="${pick(random, typeValues)}" si="${pick(random, indexValues)}" ref="${pick(random, rangeValues)}">`)
    }
    return sheet
}

function mutateSpreadsheet(random: () => number, text: string): string {
    const roll = Math.floor(random() * 8)
    if (roll === 0) {
        const found = findAny(random, text, /ss:Formula="[^"]*"/)
        if (found) return replaceFound(text, found, `ss:Formula="${pick(random, spreadsheetFormulaValues)}"`)
    } else if (roll === 1) {
        const found = findAny(random, text, /ss:ArrayRange="[^"]*"/)
        if (found) return replaceFound(text, found, `ss:ArrayRange="${pick(random, spreadsheetRangeValues)}"`)
    } else if (roll === 2) {
        const found = findAny(random, text, /<Row[ >].*?<\/Row>/s)
        if (found) return text.substring(0, found.index) + found.match[0] + found.match[0] + text.substring(found.index)
    } else if (roll === 3) {
        return insertAt(random, text, pick(random, spreadsheetInsertions))
    } else if (roll === 4) {
        return text.substring(0, Math.floor(random() * text.length))
    } else if (roll === 5) {
        return flipCharacters(random, text)
    } else if (roll === 6) {
        const found = findAny(random, text, /<\/Row>/)
        if (found) {
            const count = 1 + Math.floor(random() * 2000)
            let cells = ''
            for (let index = 0; index < count; index++) cells += `<Cell ss:Formula="=R[${index % 5 - 2}]C[${index % 3 - 1}]"${index % 4 === 0 ? ' ss:ArrayRange="RC:R[1]C"' : ''}/>`
            return text.substring(0, found.index) + cells + text.substring(found.index)
        }
    } else {
        const found = findAny(random, text, /<Cell[^>]*>/)
        if (found) return replaceFound(text, found, `<Cell ss:Index="${pick(random, ['1', '16384', '16385', '0', '-1', 'x'])}" ss:Formula="${pick(random, spreadsheetFormulaValues)}">`)
    }
    return text
}

async function exerciseReader(bytes: Buffer, label: string, outcomes: Map<string, number>): Promise<Elapsed> {
    const clock = startClock()
    const accept = (error: unknown): void => {
        assert.ok(error instanceof XlsxReadError, `${label}: expected XlsxReadError, got ${(error as Error)?.stack ?? error}`)
        outcomes.set(error.code, (outcomes.get(error.code) ?? 0) + 1)
    }
    try {
        const workbook = await openWorkbook(bytes)
        try {
            for (let sheet = 0; sheet < workbook.sheets.length && sheet < 16; sheet++) {
                try {
                    for await (const _row of workbook.rows(sheet, { formulas: true })) outcomes.set('row', (outcomes.get('row') ?? 0) + 1)
                } catch (error) {
                    accept(error)
                }
                try {
                    for await (const _object of workbook.objects(sheet, { formulas: true })) {}
                } catch (error) {
                    accept(error)
                }
                try {
                    for await (const _row of workbook.rows(sheet)) {}
                } catch (error) {
                    accept(error)
                }
            }
        } finally {
            await workbook.close()
        }
    } catch (error) {
        accept(error)
    }
    return clock()
}

// Each part makes all mutants, because one random stream makes them, and reads only its own.
export function formulaFuzzPart(part: number): void {
    test(`formula fuzz: mutated .xlsx formula elements and SpreadsheetML formulas end in XlsxReadError or a clean read (part ${part} of ${partCount} of ${iterations} mutants)`, { timeout: 7200000 }, async () => {
        const parts = unzipSync(fs.readFileSync(path.join(formulaFixtures, 'formulas.xlsx')))
        const sheetNames: string[] = []
        for (const name of Object.keys(parts)) if (/^xl\/worksheets\/sheet\d+\.xml$/.test(name)) sheetNames.push(name)
        assert.ok(sheetNames.length >= 8)
        const sheetTexts: string[] = []
        for (const name of sheetNames) sheetTexts.push(strFromU8(parts[name]))
        const spreadsheet = fs.readFileSync(path.join(formulaFixtures, 'formulas.xml'), 'utf8')
        const outcomes = new Map<string, number>()

        const rebuild = (changed: Record<string, Uint8Array>): Buffer => Buffer.from(zipSync({ ...parts, ...changed }, { level: 0 }))
        await exerciseReader(rebuild({}), 'seed formulas.xlsx', outcomes)
        await exerciseReader(Buffer.from(spreadsheet), 'seed formulas.xml', outcomes)
        assert.equal(outcomes.get('row') !== undefined, true)
        outcomes.clear()

        collectGarbage()
        const baseline = process.memoryUsage().heapUsed
        const random = createRandom(Number(process.env.FORMULA_FUZZ_SEED ?? 0xf0e4a1a5))
        let peak = 0
        let kept = 0
        let slowest = 0
        let reads = 0
        for (let iteration = 0; iteration < iterations; iteration++) {
            const own = iteration % partCount === part - 1
            let bytes: Buffer
            let label: string
            const steps = 1 + Math.floor(random() * 3)
            if (random() < 0.8) {
                const target = Math.floor(random() * sheetNames.length)
                let sheet = sheetTexts[target]
                for (let step = 0; step < steps; step++) sheet = mutateXlsxSheet(random, sheet)
                if (!own) continue
                bytes = rebuild({ [sheetNames[target]]: strToU8(sheet) })
                label = `mutant ${iteration} (${sheetNames[target]})`
            } else {
                let text = spreadsheet
                for (let step = 0; step < steps; step++) text = mutateSpreadsheet(random, text)
                if (!own) continue
                bytes = Buffer.from(text)
                label = `mutant ${iteration} (formulas.xml)`
            }
            const elapsed = await exerciseReader(bytes, label, outcomes)
            reads++
            if (process.env.FORMULA_FUZZ_PROGRESS && reads % 1000 === 0) console.error(`formula fuzz part ${part}: ${iteration} of ${iterations}`)
            slowest = Math.max(slowest, elapsed.milliseconds)
            if (elapsed.milliseconds >= READER_TIME_LIMIT_MS && process.env.FORMULA_FUZZ_DUMP) {
                fs.mkdirSync(process.env.FORMULA_FUZZ_DUMP, { recursive: true })
                fs.writeFileSync(path.join(process.env.FORMULA_FUZZ_DUMP, `mutant-${iteration}.bin`), bytes)
            }
            assertWithin(elapsed, READER_TIME_LIMIT_MS, `${label}: the read`)
            let collected = reads % 200 === 0
            if (collected) collectGarbage()
            let growth = process.memoryUsage().heapUsed - baseline
            if (growth >= COLLECT_AT_HEAP_GROWTH) {
                collectGarbage()
                collected = true
                growth = process.memoryUsage().heapUsed - baseline
            }
            peak = Math.max(peak, growth)
            if (collected) kept = Math.max(kept, growth)
            assert.ok(growth < READER_HEAP_GROWTH_LIMIT, `${label}: heap grew by ${Math.round(growth / 1048576)} MB`)
        }
        if (process.env.FORMULA_FUZZ_REPORT) console.log(`formula fuzz part ${part}: ${reads} of ${iterations} mutants, slowest ${slowest} ms, peak heap growth ${(peak / 1048576).toFixed(1)} MB, after a collection ${(kept / 1048576).toFixed(1)} MB; outcomes ${JSON.stringify(Object.fromEntries(outcomes))}`)
    })
}
