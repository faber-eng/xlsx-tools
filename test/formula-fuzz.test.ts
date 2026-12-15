import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import * as v8 from 'v8'
import * as vm from 'vm'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openWorkbook, XlsxReadError } from '../index'
import { compileFormula, r1c1RangeToA1, r1c1ToA1, shiftFormula } from '../src/formula-references'

const iterations = Number(process.env.FORMULA_FUZZ_ITERATIONS ?? 20000)

function createRandom(seed: number): () => number {
    let state = seed >>> 0
    return () => {
        state = (state + 0x6D2B79F5) >>> 0
        let mixed = state
        mixed = Math.imul(mixed ^ (mixed >>> 15), mixed | 1)
        mixed ^= mixed + Math.imul(mixed ^ (mixed >>> 7), mixed | 61)
        return ((mixed ^ (mixed >>> 14)) >>> 0) / 4294967296
    }
}

const pieces = [
    'A1', '$B$2', 'C$3', '$D4', 'XFD1', 'XFE1', 'A1048576', 'A1048577', 'ZZ99', 'A:B', '$C:$D', '1:3', '$4:$5', 'A1:B2', 'B2:A1', 'Sheet1!', "'My ''Sheet'''!",
    "'A1'!", '[1]', '[', ']', 'Table1[[#This Row],[Col]]', 'Table1[A1]', 'SUM(', 'LOG10(', ')', ',', ';', '+', '*', ' ', '"s"', '"a""b A1"', '"', "'", '#REF!', '#N/A',
    '#DIV/0!', '#', '1E3', '1.5', '1E+5', 'E3', '.', '$', '!', ':', '{', '}', '@', '_xlfn.', 'TRUE', 'Größe', 'é', 'R[1]C', 'RC[2]', 'R2C3', 'R', 'C', 'R2', 'C3', 'R[-', '9999999'
]

const codeUnitPieces = ['\u0000', '\ud800', '\udfff', '￿', '\u0080', 'é', '☃', '\n']

function formulaText(random: () => number, maxPieces: number): string {
    const count = 1 + Math.floor(random() * maxPieces)
    let text = ''
    for (let index = 0; index < count; index++) text += pieces[Math.floor(random() * pieces.length)]
    return text
}

function codeUnitText(random: () => number, maxLength: number): string {
    const length = Math.floor(random() * maxLength)
    let text = ''
    for (let index = 0; index < length; index++) {
        const roll = random()
        if (roll < 0.5) text += String.fromCharCode(Math.floor(random() * 65536))
        else if (roll < 0.75) text += codeUnitPieces[Math.floor(random() * codeUnitPieces.length)]
        else text += String.fromCharCode(32 + Math.floor(random() * 95))
    }
    return text
}

function randomInputs(seed: number): string[] {
    const random = createRandom(seed)
    const inputs: string[] = []
    for (let index = 0; index < iterations; index++) {
        const long = index % 200 === 0
        if (index % 2 === 0) inputs.push(formulaText(random, long ? 3000 : 40))
        else inputs.push(codeUnitText(random, long ? 10000 : 120))
    }
    return inputs
}

function countOf(text: string, part: string): number {
    let count = 0
    let at = text.indexOf(part)
    while (at !== -1) {
        count++
        at = text.indexOf(part, at + part.length)
    }
    return count
}

test('fuzz: the references are ordered, inside the text, and the segments join to the input', () => {
    for (const text of randomInputs(1)) {
        const compiled = compileFormula(text)
        const references = compiled.references
        assert.equal(references.length % 6, 0)
        let joined = ''
        let last = 0
        for (let at = 0; at < references.length; at += 6) {
            const start = references[at + 1]
            const end = references[at + 2]
            assert.ok(start >= last && end > start && end <= text.length, text)
            joined += text.substring(last, start) + text.substring(start, end)
            last = end
            const flags = references[at + 5]
            if ((flags & 4) !== 0) {
                assert.ok((references[at + 11] & 8) !== 0, text)
                assert.equal(text.charCodeAt(end), 58)
                assert.equal(references[at + 7], end + 1)
            }
        }
        assert.equal(joined + text.substring(last), text)
    }
})

test('fuzz: a shift by zero returns the input', () => {
    for (const text of randomInputs(2)) assert.equal(shiftFormula(compileFormula(text), 0, 0), text)
})

test('fuzz: a shift and its inverse return the input when no reference left the sheet', () => {
    const random = createRandom(3)
    const upper = pieces.filter(piece => piece === piece.toUpperCase() || /[a-z]/.test(piece) === false)
    let checked = 0
    for (let index = 0; index < iterations; index++) {
        let text = ''
        const count = 1 + Math.floor(random() * 30)
        for (let part = 0; part < count; part++) text += upper[Math.floor(random() * upper.length)]
        const rowOffset = Math.floor(random() * 41) - 20
        const columnOffset = Math.floor(random() * 41) - 20
        const shifted = shiftFormula(compileFormula(text), rowOffset, columnOffset)
        if (countOf(shifted, '#REF!') !== countOf(text, '#REF!')) continue
        checked++
        assert.equal(shiftFormula(compileFormula(shifted), -rowOffset, -columnOffset), text)
    }
    assert.ok(checked > iterations / 10)
})

test('fuzz: nothing throws, for the shifts and for R1C1', () => {
    for (const text of randomInputs(4)) {
        const compiled = compileFormula(text)
        shiftFormula(compiled, 1, 1)
        shiftFormula(compiled, -1, -1)
        shiftFormula(compiled, 2000000, -20000)
        r1c1ToA1(text, 5, 2)
        r1c1ToA1(text, 1, 1)
        r1c1ToA1(text, 1048576, 16384)
        r1c1RangeToA1(text, 5, 2)
    }
})

test('fuzz: R1C1 output is at most 8 times longer, and text without references stays', () => {
    for (const text of randomInputs(5)) {
        const converted = r1c1ToA1(text, 1048576, 16384)
        assert.ok(converted.length <= text.length * 8 + 16, text)
        if (!/[RrCc]/.test(text)) assert.equal(converted, text)
    }
})

function letters(column: number): string {
    let name = ''
    for (let rest = column; rest > 0; rest = Math.floor((rest - 1) / 26)) name = String.fromCharCode(65 + (rest - 1) % 26) + name
    return name
}

test('fuzz: R1C1 and A1 agree for generated references', () => {
    const random = createRandom(6)
    for (let index = 0; index < iterations; index++) {
        const row = 1 + Math.floor(random() * 1048576)
        const column = 1 + Math.floor(random() * 16384)
        const targetRow = Math.max(1, Math.min(1048576, row + Math.floor(random() * 2001) - 1000))
        const targetColumn = Math.max(1, Math.min(16384, column + Math.floor(random() * 201) - 100))
        const relative = `R[${targetRow - row}]C[${targetColumn - column}]`
        const absolute = `R${targetRow}C${targetColumn}`
        assert.equal(r1c1ToA1(relative, row, column), `${letters(targetColumn)}${targetRow}`)
        assert.equal(r1c1ToA1(absolute, row, column), `$${letters(targetColumn)}$${targetRow}`)
        const delta = Math.floor(random() * 21) - 10
        const deltaColumn = Math.floor(random() * 21) - 10
        const expected = row + delta >= 1 && row + delta <= 1048576 && column + deltaColumn >= 1 && column + deltaColumn <= 16384
            ? `${letters(column + deltaColumn)}${row + delta}`
            : '#REF!'
        assert.equal(r1c1ToA1(`R[${delta}]C[${deltaColumn}]`, row, column), expected)
        const a1 = `${letters(column)}${row}`
        const moved = shiftFormula(compileFormula(a1), delta, deltaColumn)
        assert.equal(moved, expected)
    }
})

function timeOf(action: () => void): number {
    let best = Infinity
    for (let run = 0; run < 3; run++) {
        const started = process.hrtime.bigint()
        action()
        best = Math.min(best, Number(process.hrtime.bigint() - started) / 1e6)
    }
    return best
}

const pathological: [string, (size: number) => string][] = [
    ['open parentheses', size => '('.repeat(size)],
    ['double quotes', size => '"'.repeat(size)],
    ['apostrophes', size => "'".repeat(size)],
    ['open brackets', size => '['.repeat(size)],
    ['close brackets', size => ']'.repeat(size)],
    ['range chain', size => 'A1:'.repeat(Math.ceil(size / 3))],
    ['column range chain', size => 'A:'.repeat(Math.ceil(size / 2))],
    ['row range chain', size => '1:'.repeat(Math.ceil(size / 2))],
    ['dollars', size => '$'.repeat(size)],
    ['R1C1 open brackets', size => 'R['.repeat(Math.ceil(size / 2))],
    ['R1C1 long number', size => 'R[-' + '9'.repeat(size)],
    ['R1C1 long absolute', size => 'R' + '9'.repeat(size)],
    ['exponents', size => '1E'.repeat(Math.ceil(size / 2))],
    ['long digits', size => 'A' + '1'.repeat(size)],
    ['long letters', size => 'A'.repeat(size)],
    ['bang and hash', size => '#!'.repeat(Math.ceil(size / 2))],
    ['apostrophes in brackets', size => '[\''.repeat(Math.ceil(size / 2))],
    ['many references', size => 'A1+'.repeat(Math.ceil(size / 3))],
    ['many R1C1 references', size => 'RC[1]+'.repeat(Math.ceil(size / 6))]
]

test('time: 1,000,000 characters of hostile text finish fast and grow linearly', () => {
    for (const [name, make] of pathological) {
        const small = make(100000)
        const large = make(1000000)
        const work = (text: string) => () => {
            shiftFormula(compileFormula(text), 1, 1)
            r1c1ToA1(text, 5, 2)
        }
        const smallTime = timeOf(work(small))
        const largeTime = timeOf(work(large))
        assert.ok(largeTime < 1000, `${name} took ${largeTime} ms`)
        assert.ok(largeTime / Math.max(smallTime, 5) < 20, `${name}: ${smallTime} ms for 100,000 and ${largeTime} ms for 1,000,000`)
    }
})

const formulaFixtures = path.join(__dirname, 'fixtures', 'read', 'formulas')
const READER_TIME_LIMIT_MS = 2000
const READER_HEAP_GROWTH_LIMIT = 64 * 1024 * 1024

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

function collectReaderGarbage(): void {
    v8.setFlagsFromString('--expose-gc')
    vm.runInNewContext('gc')()
}

async function exerciseReader(bytes: Buffer, label: string, outcomes: Map<string, number>): Promise<number> {
    const started = Date.now()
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
    return Date.now() - started
}

test(`formula fuzz: mutated .xlsx formula elements and SpreadsheetML formulas end in XlsxReadError or a clean read (${iterations} mutants)`, { timeout: 7200000 }, async () => {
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

    collectReaderGarbage()
    const baseline = process.memoryUsage().heapUsed
    const random = createRandom(Number(process.env.FORMULA_FUZZ_SEED ?? 0xf0e4a1a5))
    let peak = 0
    let slowest = 0
    for (let iteration = 0; iteration < iterations; iteration++) {
        let bytes: Buffer
        let label: string
        const steps = 1 + Math.floor(random() * 3)
        if (random() < 0.8) {
            const target = Math.floor(random() * sheetNames.length)
            let sheet = sheetTexts[target]
            for (let step = 0; step < steps; step++) sheet = mutateXlsxSheet(random, sheet)
            bytes = rebuild({ [sheetNames[target]]: strToU8(sheet) })
            label = `mutant ${iteration} (${sheetNames[target]})`
        } else {
            let text = spreadsheet
            for (let step = 0; step < steps; step++) text = mutateSpreadsheet(random, text)
            bytes = Buffer.from(text)
            label = `mutant ${iteration} (formulas.xml)`
        }
        const elapsed = await exerciseReader(bytes, label, outcomes)
        if (process.env.FORMULA_FUZZ_PROGRESS && iteration % 5000 === 0) console.error(`formula fuzz: ${iteration} of ${iterations}`)
        slowest = Math.max(slowest, elapsed)
        if (elapsed >= READER_TIME_LIMIT_MS && process.env.FORMULA_FUZZ_DUMP) {
            fs.mkdirSync(process.env.FORMULA_FUZZ_DUMP, { recursive: true })
            fs.writeFileSync(path.join(process.env.FORMULA_FUZZ_DUMP, `mutant-${iteration}.bin`), bytes)
        }
        assert.ok(elapsed < READER_TIME_LIMIT_MS, `${label}: the read took ${elapsed} ms`)
        if (iteration % 200 === 199) collectReaderGarbage()
        let growth = process.memoryUsage().heapUsed - baseline
        if (growth >= READER_HEAP_GROWTH_LIMIT / 4) {
            collectReaderGarbage()
            growth = process.memoryUsage().heapUsed - baseline
        }
        peak = Math.max(peak, growth)
        assert.ok(growth < READER_HEAP_GROWTH_LIMIT, `${label}: heap grew by ${Math.round(growth / 1048576)} MB`)
    }
    if (process.env.FORMULA_FUZZ_REPORT) console.log(`formula fuzz: ${iterations} mutants, slowest ${slowest} ms, peak heap growth ${(peak / 1048576).toFixed(1)} MB; outcomes ${JSON.stringify(Object.fromEntries(outcomes))}`)
})
