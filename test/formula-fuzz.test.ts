import { test } from 'node:test'
import * as assert from 'node:assert/strict'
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
