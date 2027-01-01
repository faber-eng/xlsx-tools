import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { compileFormula, insertRows, MAX_FORMULA_CHARS, InsertPoint, RowInsertPlan, shiftFormula } from '../src/formula-references'
import { assertWithin, startClock } from './support/cpu-time'

const MAX_ROW = 1048576
const TARGET = 'Sheet1'

function insert(text: string, points: InsertPoint[], ownerIsTarget = true, inside = -1, target = TARGET): string {
    return insertRows(compileFormula(text, true), new RowInsertPlan(points, target), ownerIsTarget, inside)
}

const area = [{ row: 5, extra: 99 }]

test('the examples of the design (M = 5, D = 99)', () => {
    assert.equal(insert('SUM(D5:D5)', area), 'SUM(D5:D104)')
    assert.equal(insert('$D$6', area), '$D$105')
    assert.equal(insert('D4:D5', area), 'D4:D104')
    assert.equal(insert('D1:D3', area), 'D1:D3')
    assert.equal(insert('D:D', area), 'D:D')
    assert.equal(insert('SUM(Sales[Amount])', area), 'SUM(Sales[Amount])')
    assert.equal(insert('B5*C5', area, true, 0), 'B5*C5')
    assert.equal(insert('D5/$D$6', area, true, 0), 'D5/$D$105')
})

test('the inside rule keeps the end of a range at the template row, and shiftFormula makes a running total', () => {
    const inside = insert('SUM($D$5:D5)', area, true, 0)
    assert.equal(inside, 'SUM($D$5:D5)')
    assert.equal(shiftFormula(compileFormula(inside), 7, 0), 'SUM($D$5:D12)')
    assert.equal(insert('SUM(D5:D5)', area, true, 0), 'SUM(D5:D5)')
    assert.equal(insert('SUM(D5:D9)', area, true, 0), 'SUM(D5:D108)')
})

test('cells and range ends follow the rule', () => {
    assert.equal(insert('A5', area), 'A5')
    assert.equal(insert('A6', area), 'A105')
    assert.equal(insert('A4:A5', area), 'A4:A104')
    assert.equal(insert('A6:A7', area), 'A105:A106')
    assert.equal(insert('A5:A9', area), 'A5:A108')
    assert.equal(insert('A6:A1048576', [{ row: 5, extra: 1 }]), 'A7:A1048576')
    assert.equal(insert('A1:A1048576', area), 'A1:A1048576')
    assert.equal(insert('$A$6:$B$7', area), '$A$105:$B$106')
    assert.equal(insert('A9:A5', area), 'A108:A5')
    assert.equal(insert('SUM(A1)+A6', area), 'SUM(A1)+A105')
})

test('whole rows use the range rule and whole columns do not change', () => {
    assert.equal(insert('5:9', area), '5:108')
    assert.equal(insert('$6:$9', area), '$105:$108')
    assert.equal(insert('1:4', area), '1:4')
    assert.equal(insert('A:C', area), 'A:C')
    assert.equal(insert('$A:$C', area), '$A:$C')
})

test('a row past the last row becomes #REF!', () => {
    assert.equal(insert('A1048576', [{ row: 5, extra: 1 }]), '#REF!')
    assert.equal(insert('A1048575', [{ row: 5, extra: 1 }]), 'A1048576')
    assert.equal(insert('SUM(A6:A1048575)', [{ row: 5, extra: 2 }]), 'SUM(#REF!)')
    assert.equal(insert('Sheet1!A1048576+1', [{ row: 5, extra: 1 }], false), 'Sheet1!#REF!+1')
})

test('a reference counts only when it has no sheet name in the target sheet or names the target sheet', () => {
    assert.equal(insert('A6', area, false), 'A6')
    assert.equal(insert('Sheet1!A6', area, false), 'Sheet1!A105')
    assert.equal(insert('sheet1!A6', area, false), 'sheet1!A105')
    assert.equal(insert("'Sheet1'!A6", area, false), "'Sheet1'!A105")
    assert.equal(insert('Other!A6', area, true), 'Other!A6')
    assert.equal(insert("'My Sheet'!A6+A6", area, true), "'My Sheet'!A6+A105")
    assert.equal(insert("'My Sheet'!A6", area, true, -1, 'My Sheet'), "'My Sheet'!A105")
    assert.equal(insert("'It''s'!A6", area, false, -1, "It's"), "'It''s'!A105")
    assert.equal(insert('Sheet1!A6:B7', area, false), 'Sheet1!A105:B106')
    assert.equal(insert('Sheet1!A6:Sheet1!B7', area, false), 'Sheet1!A105:Sheet1!B106')
})

test('the long range form with the same sheet name on both ends follows the range rule', () => {
    assert.equal(insert('Sheet1!A1:Sheet1!A5', area, false), 'Sheet1!A1:Sheet1!A104')
    assert.equal(insert("'Sheet1'!A1:'Sheet1'!A5", area, false), "'Sheet1'!A1:'Sheet1'!A104")
    assert.equal(insert('Sheet1!A9:Sheet1!A5', area, false), 'Sheet1!A108:Sheet1!A5')
    assert.equal(insert('Sheet1!A1:Other!A5', area, false), 'Sheet1!A1:Other!A5')
    assert.equal(insert('Sheet1!A1:sheet1!A5', area, false), 'Sheet1!A1:sheet1!A104')
    assert.equal(insert("'Sheet1'!A1:Sheet1!A5", area, false), "'Sheet1'!A1:Sheet1!A104")
    assert.equal(insert("Sheet1!A1:'sheet1'!A5", area, false), "Sheet1!A1:'sheet1'!A104")
    assert.equal(insert("'it''s'!A1:'IT''S'!A5", area, false, -1, "it's"), "'it''s'!A1:'IT''S'!A104")
    assert.equal(insert("'it''s'!A1:'it''x'!A5", area, false, -1, "it's"), "'it''s'!A1:'it''x'!A5")
    assert.equal(insert("'it''s'!A1:'its'!A5", area, false, -1, "it's"), "'it''s'!A1:'its'!A5")
    assert.equal(insert('Other!A1:Other!A5', area, true), 'Other!A1:Other!A5')
    assert.equal(insert('Sheet1!A6:Sheet1!A1048576', [{ row: 5, extra: 2000000 }], false), 'Sheet1!#REF!')
    assert.equal(insert('SUM(Sheet1!A1:Sheet1!A5,Sheet1!B5)', area, false), 'SUM(Sheet1!A1:Sheet1!A104,Sheet1!B5)')
})

test('external references do not change', () => {
    assert.equal(insert('[1]Sheet1!A6', area, true), '[1]Sheet1!A6')
    assert.equal(insert("'[1]Sheet1'!A6", area, true), "'[1]Sheet1'!A6")
    assert.equal(insert('[1]Sheet1!A6+A6', area, true), '[1]Sheet1!A6+A105')
    const plan = new RowInsertPlan(area, TARGET)
    assert.equal(insertRows(compileFormula('[1]Sheet1:Sheet3!A6', true), plan, true), '[1]Sheet1:Sheet3!A6')
    assert.equal(insertRows(compileFormula("'C:\\path\\[b.xlsx]Sheet1'!A6", true), plan, true), "'C:\\path\\[b.xlsx]Sheet1'!A6")
    assert.equal(insertRows(compileFormula("'[1]Sheet1:Sheet3'!A6", true), plan, true), "'[1]Sheet1:Sheet3'!A6")
    assert.equal(plan.threeDHit, false)
})

test('the search for a colon in a quoted name stops at the exclamation mark', () => {
    const long = "'a'!A6+".repeat(30000)
    const clock = startClock()
    insertRows(compileFormula(long, true), new RowInsertPlan(area, TARGET), true)
    assertWithin(clock(), 2000)
})

test('a 3-D reference is reported and not changed', () => {
    const plan = new RowInsertPlan(area, TARGET)
    assert.equal(insertRows(compileFormula('SUM(Sheet2:Sheet4!A6)', true), plan, true), 'SUM(Sheet2:Sheet4!A6)')
    assert.equal(plan.threeDHit, false)
    assert.equal(insertRows(compileFormula('SUM(Sheet1:Sheet3!A6)', true), plan, true), 'SUM(Sheet1:Sheet3!A6)')
    assert.equal(plan.threeDHit, true)
    const quoted = new RowInsertPlan(area, TARGET)
    assert.equal(insertRows(compileFormula("SUM('Sheet0:Sheet1'!A6)", true), quoted, false), "SUM('Sheet0:Sheet1'!A6)")
    assert.equal(quoted.threeDHit, true)
    const order = new RowInsertPlan(area, TARGET)
    order.threeDIncludesTarget = (first, last) => first === 'Sheet0' && last === 'Sheet9'
    insertRows(compileFormula('SUM(Sheet0:Sheet9!A6)', true), order, true)
    assert.equal(order.threeDHit, true)
})

test('text, names, errors and structured references are not references', () => {
    assert.equal(insert('"A6"&A6&Sales[[#This Row],[A6]]&#REF!&Total_6', area), '"A6"&A105&Sales[[#This Row],[A6]]&#REF!&Total_6')
    assert.equal(insert("'A6'!B1+LOG10(A6)", area, false), "'A6'!B1+LOG10(A6)")
    assert.equal(insert('SUM(A6)', []), 'SUM(A6)')
    assert.equal(insert('SUM(A6)', [{ row: 5, extra: 0 }]), 'SUM(A6)')
})

test('several insert points compose', () => {
    const points = [{ row: 3, extra: 10 }, { row: 8, extra: 100 }, { row: 20, extra: 1000 }]
    assert.equal(insert('A3+A4+A8+A9+A20+A21', points), 'A3+A14+A18+A119+A130+A1131')
    assert.equal(insert('A1:A3', points), 'A1:A13')
    assert.equal(insert('A4:A8', points), 'A14:A118')
    assert.equal(insert('A1:A25', points), 'A1:A1135')
    assert.equal(insert('SUM(A8:A8)', points, true, 1), 'SUM(A18:A18)')
    assert.equal(insert('SUM(A8:A8)', points, true, 0), 'SUM(A18:A118)')
    assert.throws(() => new RowInsertPlan([{ row: 5, extra: 1 }, { row: 5, extra: 1 }], TARGET), /ascending/)
    assert.throws(() => new RowInsertPlan([{ row: 5, extra: -1 }], TARGET), /extra/)
})

test('insertRows needs prefixes and the reader compile has none', () => {
    assert.equal(compileFormula('Sheet1!A1').prefixes, undefined)
    assert.throws(() => insertRows(compileFormula('A1'), new RowInsertPlan(area, TARGET), true), /compileFormula\(text, true\)/)
})

type PrefixKind = 'none' | 'same' | 'sameLower' | 'sameQuoted' | 'other' | 'otherQuoted' | 'apostrophe' | 'external' | 'externalQuoted' | 'threeD' | 'threeDQuoted' | 'threeDLast' | 'threeDOther' | 'path' | 'externalThreeD' | 'dottedI' | 'finalSigma' | 'astral'
const PREFIX_TEXT: Record<PrefixKind, string> = {
    none: '', same: 'Sheet1!', sameLower: 'sheet1!', sameQuoted: "'Sheet1'!", other: 'Data!', otherQuoted: "'My Sheet'!", apostrophe: "'It''s'!",
    external: '[1]Ext!', externalQuoted: "'[2]Sheet1'!", threeD: 'Sheet1:Sheet3!', threeDQuoted: "'Sheet0:Sheet1'!", threeDLast: 'Sheet0:Sheet1!', threeDOther: 'Sheet2:Sheet4!',
    path: "'C:\\path\\[b.xlsx]S'!", externalThreeD: '[1]Sheet1:Sheet3!',
    dottedI: '\u0130!', finalSigma: '\u038c\u03a3\u039f\u03a3!', astral: '\ud801\udc00!'
}
const PREFIX_KINDS = Object.keys(PREFIX_TEXT) as PrefixKind[]

interface Reference {
    prefix: PrefixKind
    shape: 'cell' | 'range' | 'long' | 'column' | 'rows'
    column1: number
    column2: number
    row1: number
    row2: number
    absolute: number
}

type Segment = string | Reference

function random(seed: number): () => number {
    let state = seed >>> 0
    return () => {
        state = (state + 0x6d2b79f5) >>> 0
        let value = state
        value = Math.imul(value ^ (value >>> 15), value | 1)
        value ^= value + Math.imul(value ^ (value >>> 7), value | 61)
        return ((value ^ (value >>> 14)) >>> 0) / 4294967296
    }
}

function letters(column: number): string {
    let name = ''
    for (let rest = column; rest > 0; rest = Math.floor((rest - 1) / 26)) name = String.fromCharCode(65 + (rest - 1) % 26) + name
    return name
}

function cell(column: number, row: number, columnAbsolute: boolean, rowAbsolute: boolean): string {
    return (columnAbsolute ? '$' : '') + letters(column) + (rowAbsolute ? '$' : '') + row
}

function referenceText(reference: Reference, row1: number, row2: number): string {
    const columnAbsolute1 = (reference.absolute & 1) !== 0
    const rowAbsolute1 = (reference.absolute & 2) !== 0
    const columnAbsolute2 = (reference.absolute & 4) !== 0
    const rowAbsolute2 = (reference.absolute & 8) !== 0
    switch (reference.shape) {
        case 'cell': return cell(reference.column1, row1, columnAbsolute1, rowAbsolute1)
        case 'long': return cell(reference.column1, row1, columnAbsolute1, rowAbsolute1) + ':' + PREFIX_TEXT[reference.prefix] + cell(reference.column2, row2, columnAbsolute2, rowAbsolute2)
        case 'range': return cell(reference.column1, row1, columnAbsolute1, rowAbsolute1) + ':' + cell(reference.column2, row2, columnAbsolute2, rowAbsolute2)
        case 'column': return (columnAbsolute1 ? '$' : '') + letters(reference.column1) + ':' + (columnAbsolute2 ? '$' : '') + letters(reference.column2)
        default: return (rowAbsolute1 ? '$' : '') + row1 + ':' + (rowAbsolute2 ? '$' : '') + row2
    }
}

function oracle(reference: Reference, points: InsertPoint[], inside: number, owner: boolean, hits: { threeD: boolean }): string {
    const original = PREFIX_TEXT[reference.prefix] + referenceText(reference, reference.row1, reference.row2)
    if (reference.shape === 'column') return original
    const kind = reference.prefix
    if (kind.startsWith('threeD')) {
        if (kind !== 'threeDOther') hits.threeD = true
        return original
    }
    if (kind === 'external' || kind === 'externalQuoted' || kind === 'path' || kind === 'externalThreeD') return original
    const applies = kind === 'none' ? owner : kind !== 'other' && kind !== 'otherQuoted' && kind !== 'apostrophe' && kind !== 'dottedI' && kind !== 'finalSigma' && kind !== 'astral'
    if (!applies) return original
    const startRow = (row: number): number => {
        let moved = row
        for (let index = 0; index < points.length; index++) if (points[index].row < row) moved += points[index].extra
        return moved
    }
    const endRow = (row: number): number => {
        if (row === MAX_ROW) return row
        let moved = row
        for (let index = 0; index < points.length; index++) {
            if (points[index].row > row) continue
            if (index === inside && points[index].row === row) continue
            moved += points[index].extra
        }
        return moved
    }
    if (reference.shape === 'cell') {
        const moved = startRow(reference.row1)
        return PREFIX_TEXT[reference.prefix] + (moved > MAX_ROW ? '#REF!' : referenceText(reference, moved, 0))
    }
    const low = Math.min(reference.row1, reference.row2)
    const high = Math.max(reference.row1, reference.row2)
    const newLow = startRow(low)
    const newHigh = endRow(high)
    if (newLow > MAX_ROW || newHigh > MAX_ROW) return PREFIX_TEXT[reference.prefix] + '#REF!'
    const first = reference.row1 <= reference.row2 ? newLow : newHigh
    const second = reference.row1 <= reference.row2 ? newHigh : newLow
    return PREFIX_TEXT[reference.prefix] + referenceText(reference, first, second)
}

const LITERALS = ['SUM(', 'IF(', 'AVERAGE(', 'LOG10(', 'ROUND(', ' ', '1.5E3', '42', 'TRUE', '"A5 and Sheet1!B7"', '"it""s A9"', 'Sales[Amount]', 'Sales[[#This Row],[A6]]', 'Total_5', '#REF!', '#N/A', 'NOW()', "'Quoted name'!Total"]
const SEPARATORS = ['+', '-', '*', '/', ',', '&', ' ', '=', '<', '^']

function generateFormula(next: () => number): Segment[] {
    const segments: Segment[] = []
    const items = 1 + Math.floor(next() * 4)
    const rowAt = (): number => {
        const pick = next()
        if (pick < 0.55) return 1 + Math.floor(next() * 30)
        if (pick < 0.75) return 1 + Math.floor(next() * 3000)
        if (pick < 0.85) return MAX_ROW - Math.floor(next() * 12)
        return 1 + Math.floor(next() * MAX_ROW)
    }
    for (let item = 0; item < items; item++) {
        if (item > 0) {
            const last = segments[segments.length - 1]
            let separator = SEPARATORS[Math.floor(next() * SEPARATORS.length)]
            if (last === '#N/A' && separator === '/') separator = '+'
            segments.push(separator)
        }
        const pick = next()
        if (pick < 0.15) {
            segments.push(LITERALS[5 + Math.floor(next() * (LITERALS.length - 5))].trim() || '0')
            continue
        }
        const wrapped = pick < 0.3
        if (wrapped) segments.push(LITERALS[Math.floor(next() * 5)])
        const count = wrapped && next() < 0.4 ? 2 : 1
        for (let index = 0; index < count; index++) {
            if (index > 0) segments.push(',')
            const shapeRoll = next()
            const reference: Reference = {
                prefix: next() < 0.45 ? 'none' : PREFIX_KINDS[Math.floor(next() * PREFIX_KINDS.length)],
                shape: shapeRoll < 0.3 ? 'cell' : shapeRoll < 0.6 ? 'range' : shapeRoll < 0.78 ? 'long' : shapeRoll < 0.9 ? 'column' : 'rows',
                column1: 1 + Math.floor(next() * (next() < 0.9 ? 30 : 16384)),
                column2: 1 + Math.floor(next() * 30),
                row1: rowAt(),
                row2: rowAt(),
                absolute: Math.floor(next() * 16)
            }
            if ((reference.shape === 'range' || reference.shape === 'long') && next() < 0.6) reference.row2 = Math.min(MAX_ROW, reference.row1 + Math.floor(next() * 20))
            if (reference.shape === 'column') {
                reference.column2 = Math.max(reference.column1, reference.column2)
            }
            segments.push(reference)
        }
        if (wrapped) segments.push(')')
    }
    return segments
}

interface Case {
    points: InsertPoint[]
    inside: number
}

const CASES: Case[] = [
    { points: [{ row: 5, extra: 99 }], inside: -1 },
    { points: [{ row: 3, extra: 10 }, { row: 8, extra: 0 }, { row: 20, extra: 1000 }], inside: -1 },
    { points: [{ row: 12, extra: 1048000 }, { row: 14, extra: 100 }], inside: -1 },
    { points: [{ row: 5, extra: 99 }], inside: 0 }
]

const COMMITTED_FORMULAS = 6500

function build(): { rows: unknown[][], checked: number } {
    const next = random(20261219)
    const rows: unknown[][] = []
    let checked = 0
    for (let formulaIndex = 0; formulaIndex < 30000; formulaIndex++) {
        const segments = generateFormula(next)
        let text = ''
        for (let index = 0; index < segments.length; index++) {
            const segment = segments[index]
            text += typeof segment === 'string' ? segment : PREFIX_TEXT[segment.prefix] + referenceText(segment, segment.row1, segment.row2)
        }
        const owner = next() < 0.5
        const outputs: (string | 0)[] = []
        let threeDMask = 0
        const compiled = compileFormula(text, true)
        for (let caseIndex = 0; caseIndex < CASES.length; caseIndex++) {
            const { points, inside } = CASES[caseIndex]
            let expected = ''
            const hits = { threeD: false }
            for (let index = 0; index < segments.length; index++) {
                const segment = segments[index]
                expected += typeof segment === 'string' ? segment : oracle(segment, points, inside, owner, hits)
            }
            const plan = new RowInsertPlan(points, TARGET)
            const actual = insertRows(compiled, plan, owner, inside)
            assert.equal(actual, expected, `${text} case ${caseIndex} owner ${owner}`)
            assert.equal(plan.threeDHit, hits.threeD, `${text} three-D flag case ${caseIndex}`)
            if (plan.threeDHit) threeDMask |= 1 << caseIndex
            outputs.push(actual === text ? 0 : actual)
            checked++
        }
        if (formulaIndex < COMMITTED_FORMULAS) rows.push([text, owner ? 1 : 0, outputs, threeDMask])
    }
    return { rows, checked }
}

test('a generated set of 30,000 formulas matches an independent oracle and its first 6,500 are written for the Go conformance test', () => {
    const { rows, checked } = build()
    assert.equal(checked, 120000)
    const file = path.join(__dirname, 'formula-insert-rows-corpus.json')
    const content = JSON.stringify({ target: TARGET, cases: CASES, formulas: rows }) + '\n'
    if (process.env.UPDATE_INSERT_CORPUS === '1' || !fs.existsSync(file)) fs.writeFileSync(file, content)
    else assert.equal(fs.readFileSync(file, 'utf8').replace(/\r\n/g, '\n'), content, 'The corpus file is out of date. Run with UPDATE_INSERT_CORPUS=1.')
})

test('the points compose: the points one after the other from the last to the first give the same text', () => {
    const next = random(77)
    const points = CASES[1].points
    for (let formulaIndex = 0; formulaIndex < 5000; formulaIndex++) {
        const segments = generateFormula(next)
        let text = ''
        for (let index = 0; index < segments.length; index++) {
            const segment = segments[index]
            text += typeof segment === 'string' ? segment : PREFIX_TEXT[segment.prefix] + referenceText(segment, segment.row1, segment.row2)
        }
        const owner = next() < 0.5
        const together = insert(text, points, owner)
        let step = text
        for (let index = points.length - 1; index >= 0; index--) step = insert(step, [points[index]], owner)
        assert.equal(step, together, text)
    }
})

test('with no extra rows the text does not change', () => {
    const next = random(5)
    for (let formulaIndex = 0; formulaIndex < 3000; formulaIndex++) {
        const segments = generateFormula(next)
        let text = ''
        for (let index = 0; index < segments.length; index++) {
            const segment = segments[index]
            text += typeof segment === 'string' ? segment : PREFIX_TEXT[segment.prefix] + referenceText(segment, segment.row1, segment.row2)
        }
        assert.equal(insert(text, [{ row: 5, extra: 0 }, { row: 9, extra: 0 }]), text)
    }
})

test('a sheet name is compared without case, with quotes and doubled apostrophes removed', () => {
    assert.equal(insert("'sheet1'!A6", area, false), "'sheet1'!A105")
    assert.equal(insert("'it''s a'!A6", area, false, -1, "It's A"), "'it''s a'!A105")
    assert.equal(insert("'it''s'!A6", area, false, -1, "its"), "'it''s'!A6")
    assert.equal(insert('Sheet1x!A6', area, false), 'Sheet1x!A6')
    assert.equal(insert('Sheet!A6', area, false), 'Sheet!A6')
    assert.equal(insert("'\u00dcber'!A6", area, false, -1, '\u00fcber'), "'\u00dcber'!A105")
})

test('a sheet name whose lower case is not one unit is found, with the same fold on both sides', () => {
    const names = ['\u0130', '\u0130stanbul', 'SATI\u015e \u0130ADE', '\u038c\u03a3\u039f\u03a3', '\ud801\udc00']
    for (let index = 0; index < names.length; index++) {
        const name = names[index]
        const quoted = name.indexOf(' ') !== -1
        const prefix = quoted ? `'${name}'!` : `${name}!`
        assert.equal(insert(prefix + 'A6', area, false, -1, name), prefix + 'A105', name)
        assert.equal(insert(prefix + 'A6:' + prefix + 'A9', area, false, -1, name), prefix + 'A105:' + prefix + 'A108', name)
        assert.equal(insert(prefix + 'A6', area, false), prefix + 'A6', name)
        const plan = new RowInsertPlan(area, name)
        const threeD = quoted ? `SUM('${name}:Other'!A1)` : `SUM(${name}:Other!A1)`
        insertRows(compileFormula(threeD, true), plan, false)
        assert.equal(plan.threeDHit, true, name)
    }
})

test('a reference after #REF! (a deleted sheet) is not on the target sheet', () => {
    assert.equal(insert('#REF!A6', area, true), '#REF!A6')
    assert.equal(insert('#REF!A6+A6', area, true), '#REF!A6+A105')
    assert.equal(insert('SUM(#REF!A6:A8)', area, true), 'SUM(#REF!A6:A8)')
    assert.equal(insert('#REF!A6', area, false), '#REF!A6')
})

test('a sheet name with a final sigma matches the spelling in capitals, as Excel does', () => {
    assert.equal(insert('\u038c\u03a3\u039f\u03a3!A6', area, false, -1, '\u03cc\u03c3\u03bf\u03c2'), '\u038c\u03a3\u039f\u03a3!A105')
    assert.equal(insert('\u03cc\u03c3\u03bf\u03c2!A6', area, false, -1, '\u038c\u03a3\u039f\u03a3'), '\u03cc\u03c3\u03bf\u03c2!A105')
    assert.equal(insert('\u03cc\u03c3\u03bf\u03c3!A6', area, false, -1, '\u03cc\u03c3\u03bf\u03c2'), '\u03cc\u03c3\u03bf\u03c3!A105')
})

test('a formula that grows past the limit sets formulaTooLong', () => {
    const text = 'A9+'.repeat(2047) + 'A9'
    const plan = new RowInsertPlan([{ row: 5, extra: 1000000 }], TARGET)
    const result = insertRows(compileFormula(text, true), plan, true)
    assert.equal(text.length, 6143)
    assert.equal(result.length, 18431)
    assert.ok(result.length > MAX_FORMULA_CHARS)
    assert.equal(plan.formulaTooLong, true)
    const small = new RowInsertPlan(area, TARGET)
    insertRows(compileFormula('A9+A9', true), small, true)
    assert.equal(small.formulaTooLong, false)
    const unchanged = new RowInsertPlan([{ row: 5, extra: 1000000 }], TARGET)
    insertRows(compileFormula('A1+'.repeat(3000) + 'A1', true), unchanged, true)
    assert.equal(unchanged.formulaTooLong, false)
})

function named(text: string, low: InsertPoint[], high: InsertPoint[], ownerIsTarget = true, inside = -1): { text: string, names: string[] } {
    const names: string[] = []
    const namer = {
        high: new RowInsertPlan(high, TARGET),
        name(sheet: string | undefined, absolute: string, rowRelative: boolean): string {
            names.push(`${sheet ?? ''}|${absolute}|${rowRelative}`)
            return `_n${names.length}`
        }
    }
    return { text: insertRows(compileFormula(text, true), new RowInsertPlan(low, TARGET), ownerIsTarget, inside, namer), names }
}

test('the namer replaces the references whose place depends on the extra rows that are not known', () => {
    const unknown = [{ row: 5, extra: 0 }]
    const guess = [{ row: 5, extra: 1 }]
    assert.deepEqual(named('SUM(D5:D5)+D9', unknown, guess), { text: 'SUM(_n1)+_n2', names: ['|$D$5:$D$5|true', '|$D$9|true'] })
    assert.deepEqual(named("SUM('Sheet1'!$D$5:$D$8)*2", unknown, guess, false), { text: 'SUM(_n1)*2', names: ["'Sheet1'|$D$5:$D$8|false"] })
    assert.deepEqual(named('Sheet1!A1:Sheet1!A9', unknown, guess, false), { text: '_n1', names: ['Sheet1|$A$1:$A$9|true'] })
    assert.deepEqual(named('SUM(D1:D4)+Other!D9+D:D', unknown, guess), { text: 'SUM(D1:D4)+Other!D9+D:D', names: [] })
    assert.deepEqual(named('SUM($D$5:D5)+$D$6', unknown, guess, true, 0), { text: 'SUM($D$5:D5)+_n1', names: ['|$D$6|false'] })
})

test('the namer keeps the changes that the known extra rows make', () => {
    const known = [{ row: 5, extra: 3 }, { row: 9, extra: 0 }]
    const guess = [{ row: 5, extra: 3 }, { row: 9, extra: 1 }]
    assert.deepEqual(named('D6+D12', known, guess), { text: 'D9+_n1', names: ['|$D$12|true'] })
})
