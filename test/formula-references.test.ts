import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { checkFormulaLength, compileFormula, compiledFormulaBytes, MAX_FORMULA_CHARS, r1c1RangeToA1, r1c1ToA1, shiftFormula } from '../src/formula-references'
import { XlsxReadError } from '../src/xlsx-read-error'

function shift(text: string, rowOffset: number, columnOffset: number): string {
    return shiftFormula(compileFormula(text), rowOffset, columnOffset)
}

function countReferences(text: string): number {
    return compileFormula(text).references.length / 6
}

test('shift: every kind of reference', () => {
    assert.equal(shift('A1', 1, 1), 'B2')
    assert.equal(shift('a1', 1, 1), 'B2')
    assert.equal(shift('$A$1', 5, 5), '$A$1')
    assert.equal(shift('A$1', 5, 1), 'B$1')
    assert.equal(shift('$A1', 1, 5), '$A2')
    assert.equal(shift('SUM(A1:B2)', 1, 1), 'SUM(B2:C3)')
    assert.equal(shift('SUM(A1,B2)', 1, 0), 'SUM(A2,B3)')
    assert.equal(shift('A:A', 3, 1), 'B:B')
    assert.equal(shift('$A:$C', 3, 1), '$A:$C')
    assert.equal(shift('B:$C', 3, 1), 'C:$C')
    assert.equal(shift('1:1', 1, 1), '2:2')
    assert.equal(shift('$1:$3', 1, 1), '$1:$3')
    assert.equal(shift('$1:3', 1, 1), '$1:4')
    assert.equal(shift('A1:B2:C3', 1, 1), 'B2:C3:D4')
    assert.equal(shift('A1B2', 1, 1), 'A1B2')
    assert.equal(shift('A9', 1, 0), 'A10')
    assert.equal(shift('Z1', 0, 1), 'AA1')
    assert.equal(shift('XFC1', 0, 1), 'XFD1')
})

test('shift: text that is not a reference stays', () => {
    const same = [
        '"A1"', '"say ""A1"" now"', '"A1', "'A1'", "'It''s'", 'XFE1', 'A1048577', 'A0', 'A1.5', '1E3', '1.5E+3', '1.5:2', 'TRUE:FALSE',
        '{1,2;3,4}', 'Table1[[#This Row],[A1]]', 'Table1[A1]', "Table1[Col'[A1']]", '[1]', '#REF!', '#N/A', '#DIV/0!', '#NAME?', '#GETTING_DATA',
        '1A1', '.A1', 'A1_', 'A1\\', 'X.A1', '日本語1', 'A', '$', '$$$$', '()', '', 'R[1]C[1]', '$A$', '$1$'
    ]
    for (const text of same) assert.equal(shift(text, 3, 2), text, text)
})

test('shift: traps with names, functions, strings and sheets', () => {
    assert.equal(shift('LOG10(A1)', 1, 1), 'LOG10(B2)')
    assert.equal(shift('TAX2023', 1, 0), 'TAX2024')
    assert.equal(shift('XFE1+A1', 1, 1), 'XFE1+B2')
    assert.equal(shift('"A1"&A1', 1, 1), '"A1"&B2')
    assert.equal(shift("'A1'!A1", 1, 1), "'A1'!B2")
    assert.equal(shift("'It''s'!B2", 1, 1), "'It''s'!C3")
    assert.equal(shift("'My ''Sheet'''!B2:C3", 1, 1), "'My ''Sheet'''!C3:D4")
    assert.equal(shift('Table1[[#This Row],[A1]]+A1', 1, 1), 'Table1[[#This Row],[A1]]+B2')
    assert.equal(shift('[1]Sheet1!A1', 1, 1), '[1]Sheet1!B2')
    assert.equal(shift('A1#', 1, 1), 'B2#')
    assert.equal(shift('@A1', 1, 1), '@B2')
    assert.equal(shift('_xlfn.XLOOKUP(A1,B:B,C:C)', 1, 1), '_xlfn.XLOOKUP(B2,C:C,D:D)')
    assert.equal(shift('E3+1E3', 1, 1), 'F4+1E3')
    assert.equal(shift('1.5E-3*A1', 1, 1), '1.5E-3*B2')
    assert.equal(shift('Sheet1:Sheet3!A1', 1, 1), 'Sheet1:Sheet3!B2')
    assert.equal(shift('Sheet1!A1:Sheet1!B2', 1, 1), 'Sheet1!B2:Sheet1!C3')
    assert.equal(shift('IFERROR(A1,#N/A)+#REF!', 1, 1), 'IFERROR(B2,#N/A)+#REF!')
    assert.equal(shift('{A1,B2}', 1, 1), '{B2,C3}')
    assert.equal(shift('Größe+A1', 1, 1), 'Größe+B2')
    assert.equal(shift("'Überblick ☃'!A1", 1, 1), "'Überblick ☃'!B2")
    assert.equal(shift('"unterminated A1', 1, 1), '"unterminated A1')
    assert.equal(shift("'unterminated A1", 1, 1), "'unterminated A1")
    assert.equal(shift('Table1[unterminated A1', 1, 1), 'Table1[unterminated A1')
})

test('shift: a reference outside the sheet becomes #REF!', () => {
    assert.equal(shift('A1', -1, 0), '#REF!')
    assert.equal(shift('A1', 0, -1), '#REF!')
    assert.equal(shift('A1048576', 1, 0), '#REF!')
    assert.equal(shift('XFD1', 0, 1), '#REF!')
    assert.equal(shift('Sheet2!A1', -1, 0), 'Sheet2!#REF!')
    assert.equal(shift('SUM(A1:A3)', -1, 0), 'SUM(#REF!)')
    assert.equal(shift('SUM(A2:A3)', -1, 0), 'SUM(A1:A2)')
    assert.equal(shift('A1048575:A1048576', 1, 0), '#REF!')
    assert.equal(shift('$A$1', -5, -5), '$A$1')
    assert.equal(shift('A$1', -5, 0), 'A$1')
    assert.equal(shift('$A1', 0, -5), '$A1')
    assert.equal(shift('1:3', -1, 0), '#REF!')
    assert.equal(shift('1:3', 0, -9), '1:3')
    assert.equal(shift('A:C', 0, -1), '#REF!')
    assert.equal(shift('B:C', 0, -1), 'A:B')
    assert.equal(shift('A:A', -9, 0), 'A:A')
    assert.equal(shift('A1+B1', -1, 0), '#REF!+#REF!')
    assert.equal(shift('A2+A1', -1, 0), 'A1+#REF!')
    assert.equal(shift('A1', 1e9, 0), '#REF!')
})

test('shift: a reference that does not move keeps its text', () => {
    assert.equal(shift('a1+$b$2', 0, 0), 'a1+$b$2')
    assert.equal(shift('$a$1+a1', 5, 5), '$a$1+F6')
})

test('compile: reference table, kinds and ranges', () => {
    assert.equal(countReferences('A1:B2'), 2)
    assert.equal(countReferences('A1:B2:C3'), 3)
    assert.equal(countReferences('A:C'), 2)
    assert.equal(countReferences('1:3'), 2)
    assert.equal(countReferences('SUM(A1,B2)'), 2)
    assert.equal(countReferences('LOG10(1)'), 0)
    const compiled = compileFormula('SUM(A1:B2)')
    assert.equal(compiledFormulaBytes(compiled), 20 + 2 * 24 + 320)
})

test('checkFormulaLength: the limit is an XlsxReadError', () => {
    checkFormulaLength('A'.repeat(MAX_FORMULA_CHARS), MAX_FORMULA_CHARS, 'Cell B5')
    assert.throws(() => checkFormulaLength('A'.repeat(MAX_FORMULA_CHARS + 1), MAX_FORMULA_CHARS, 'Cell B5'), (error: unknown) =>
        error instanceof XlsxReadError && error.code === 'LIMIT' && error.message === 'Cell B5 has a formula longer than 8,192 characters')
})

test('R1C1: each row of the table, in cell B5', () => {
    const cases: [string, string][] = [
        ['R2C3', '$C$2'],
        ['R[-1]C', 'B4'],
        ['RC[2]', 'D5'],
        ['R[1]C[-1]', 'A6'],
        ['RC', 'B5'],
        ['R2', '$2:$2'],
        ['R[1]', '6:6'],
        ['R', '5:5'],
        ['C3', '$C:$C'],
        ['C[-1]', 'A:A'],
        ['C', 'B:B'],
        ['R1C1:R2C2', '$A$1:$B$2'],
        ['R[-1]C:R[1]C', 'B4:B6'],
        ['R[-9999999]C', '#REF!'],
        ['RC[20000]', '#REF!'],
        ['R[-5]C', '#REF!'],
        ['R[1048572]C', '#REF!'],
        ['R[1048571]C', 'B1048576'],
        ['R[1048570]C', 'B1048575'],
        ['RC[-2]', '#REF!'],
        ['RC[16382]', 'XFD5'],
        ['RC[16383]', '#REF!'],
        ['r2c3', '$C$2'],
        ['R2:R3', '$2:$3'],
        ['C1:C2', '$A:$B'],
        ['RC:RC[1]', 'B5:C5'],
        ['R[-1]C[-1]:R[1]C[1]', 'A4:C6'],
        ['R[-5]C:R[1]C', '#REF!']
    ]
    for (const [input, expected] of cases) assert.equal(r1c1ToA1(input, 5, 2), expected, input)
})

test('R1C1: text that is not a reference stays', () => {
    const same = [
        '"R1C1"', "'R1C1'", 'R12345678C1', 'R[-12345678]C', 'R1C12345678', 'R0C1', 'R1C0', 'R1048577C1', 'R1C16385', 'RCX', 'XR1C1', '1R1C1', 'R1C1(', 'RC[1](',
        'R[1', 'R[-]C', 'R[+1]C', 'R[1]C[', 'ROW()', 'COUNT(1)', 'Table1[[#This Row],[R1C1]]', '[1]', '#REF!', '#N/A', 'R1C1!', 'C.1', '1E3', 'A1', 'A1:B2', '', 'R.', 'R_', 'R\\'
    ]
    for (const text of same) assert.equal(r1c1ToA1(text, 5, 2), text, text)
})

test('R1C1: references inside formulas', () => {
    assert.equal(r1c1ToA1('ROUND(R[1]C,0)', 5, 2), 'ROUND(B6,0)')
    assert.equal(r1c1ToA1('SUM(R[-3]C:R[-1]C)', 5, 2), 'SUM(B2:B4)')
    assert.equal(r1c1ToA1('RC[1]+RC[-1]', 5, 2), 'C5+A5')
    assert.equal(r1c1ToA1("'R1C1'!R1C1", 5, 2), "'R1C1'!$A$1")
    assert.equal(r1c1ToA1('Sheet1!R[1]C', 5, 2), 'Sheet1!B6')
    assert.equal(r1c1ToA1('LOG10(RC)', 5, 2), 'LOG10(B5)')
    assert.equal(r1c1ToA1('Table1[[#This Row],[R1C1]]+RC', 5, 2), 'Table1[[#This Row],[R1C1]]+B5')
    assert.equal(r1c1ToA1('IF(RC[1]="R1C1",#N/A,RC)', 5, 2), 'IF(C5="R1C1",#N/A,B5)')
    assert.equal(r1c1ToA1('SUM(R[-4]C:R[-1]C)', 5, 2), 'SUM(B1:B4)')
    assert.equal(r1c1ToA1('SUM(R[-5]C:R[-1]C)', 5, 2), 'SUM(#REF!)')
    assert.equal(r1c1ToA1('R[1]C[1]+1.5E+3', 1, 1), 'B2+1.5E+3')
    assert.equal(r1c1ToA1('{1,2;3,4}+RC', 1, 1), '{1,2;3,4}+A1')
    assert.equal(r1c1ToA1('RC[1]', 1, 16384), '#REF!')
    assert.equal(r1c1ToA1('Größe+RC', 2, 3), 'Größe+C2')
})

test('R1C1: positions use the real row and column', () => {
    assert.equal(r1c1ToA1('R[-1]C[-1]', 2, 2), 'A1')
    assert.equal(r1c1ToA1('R[-1]C[-1]', 1, 2), '#REF!')
    assert.equal(r1c1ToA1('RC', 1048576, 16384), 'XFD1048576')
    assert.equal(r1c1ToA1('R', 1048576, 16384), '1048576:1048576')
})

test('R1C1 array range', () => {
    assert.equal(r1c1RangeToA1('R2C3:R4C3', 5, 2), 'C2:C4')
    assert.equal(r1c1RangeToA1('R[1]C[1]', 5, 2), 'C6')
    assert.equal(r1c1RangeToA1('RC:R[2]C', 5, 2), 'B5:B7')
    assert.equal(r1c1RangeToA1('R2C3', 1, 1), 'C2')
    const bad = ['', 'R2', 'C2', 'R1C1:R2', 'R[-5]C', 'R1C1:R[-9]C', 'x', 'R1C1:R2C2x', 'R1C1:', 'R1C1R2C2', 'R1C1:R2C2:R3C3', 'R1C1(']
    for (const text of bad) assert.equal(r1c1RangeToA1(text, 5, 2), undefined, text)
})

test('R1C1 output grows 8 times at most', () => {
    const text = 'R+'.repeat(16384)
    const output = r1c1ToA1(text, 1048576, 16384)
    assert.equal(output.length, 16 * 16384)
    assert.ok(output.length <= 8 * text.length)
})
