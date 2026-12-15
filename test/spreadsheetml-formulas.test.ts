import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as path from 'path'
import { FormulaValue, ReadCellValue, ReadObject, openWorkbook, readObjects, readRows, XlsxReadError } from '../index'
import { spreadsheetMl, worksheet } from './support/text-helpers'
import { r1c1ToA1 } from '../src/formula-references'

function number(formula: string | undefined, text: string, extra = ''): string {
    const attribute = formula === undefined ? '' : ` ss:Formula="${formula}"`
    return `<Cell${attribute}${extra}><Data ss:Type="Number">${text}</Data></Cell>`
}

async function read(source: Buffer | string, options: { formulas: true, maxTextChars?: number }): Promise<ReadCellValue[][]> {
    const rows: ReadCellValue[][] = []
    for await (const row of readRows(source, options)) rows.push(row.values)
    return rows
}

async function formulaOf(formula: string, row = 1, column = 1): Promise<string> {
    const cell = `<Cell ss:Index="${column}" ss:Formula="${formula}"><Data ss:Type="Number">1</Data></Cell>`
    const file = spreadsheetMl(worksheet(`<Row ss:Index="${row}">${cell}</Row>`))
    const value = (await read(file, { formulas: true }))[0][column - 1]
    assert.ok(value instanceof FormulaValue)
    return value.formula
}

test('a formula cell gives a FormulaValue with the result typed as Data', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${number('=1+2', '3')}<Cell ss:Formula="=&quot;a&quot;&amp;&quot;b&quot;"><Data ss:Type="String">ab</Data></Cell><Cell ss:Formula="=1=1"><Data ss:Type="Boolean">1</Data></Cell><Cell><Data ss:Type="Number">9</Data></Cell></Row>`))
    const [row] = await read(file, { formulas: true })
    assert.deepEqual(row[0], new FormulaValue('1+2', 3))
    assert.deepEqual(row[1], new FormulaValue('"a"&"b"', 'ab'))
    assert.deepEqual(row[2], new FormulaValue('1=1', true))
    assert.equal(row[3], 9)
})

test('a formula without Data gives a null result and an empty formula gives the plain value', async () => {
    const file = spreadsheetMl(worksheet(`<Row><Cell ss:Formula="=RC[1]"/>${number('', '5')}${number('=', '6')}</Row>`))
    const [row] = await read(file, { formulas: true })
    assert.deepEqual(row[0], new FormulaValue('B1', null))
    assert.equal(row[1], 5)
    assert.equal(row[2], 6)
})

test('relative references count from the cell', async () => {
    assert.equal(await formulaOf('=R[-1]C+RC[2]+R[1]C[-1]', 5, 2), 'B4+D5+A6')
    assert.equal(await formulaOf('=RC', 3, 3), 'C3')
})

test('absolute and mixed references', async () => {
    assert.equal(await formulaOf('=R2C3', 9, 9), '$C$2')
    assert.equal(await formulaOf('=R2C[1]+R[1]C3', 4, 4), 'E$2+$C5')
})

test('ranges, sums and other sheets', async () => {
    assert.equal(await formulaOf('=SUM(R[-3]C:R[-1]C)', 4, 1), 'SUM(A1:A3)')
    assert.equal(await formulaOf('=SUM(R1C1:R2C2)', 9, 9), 'SUM($A$1:$B$2)')
    assert.equal(await formulaOf("=Sheet2!R[1]C+'My Sheet'!R1C1", 2, 2), "Sheet2!B3+'My Sheet'!$A$1")
})

test('whole rows and columns', async () => {
    assert.equal(await formulaOf('=SUM(R)', 5, 2), 'SUM(5:5)')
    assert.equal(await formulaOf('=SUM(C)', 5, 2), 'SUM(B:B)')
    assert.equal(await formulaOf('=SUM(R2)+SUM(C[-1])', 5, 3), 'SUM($2:$2)+SUM(B:B)')
    assert.equal(await formulaOf('=SUM(C3)', 5, 3), 'SUM($C:$C)')
})

test('text that looks like R1C1 stays text', async () => {
    assert.equal(await formulaOf('=&quot;R1C1&quot;&amp;&apos;R1C1&apos;!RC&amp;LOG10(R[1]C)', 2, 2), '"R1C1"&\'R1C1\'!B2&LOG10(B3)')
    assert.equal(await formulaOf('=ROUND(1,2)+ROW()+COLUMN()+RC1+RCX+Rows', 1, 1), 'ROUND(1,2)+ROW()+COLUMN()+$A1+RCX+Rows')
})

test('a reference outside the sheet becomes #REF!', async () => {
    assert.equal(await formulaOf('=R[-5]C+RC[-5]', 2, 2), '#REF!+#REF!')
})

test('MergeAcross sets the column before the conversion', async () => {
    const file = spreadsheetMl(worksheet(`<Row><Cell ss:MergeAcross="2"><Data ss:Type="Number">1</Data></Cell>${number('=RC[-1]', '2')}</Row>`))
    const [row] = await read(file, { formulas: true })
    assert.deepEqual(row[3], new FormulaValue('C1', 2))
})

test('ArrayRange gives the array field in A1', async () => {
    const file = spreadsheetMl(worksheet(`<Row ss:Index="2">${number('=R[-1]C', '1', ' ss:ArrayRange="RC:R[2]C"')}</Row>`))
    const [row] = await read(file, { formulas: true })
    assert.deepEqual(row[0], new FormulaValue('A1', 1, 'A2:A4'))
})

test('a bad ArrayRange fails with BAD_VALUE', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${number('=1', '1', ' ss:ArrayRange="R[-5]C"')}</Row>`))
    await assert.rejects(read(file, { formulas: true }), (error: XlsxReadError) => error.code === 'BAD_VALUE' && error.message.startsWith('Cell A1 is not valid'))
})

test('a formula longer than 32,768 characters fails with LIMIT', async () => {
    const accepted = spreadsheetMl(worksheet(`<Row>${number('=' + '1'.repeat(32767), '1')}</Row>`))
    assert.equal(((await read(accepted, { formulas: true }))[0][0] as FormulaValue).formula.length, 32767)
    const long = spreadsheetMl(worksheet(`<Row>${number('=' + '1'.repeat(32769), '1')}</Row>`))
    await assert.rejects(read(long, { formulas: true }), (error: XlsxReadError) => error.code === 'LIMIT' && error.message === 'Cell A1 has a formula longer than 32,768 characters')
})

test('formula text counts against maxTextChars', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${number('=' + '1+'.repeat(20) + '1', '1')}</Row>`))
    await assert.rejects(read(file, { formulas: true, maxTextChars: 20 }), (error: XlsxReadError) => error.code === 'LIMIT')
    assert.equal((await read(file, { formulas: true, maxTextChars: 100 })).length, 1)
})

test('without the option a formula cell gives the plain value', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${number('=R[1]C', '3')}${number('=1', '4', ' ss:ArrayRange="bad"')}</Row>`))
    const rows: unknown[] = []
    for await (const row of readRows(file)) rows.push(row.values)
    assert.deepEqual(rows, [[3, 4]])
})

test('readObjects uses the result of a formula cell as the header key', async () => {
    const file = spreadsheetMl(worksheet(`<Row><Cell ss:Formula="=&quot;k&quot;"><Data ss:Type="String">key</Data></Cell></Row><Row>${number('=R[-1]C', '7')}</Row>`))
    const objects: ReadObject<ReadCellValue>[] = []
    for await (const object of readObjects(file, { formulas: true })) objects.push(object)
    assert.deepEqual(objects, [{ key: new FormulaValue('A1', 7) }])
})

test('workbook.rows gives formulas', async () => {
    const workbook = await openWorkbook(spreadsheetMl(worksheet(`<Row>${number('=1+1', '2')}</Row>`)))
    try {
        let count = 0
        for await (const row of workbook.rows(undefined, { formulas: true })) {
            assert.ok(row.values[0] instanceof FormulaValue)
            count++
        }
        assert.equal(count, 1)
    } finally {
        await workbook.close()
    }
})

test('HTML, tab-separated text and .xls accept formulas: true and give plain values', async () => {
    assert.deepEqual(await read(Buffer.from('<table><tr><td>=1+2</td><td>b</td></tr></table>'), { formulas: true }), [['=1+2', 'b']])
    assert.deepEqual(await read(Buffer.from('1\t=SUM(A1)\nx\ty\n'), { formulas: true }), [[1, '=SUM(A1)'], ['x', 'y']])
    const xls = path.join(__dirname, 'fixtures', 'read', 'excel.xls')
    const withOption = await read(xls, { formulas: true })
    const plain: unknown[] = []
    for await (const row of readRows(xls)) plain.push(row.values)
    assert.deepEqual(withOption, plain)
    for (const row of withOption) for (const value of row) assert.ok(!(value instanceof FormulaValue))
})

test('array ranges that Excel would repair fail with BAD_VALUE', async () => {
    const cases: [string, string][] = [
        [`<Row ss:Index="2">${number('=1', '1', ' ss:ArrayRange="R[-1]C:RC"')}</Row>`, 'not the top left cell'],
        [`<Row>${number('=1', '1', ' ss:ArrayRange="RC:R[2]C"')}</Row><Row>${number('=1', '1', ' ss:ArrayRange="RC:R[2]C"')}</Row>`, 'overlap'],
        [`<Row>${number('=1', '1', ' ss:ArrayRange="RC:R[2]C"')}</Row><Row>${number('=1+1', '2')}</Row>`, 'formula inside']
    ]
    for (const [rows, name] of cases) {
        await assert.rejects(read(spreadsheetMl(worksheet(rows)), { formulas: true }), (error: XlsxReadError) => error.code === 'BAD_VALUE', name)
    }
})

test('a value inside an array range and a formula below it pass', async () => {
    const file = spreadsheetMl(worksheet(`<Row>${number('=1', '1', ' ss:ArrayRange="RC:R[1]C"')}</Row><Row>${number(undefined, '2')}</Row><Row>${number('=1+1', '2')}</Row>`))
    const rows = await read(file, { formulas: true })
    assert.deepEqual(rows, [[new FormulaValue('1', 1, 'A1:A2')], [2], [new FormulaValue('1+1', 2)]])
})

test('the A1 text of a converted formula has the same limit as the R1C1 input', async () => {
    const base = '=' + 'R+'.repeat(2047) + 'R'
    const cell = (text: string) => `<Row ss:Index="1048576"><Cell ss:Formula="${text}"><Data ss:Type="Number">1</Data></Cell></Row>`
    const ok = (await read(spreadsheetMl(worksheet(cell(base + ' '))), { formulas: true }))[0][0]
    assert.ok(ok instanceof FormulaValue)
    assert.equal(ok.formula.length, 32768)
    const error = await read(spreadsheetMl(worksheet(cell(base + '  '))), { formulas: true }).then(() => undefined, (failure: unknown) => failure)
    assert.ok(error instanceof XlsxReadError)
    assert.equal(error.code, 'LIMIT')
    assert.equal(error.message, 'Cell A1048576 has a formula longer than 32,768 characters')
    const huge = '=' + 'R+'.repeat(16383) + 'R'
    const hugeError = await read(spreadsheetMl(worksheet(cell(huge))), { formulas: true }).then(() => undefined, (failure: unknown) => failure)
    assert.ok(hugeError instanceof XlsxReadError && hugeError.code === 'LIMIT')
})

test('the converter stops as soon as the output passes the limit', () => {
    assert.equal(r1c1ToA1('R+'.repeat(100000), 1048576, 16384, 32768), undefined)
    assert.equal(r1c1ToA1('R+R', 1048576, 16384, 32768), '1048576:1048576+1048576:1048576')
})
