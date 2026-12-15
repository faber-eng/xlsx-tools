import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { CellValue, FormulaValue, ReadCellValue, ReadRow, ReadObject, openWorkbook, readObjects, readRows, XlsxReadError } from '../index'
import { buildXlsx, sheetXml } from './support/build-xlsx'

function file(rows: string): Buffer {
    return buildXlsx(sheetXml(rows))
}

async function collect(source: Buffer, options: { formulas: true, maxTextChars?: number, dates?: boolean }): Promise<ReadCellValue[][]> {
    const rows: ReadCellValue[][] = []
    for await (const row of readRows(source, options)) rows.push(row.values)
    return rows
}

async function failure(source: Buffer): Promise<XlsxReadError> {
    try {
        await collect(source, { formulas: true })
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, `expected XlsxReadError, got ${(error as Error)?.stack}`)
        return error
    }
    throw new assert.AssertionError({ message: 'The read did not fail' })
}

function formulaOf(value: ReadCellValue | undefined): FormulaValue {
    assert.ok(value instanceof FormulaValue, `expected a FormulaValue, got ${String(value)}`)
    return value
}

test('a plain formula gives the text and the saved result', async () => {
    const rows = await collect(file('<row r="1"><c r="A1"><f>SUM(B1:B3)</f><v>6</v></c><c r="B1" t="str"><f>"a"&amp;"b"</f><v>ab</v></c><c r="C1" t="b"><f>TRUE()</f><v>1</v></c><c r="D1" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>'), { formulas: true })
    assert.deepEqual(rows, [[new FormulaValue('SUM(B1:B3)', 6), new FormulaValue('"a"&"b"', 'ab'), new FormulaValue('TRUE()', true), new FormulaValue('1/0', '#DIV/0!')]])
})

test('a formula with no saved result has a null result', async () => {
    const rows = await collect(file('<row r="1"><c r="A1"><f>A2+1</f></c><c r="B1"><f>A2+1</f><v></v></c></row>'), { formulas: true })
    assert.deepEqual(rows, [[new FormulaValue('A2+1', null), new FormulaValue('A2+1', null)]])
})

test('the formula text loses one leading equals sign and decodes escapes', async () => {
    const rows = await collect(file('<row r="1"><c r="A1"><f>=A2+1</f><v>1</v></c><c r="B1"><f>"_x0041_"</f><v>1</v></c></row>'), { formulas: true })
    assert.equal(formulaOf(rows[0][0]).formula, 'A2+1')
    assert.equal(formulaOf(rows[0][1]).formula, '"A"')
})

test('an empty f element gives the plain result', async () => {
    const rows = await collect(file('<row r="1"><c r="A1"><f/><v>5</v></c></row>'), { formulas: true })
    assert.deepEqual(rows, [[5]])
})

test('without the option a formula cell gives only the result', async () => {
    const source = file('<row r="1"><c r="A1"><f>SUM(B1:B3)</f><v>6</v></c><c r="B1"><f>A1</f></c></row>')
    const rows: CellValue[][] = []
    for await (const row of readRows(source)) rows.push(row.values)
    assert.deepEqual(rows, [[6]])
    const explicit: CellValue[][] = []
    for await (const row of readRows(source, { formulas: false })) explicit.push(row.values)
    assert.deepEqual(explicit, [[6]])
})

test('the result follows the dates option', async () => {
    const source = file('<row r="1"><c r="A1" t="d"><f>DATE(2024,1,2)</f><v>2024-01-02T00:00:00Z</v></c></row>')
    const rows = await collect(source, { formulas: true })
    assert.ok(formulaOf(rows[0][0]).result instanceof Date)
})

test('a shared formula shifts for each dependant', async () => {
    const rows = await collect(file(
        '<row r="1"><c r="B1"><f t="shared" ref="B1:C3" si="0">A1*$D$1+E$1</f><v>1</v></c><c r="C1"><f t="shared" si="0"/><v>2</v></c></row>' +
        '<row r="2"><c r="B2"><f t="shared" si="0"/><v>3</v></c><c r="C2"><f t="shared" si="0"/><v>4</v></c></row>' +
        '<row r="3"><c r="B3"><f t="shared" si="0"/><v>5</v></c></row>'), { formulas: true })
    assert.deepEqual(rows, [
        [null, new FormulaValue('A1*$D$1+E$1', 1), new FormulaValue('B1*$D$1+F$1', 2)],
        [null, new FormulaValue('A2*$D$1+E$1', 3), new FormulaValue('B2*$D$1+F$1', 4)],
        [null, new FormulaValue('A3*$D$1+E$1', 5)]
    ])
})

test('a dependant whose reference leaves the sheet gives #REF!', async () => {
    const rows = await collect(file(
        '<row r="1"><c r="A1"><f t="shared" ref="A1:B1" si="0">Sheet2!XFD1+$A1</f><v>1</v></c><c r="B1"><f t="shared" si="0"/><v>2</v></c></row>'), { formulas: true })
    assert.equal(formulaOf(rows[0][0]).formula, 'Sheet2!XFD1+$A1')
    assert.equal(formulaOf(rows[0][1]).formula, 'Sheet2!#REF!+$A1')
})

test('a shared element that has its own text keeps it', async () => {
    const rows = await collect(file(
        '<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">A1+1</f><v>1</v></c></row>' +
        '<row r="2"><c r="B2"><f t="shared" si="0">A2+10</f><v>2</v></c></row>'), { formulas: true })
    assert.equal(formulaOf(rows[1][1]).formula, 'A2+10')
})

test('shared formula groups can reuse an index after the first group ends', async () => {
    const rows = await collect(file(
        '<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">A1</f><v>1</v></c></row>' +
        '<row r="2"><c r="B2"><f t="shared" si="0"/><v>2</v></c></row>' +
        '<row r="3"><c r="B3"><f t="shared" ref="B3:B4" si="0">A3*2</f><v>3</v></c></row>' +
        '<row r="4"><c r="B4"><f t="shared" si="0"/><v>4</v></c></row>'), { formulas: true })
    assert.equal(formulaOf(rows[1][1]).formula, 'A2')
    assert.equal(formulaOf(rows[3][1]).formula, 'A4*2')
})

test('a shared master without a range lives to the end of the sheet', async () => {
    const rows = await collect(file(
        '<row r="1"><c r="B1"><f t="shared" si="3">A1</f><v>1</v></c></row>' +
        '<row r="500"><c r="B500"><f t="shared" si="3"/><v>2</v></c></row>'), { formulas: true })
    assert.equal(formulaOf(rows[1][1]).formula, 'A500')
})

test('a dependant after the end of the range of its group has no master', async () => {
    const error = await failure(file(
        '<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">A1</f><v>1</v></c></row>' +
        '<row r="3"><c r="B3"><f t="shared" si="0"/><v>2</v></c></row>'))
    assert.equal(error.code, 'BAD_VALUE')
    assert.match(error.message, /Cell B3 is not valid: it uses the shared formula 0, which has no master cell before it/)
})

test('a dependant before its master fails with BAD_VALUE', async () => {
    const error = await failure(file(
        '<row r="1"><c r="B1"><f t="shared" si="3"/><v>1</v></c></row>' +
        '<row r="2"><c r="B2"><f t="shared" ref="B2:B3" si="3">A2</f><v>2</v></c></row>'))
    assert.equal(error.code, 'BAD_VALUE')
    assert.match(error.message, /Cell B1 is not valid: it uses the shared formula 3, which has no master cell before it/)
})

test('a shared index that is not a number fails with BAD_VALUE', async () => {
    const indexes = ['x', '-1', '1e3', '12345678901234567890', '2147483648', '']
    for (const index of indexes) {
        const error = await failure(file(`<row r="1"><c r="B1"><f t="shared" si="${index}">A1</f><v>1</v></c></row>`))
        assert.equal(error.code, 'BAD_VALUE', index)
        assert.match(error.message, /Cell B1 is not valid: the shared formula index ".*" is not a number/)
    }
    const missing = await failure(file('<row r="1"><c r="B1"><f t="shared">A1</f><v>1</v></c></row>'))
    assert.equal(missing.code, 'BAD_VALUE')
    assert.equal((await collect(file('<row r="1"><c r="B1"><f t="shared" si="2147483647">A1</f><v>1</v></c></row>'), { formulas: true })).length, 1)
})

test('an array formula keeps its range and the other cells give results', async () => {
    const rows = await collect(file(
        '<row r="2"><c r="C2"><f t="array" ref="C2:C4">A2:A4*2</f><v>2</v></c></row>' +
        '<row r="3"><c r="C3"><v>4</v></c></row>' +
        '<row r="4"><c r="C4"><v>6</v></c></row>'), { formulas: true })
    assert.deepEqual(rows[0][2], new FormulaValue('A2:A4*2', 2, 'C2:C4'))
    assert.equal(formulaOf(rows[0][2]).array, 'C2:C4')
    assert.equal(rows[1][2], 4)
    assert.equal(rows[2][2], 6)
})

test('an array formula with a bad range fails with BAD_VALUE', async () => {
    const ranges = ['', 'C2:', 'XFE1', 'A0', 'A1048577', 'A1:B2:C3', 'x', 'A1B2']
    for (const range of ranges) {
        const error = await failure(file(`<row r="2"><c r="C2"><f t="array" ref="${range}">A2</f><v>2</v></c></row>`))
        assert.equal(error.code, 'BAD_VALUE', range)
        assert.match(error.message, /Cell C2 is not valid: it has an array formula with/)
    }
    const missing = await failure(file('<row r="2"><c r="C2"><f t="array">A2</f><v>2</v></c></row>'))
    assert.equal(missing.code, 'BAD_VALUE')
})

test('a data table cell gives its result', async () => {
    const rows = await collect(file(
        '<row r="1"><c r="B1"><f t="dataTable" ref="B1:B2" dt2D="0" dtr="0" r1="A1"/><v>7</v></c></row>' +
        '<row r="2"><c r="B2"><v>8</v></c></row>'), { formulas: true })
    assert.deepEqual(rows, [[null, 7], [null, 8]])
})

test('formula text counts against maxTextChars', async () => {
    const source = file('<row r="1"><c r="A1"><f>SUM(B1:B3)</f><v>6</v></c></row>')
    await assert.rejects(collect(source, { formulas: true, maxTextChars: 9 }), (error: XlsxReadError) => error.code === 'LIMIT' && /maxTextChars/.test(error.message))
    assert.equal((await collect(source, { formulas: true, maxTextChars: 10 })).length, 1)
    const plain: CellValue[][] = []
    for await (const row of readRows(source, { maxTextChars: 0 })) plain.push(row.values)
    assert.deepEqual(plain, [[6]])
})

test('a formula of 8,192 characters passes and 8,193 characters fail', async () => {
    const ok = await collect(file(`<row r="1"><c r="A1"><f>"${'x'.repeat(8190)}"</f><v>1</v></c></row>`), { formulas: true })
    assert.equal(formulaOf(ok[0][0]).formula.length, 8192)
    const error = await failure(file(`<row r="1"><c r="B5"><f>"${'x'.repeat(8191)}"</f><v>1</v></c></row>`))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /Cell B1 has a formula longer than 8,192 characters/)
})

test('readObjects uses the result of a formula cell in the header', async () => {
    const source = file(
        '<row r="1"><c r="A1" t="str"><f>"Total"</f><v>Total</v></c><c r="B1"><f>1+1</f></c><c r="C1" t="str"><v>Name</v></c></row>' +
        '<row r="2"><c r="A2"><f>SUM(C2:C3)</f><v>9</v></c><c r="B2"><v>2</v></c><c r="C2" t="str"><v>x</v></c></row>')
    const objects: ReadObject<ReadCellValue>[] = []
    for await (const object of readObjects(source, { formulas: true })) objects.push(object)
    assert.deepEqual(Object.keys(objects[0]), ['Total', 'B', 'Name'])
    assert.deepEqual(objects[0].Total, new FormulaValue('SUM(C2:C3)', 9))
})

test('openWorkbook rows and objects take the formulas option', async () => {
    const workbook = await openWorkbook(file('<row r="1"><c r="A1" t="str"><v>h</v></c></row><row r="2"><c r="A2"><f>1+1</f><v>2</v></c></row>'))
    try {
        const rows: ReadRow<ReadCellValue>[] = []
        for await (const row of workbook.rows(0, { formulas: true })) rows.push(row)
        assert.deepEqual(rows[1].values, [new FormulaValue('1+1', 2)])
        const objects: ReadObject<ReadCellValue>[] = []
        for await (const object of workbook.objects(0, { formulas: true })) objects.push(object)
        assert.deepEqual(objects, [{ h: new FormulaValue('1+1', 2) }])
        const plain: ReadRow[] = []
        for await (const row of workbook.rows()) plain.push(row)
        assert.deepEqual(plain[1].values, [2])
        const typed: CellValue = plain[1].values[0]
        assert.equal(typed, 2)
    } finally {
        await workbook.close()
    }
})

test('the formulas option must be a boolean', async () => {
    const source = file('<row r="1"><c r="A1"><v>1</v></c></row>')
    await assert.rejects(readRows(source, { formulas: 'yes' as unknown as boolean }).next(), TypeError)
})

test('formats without formulas ignore the option', async () => {
    const html = Buffer.from('<table><tr><td>1</td><td>b</td></tr></table>')
    const rows: ReadCellValue[][] = []
    for await (const row of readRows(html, { formulas: true })) rows.push(row.values)
    assert.deepEqual(rows, [[1, 'b']])
})

test('array ranges that Excel would repair fail with BAD_VALUE', async () => {
    const cases: [string, string][] = [
        ['<row r="4"><c r="C4"><f t="array" ref="C4:C2">1</f><v>1</v></c></row>', 'reversed range'],
        ['<row r="2"><c r="C2"><f t="array" ref="D9">1</f><v>1</v></c></row>', 'range without the cell'],
        ['<row r="3"><c r="C3"><f t="array" ref="C2:C4">1</f><v>1</v></c></row>', 'formula not in the top left cell'],
        ['<row r="1"><c r="B1"><f t="array" ref="A1:B2">1</f><v>1</v></c></row>', 'formula not in the top left cell, same row'],
        ['<row r="1"><c r="A1"><f t="array" ref="A1:XFD1048576">1</f><v>1</v></c></row>', 'more than 1,048,576 cells'],
        ['<row r="1"><c r="C1"><f t="array" ref="C1:C3">1</f><v>1</v></c></row><row r="2"><c r="C2"><f t="array" ref="C2:C4">1</f><v>1</v></c></row>', 'overlap'],
        ['<row r="1"><c r="C1"><f t="array" ref="C1:C3">1</f><v>1</v></c></row><row r="2"><c r="C2"><f>1+1</f><v>2</v></c></row>', 'plain formula inside'],
        ['<row r="1"><c r="C1"><f t="array" ref="C1:D1">1</f><v>1</v></c><c r="D1"><f t="shared" si="0">1</f><v>1</v></c></row>', 'shared formula inside']
    ]
    for (const [xml, name] of cases) {
        const error = await failure(file(xml))
        assert.equal(error.code, 'BAD_VALUE', name)
    }
})

test('values and formulas outside an array range pass', async () => {
    const rows = await collect(file(
        '<row r="1"><c r="C1"><f t="array" ref="C1:C2">A1:A2</f><v>1</v></c><c r="D1"><f>1+1</f><v>2</v></c></row>' +
        '<row r="2"><c r="C2"><v>4</v></c></row>' +
        '<row r="3"><c r="C3"><f t="array" ref="C3">1</f><v>1</v></c></row>'), { formulas: true })
    assert.equal(formulaOf(rows[0][2]).array, 'C1:C2')
    assert.equal(rows[1][2], 4)
    assert.equal(formulaOf(rows[2][2]).array, 'C3')
})

test('a formula in a cell with text keeps the text of the value', async () => {
    const inline = await collect(file('<row r="1"><c r="A1" t="inlineStr"><is><t>ab<f/>cd</t></is></c></row>'), { formulas: true })
    assert.deepEqual(inline, [['abcd']])
    const plain = await collect(file('<row r="1"><c r="A1" t="inlineStr"><is><t>ab<f/>cd</t></is></c></row>'), { formulas: false } as never)
    assert.deepEqual(plain, [['abcd']])
    const value = await collect(file('<row r="1"><c r="A1" t="str"><f>1</f><v>ab<f t="dataTable"/>cd</v></c></row>'), { formulas: true })
    assert.deepEqual(value, [[new FormulaValue('1', 'abcd')]])
})

test('a value inside the text of a formula keeps the text of the formula', async () => {
    const rows = await collect(file('<row r="1"><c r="A1"><f>A1<v/>+B1</f><v>1</v></c></row>'), { formulas: true })
    assert.deepEqual(rows, [[new FormulaValue('A1+B1', 1)]])
})
