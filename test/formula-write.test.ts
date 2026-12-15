import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { unzipSync, strFromU8 } from 'fflate'
import { PassThrough } from 'stream'
import { FormulaValue, ReadCellValue, createXlsxWriter, formula, readRows } from '../index'
import { buildXlsx, sheetXml } from './support/build-xlsx'

async function writeFile(rows: ReadCellValue[][]): Promise<Buffer> {
    const output = new PassThrough()
    const chunks: Buffer[] = []
    output.on('data', chunk => chunks.push(chunk))
    const writer = createXlsxWriter(output)
    const batch = rows.map(values => ({ cells: values.map(value => ({ value })) }))
    await writer.writeRows(batch)
    await writer.end()
    return Buffer.concat(chunks)
}

async function readBack(source: Buffer): Promise<ReadCellValue[][]> {
    const rows: ReadCellValue[][] = []
    for await (const row of readRows(source, { formulas: true })) rows.push(row.values)
    return rows
}

function sheetOf(source: Buffer): string {
    return strFromU8(unzipSync(source)['xl/worksheets/sheet1.xml'])
}

test('read, write and read again gives the same plain, string, boolean and error formulas', async () => {
    const original = buildXlsx(sheetXml(
        '<row r="1"><c r="A1"><f>SUM(B1:B3)</f><v>6</v></c><c r="B1" t="str"><f>&quot;a&quot;&amp;&quot;b&quot;</f><v>ab</v></c><c r="C1" t="b"><f>TRUE()</f><v>1</v></c><c r="D1" t="e"><f>1/0</f><v>#DIV/0!</v></c><c r="E1" t="str"><f>&quot;42&quot;</f><v>42</v></c><c r="F1"><f>A2+1</f></c></row>'))
    const first = await readBack(original)
    const written = await writeFile(first)
    assert.deepEqual(await readBack(written), first)
    const xml = sheetOf(written)
    assert.match(xml, /<c r="D1" s="\d+" t="e"><f>1\/0<\/f><v>#DIV\/0!<\/v><\/c>/)
    assert.match(xml, /<c r="B1" s="\d+" t="str"><f>&quot;a&quot;&amp;&quot;b&quot;<\/f><v>ab<\/v><\/c>/)
    assert.match(xml, /<c r="C1" s="\d+" t="b"><f>TRUE\(\)<\/f><v>1<\/v><\/c>/)
    assert.match(xml, /<c r="E1" s="\d+" t="str"><f>&quot;42&quot;<\/f><v>42<\/v><\/c>/)
    assert.match(xml, /<c r="F1" s="\d+"><f>A2\+1<\/f><\/c>/)
})

test('a shared formula is written as a plain formula in each cell', async () => {
    const original = buildXlsx(sheetXml(
        '<row r="1"><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c></row>' +
        '<row r="2"><c r="B2"><f t="shared" si="0"/><v>4</v></c></row>' +
        '<row r="3"><c r="B3"><f t="shared" si="0"/><v>6</v></c></row>'))
    const first = await readBack(original)
    const written = await writeFile(first)
    assert.deepEqual(await readBack(written), first)
    const xml = sheetOf(written)
    assert.equal(xml.includes('t="shared"'), false)
    assert.match(xml, /<f>A2\*2<\/f>/)
    assert.match(xml, /<f>A3\*2<\/f>/)
})

test('an array formula is written on the anchor cell with its range', async () => {
    const original = buildXlsx(sheetXml(
        '<row r="1"><c r="C1"><f t="array" ref="C1:C3">A1:A3*2</f><v>2</v></c></row>' +
        '<row r="2"><c r="C2"><v>4</v></c></row>' +
        '<row r="3"><c r="C3"><v>6</v></c></row>'))
    const first = await readBack(original)
    const written = await writeFile(first)
    assert.deepEqual(await readBack(written), first)
    assert.match(sheetOf(written), /<c r="C1" s="\d+"><f t="array" ref="C1:C3">A1:A3\*2<\/f><v>2<\/v><\/c>/)
})

test('an array range in lower case is written in upper case', async () => {
    const written = await writeFile([[new FormulaValue('B1:B2', 1, 'a1:a2')], [2]])
    assert.match(sheetOf(written), /<f t="array" ref="A1:A2">B1:B2<\/f>/)
})

test('a bad array range is refused', async () => {
    const bad = ['A1:', '$A$1', 'A0', 'B1:B2', 'A2:A1', 'A1:XFE1', 'A1:A1048577', 'A1:XFD1048576', 'x', '', 'A1:B2:C3', ' A1']
    for (const range of bad) {
        await assert.rejects(writeFile([[new FormulaValue('SUM(B1)', 1, range)]]), /array range/, range)
    }
})

test('a formula value and a formula on one cell are refused', async () => {
    const writer = createXlsxWriter(new PassThrough().on('data', () => undefined))
    await assert.rejects(writer.writeRows([{ cells: [{ value: new FormulaValue('A1'), formula: 'B1' }] }]), /formula value and a formula/)
})

test('writeObjects writes the array range of a FormulaValue', async () => {
    const output = new PassThrough()
    const chunks: Buffer[] = []
    output.on('data', chunk => chunks.push(chunk))
    const writer = createXlsxWriter(output)
    await writer.writeObjects([{ a: new FormulaValue('SUM(B2:B3)', 3, 'A2'), b: formula('A2+1', 4) }])
    await writer.end()
    const xml = sheetOf(Buffer.concat(chunks))
    assert.match(xml, /<f t="array" ref="A2">SUM\(B2:B3\)<\/f><v>3<\/v>/)
    assert.match(xml, /<f>A2\+1<\/f><v>4<\/v>/)
})
