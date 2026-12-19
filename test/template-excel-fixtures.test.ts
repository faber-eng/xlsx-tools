import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { strFromU8, unzipSync } from 'fflate'
import { openTemplate, openWorkbook } from '../index'
import { collect } from './support/build-template'

const FOLDER = path.join(__dirname, 'fixtures', 'template')
const COUNT = 4

interface Filled {
    buffer: Buffer
    files: Record<string, string>
}

async function fillFixture(name: string, openOptions: Parameters<typeof openTemplate>[1] = {}, objects?: Record<string, unknown>[]): Promise<Filled> {
    const template = await openTemplate(fs.readFileSync(path.join(FOLDER, `${name}.xlsx`)), openOptions)
    const sink = collect()
    const writer = template.createWriter(sink.stream, { values: { customer: 'Acme' } })
    let rows = objects
    if (rows === undefined) {
        rows = []
        for (let index = 1; index <= COUNT; index++) rows.push({ date: 45000 + index, item: `item${index}`, qty: index, price: 2.5 })
    }
    await writer.writeObjects(rows)
    await writer.end()
    await template.close()
    const buffer = sink.buffer()
    const files: Record<string, string> = {}
    for (const [part, bytes] of Object.entries(unzipSync(buffer))) files[part] = strFromU8(bytes)
    return { buffer, files }
}

function chartParts(filled: Filled): string[] {
    return Object.keys(filled.files).filter(part => /^xl\/charts\/chart\d+\.xml$/.test(part)).sort()
}

async function assertNoCachedResults(filled: Filled): Promise<void> {
    for (const [part, text] of Object.entries(filled.files)) {
        if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(part)) continue
        assert.ok(!/<\/f><v>/.test(text), `${part} has a cached result after a formula`)
        assert.ok(!/<c [^>]*\bt="(str|b|e|n)"[^>]*><f/.test(text), `${part} has a cached value type on a formula cell`)
    }
    const workbook = await openWorkbook(filled.buffer)
    const names = workbook.sheets
    for (let sheet = 0; sheet < names.length; sheet++) {
        const plain = await workbook.rows(sheet).toArray() as { values: unknown[] }[]
        const withFormulas = await workbook.rows(sheet, { formulas: true }).toArray() as { values: unknown[] }[]
        let formulas = 0
        for (let row = 0; row < withFormulas.length; row++) {
            for (let column = 0; column < withFormulas[row].values.length; column++) {
                const value = withFormulas[row].values[column]
                if (typeof value !== 'object' || value === null || !('formula' in value)) continue
                formulas++
                assert.equal((value as unknown as { result: unknown }).result, null)
                assert.equal(plain[row].values[column] ?? null, null)
            }
        }
        if (sheet === 0) assert.ok(formulas > 0)
    }
}

function formulasOf(filled: Filled, part: string): Record<string, string> {
    const found: Record<string, string> = {}
    const pattern = /<c r="([A-Z]+\d+)"[^>]*><f>([^<]*)<\/f>/g
    let match: RegExpExecArray | null
    while ((match = pattern.exec(filled.files[part])) !== null) found[match[1]] = match[2]
    return found
}

test('basic (saved by Excel): formulas, hidden name, names, conditional format and a one-row chart series', async () => {
    const filled = await fillFixture('basic')
    const sheet = formulasOf(filled, 'xl/worksheets/sheet1.xml')
    assert.equal(sheet.B2, 'SUM(_fill_1)')
    assert.equal(sheet.E5, 'IFERROR(C5*D5,0)')
    assert.equal(sheet.E8, 'IFERROR(C8*D8,0)')
    assert.equal(sheet.C9, 'IFERROR(SUM(C5:C8),0)')
    assert.equal(sheet.E9, 'SUM(E5:E8)')
    assert.equal(sheet.F9, 'E9*2')
    assert.equal(sheet.B11, 'E9+1')
    const summary = formulasOf(filled, 'xl/worksheets/sheet2.xml')
    assert.deepEqual(summary, { A1: "'Sales Data'!E9", A2: "SUM('Sales Data'!E:E)", A3: 'GrandTotal' })
    const workbook = filled.files['xl/workbook.xml']
    assert.ok(workbook.includes(`<definedName name="GrandTotal">'Sales Data'!$E$9</definedName>`))
    assert.ok(workbook.includes(`<definedName name="_fill_1" hidden="1">'Sales Data'!$E$5:$E$8</definedName>`))
    assert.ok(filled.files['xl/worksheets/sheet1.xml'].includes('<conditionalFormatting sqref="C5:C8">'))
    const charts = chartParts(filled)
    assert.equal(charts.length, 1)
    assert.ok(filled.files[charts[0]].includes(`<c:f>'Sales Data'!$C$5:$C$8</c:f>`))
    assert.ok(filled.files[charts[0]].includes(`<c:f>'Sales Data'!$C$4</c:f>`))
    assert.ok(!/numCache|strCache/.test(filled.files[charts[0]]))
    await assertNoCachedResults(filled)
})

test('basic: the values of the single cells and the rows are written', async () => {
    const filled = await fillFixture('basic')
    const workbook = await openWorkbook(filled.buffer)
    const rows = await workbook.rows(0).toArray() as { number: number, values: unknown[] }[]
    const row = (number: number) => rows.find(candidate => candidate.number === number)!.values
    assert.equal(row(2)[3], 'Acme')
    assert.deepEqual(row(8).slice(1, 4), ['item4', 4, 2.5])
    assert.equal(row(9)[0], 'Total')
    assert.equal(row(11)[0], 'Note below')
})

test('table (saved by Excel): the table grows, a name that differs in case still matches a column, structured references stay', async () => {
    const filled = await fillFixture('table', { area: { table: 'Sales' } })
    const table = filled.files['xl/tables/table1.xml']
    assert.ok(table.includes('ref="A4:E9"'))
    assert.ok(table.includes('<autoFilter ref="A4:E8"'))
    const sheet = formulasOf(filled, 'xl/worksheets/sheet1.xml')
    assert.equal(sheet.E5, 'Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]')
    assert.equal(sheet.E8, 'Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]')
    assert.equal(sheet.C9, 'SUBTOTAL(109,Sales[Qty])')
    assert.equal(sheet.E9, 'SUBTOTAL(109,Sales[Amount])')
    assert.equal(sheet.B2, 'SUM(Sales[Amount])')
    assert.equal(sheet.B12, 'Sales[[#Totals],[Amount]]+1')
    assert.deepEqual(formulasOf(filled, 'xl/worksheets/sheet2.xml'), { A1: 'SUM(Sales[Amount])', A2: "SUM('Sales Data'!E:E)", A3: 'ROWS(Sales[Amount])' })
    const workbook = await openWorkbook(filled.buffer)
    const rows = await workbook.rows(0).toArray() as { number: number, values: unknown[] }[]
    assert.deepEqual(rows.find(candidate => candidate.number === 8)!.values.slice(1, 4), ['item4', 4, 2.5])
    await assertNoCachedResults(filled)
})

test('chart (saved by Excel): a single cell in the data of a series grows, the cache goes', async () => {
    const filled = await fillFixture('chart')
    const charts = chartParts(filled)
    assert.equal(charts.length, 3)
    const references: string[] = []
    for (const part of charts) {
        const text = filled.files[part]
        assert.ok(!/numCache|strCache/.test(text), part)
        const pattern = /<c:f>([^<]*)<\/c:f>/g
        let match: RegExpExecArray | null
        while ((match = pattern.exec(text)) !== null) references.push(match[1])
    }
    references.sort()
    assert.deepEqual(references, [
        "'Sales Data'!$B$5:$B$8", "'Sales Data'!$C$4", "'Sales Data'!$C$5:$C$8", "'Sales Data'!$E$4", "'Sales Data'!$E$5:$E$8", "'Sales Data'!$E$5:$E$8"
    ])
    assert.deepEqual(formulasOf(filled, 'xl/worksheets/sheet2.xml'), { B1: "SUM('Sales Data'!C5:C8)", B2: "'Sales Data'!E9" })
    await assertNoCachedResults(filled)
})

test('cfdv (saved by Excel): conditional formats and validations follow the rows', async () => {
    const filled = await fillFixture('cfdv')
    const sheet = filled.files['xl/worksheets/sheet1.xml']
    assert.ok(sheet.includes('<conditionalFormatting sqref="A5:E8">'))
    assert.ok(sheet.includes('<conditionalFormatting sqref="E5:E8">'))
    assert.ok(sheet.includes('<formula>$C5&gt;$C$9</formula>'))
    assert.ok(sheet.includes('<dataValidations count="2">'))
    assert.ok(sheet.includes('sqref="C5:C8"'))
    assert.ok(sheet.includes('sqref="B5:B8"'))
    assert.ok(sheet.includes('<formula1>$H$11:$H$13</formula1>'))
    assert.ok(sheet.includes('<c r="H11" t="s">'))
    await assertNoCachedResults(filled)
})

test('names (saved by Excel): names and hidden names point at the new rows, a sheet name keeps its scope', async () => {
    const filled = await fillFixture('names')
    const workbook = filled.files['xl/workbook.xml']
    assert.ok(workbook.includes(`<definedName name="Amounts">'Sales Data'!$E$5:$E$8</definedName>`))
    assert.ok(workbook.includes(`<definedName name="FirstRow">'Sales Data'!$A$5:$E$8</definedName>`))
    assert.ok(workbook.includes(`<definedName name="GrandTotal">'Sales Data'!$E$9</definedName>`))
    assert.ok(workbook.includes(`<definedName name="Header">'Sales Data'!$A$4:$E$4</definedName>`))
    assert.ok(workbook.includes(`<definedName name="LocalTotal" localSheetId="0">'Sales Data'!$E$9</definedName>`))
    assert.ok(!workbook.includes('_fill_'))
    const sheet = formulasOf(filled, 'xl/worksheets/sheet1.xml')
    assert.equal(sheet.B2, 'SUM(Amounts)')
    assert.equal(sheet.B11, 'AVERAGE(Amounts)+LocalTotal*0')
    assert.deepEqual(formulasOf(filled, 'xl/worksheets/sheet2.xml'), { A1: 'GrandTotal', A2: 'SUM(Amounts)', A3: 'ROWS(FirstRow)' })
    await assertNoCachedResults(filled)
})

test('the Excel templates fill with zero rows and with one row, and no cached result stays', async () => {
    for (const name of ['basic', 'chart', 'cfdv', 'names']) {
        for (const count of [0, 1]) {
            const rows: Record<string, unknown>[] = count === 0 ? [] : [{ date: 45001, item: 'a', qty: 1, price: 2.5 }]
            await assertNoCachedResults(await fillFixture(name, {}, rows))
        }
    }
})
