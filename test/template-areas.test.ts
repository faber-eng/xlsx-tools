import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { strFromU8, unzipSync } from 'fflate'
import { openTemplate, openWorkbook, TemplateError, XlsxReadError } from '../index'
import { HiddenNames, PlanSet } from '../src/template-plan-set'
import { buildPackage, collect, CT, inline, MAIN_NS, rels, REL_NS } from './support/build-template'
import { assertPackageStrict } from './support/strict-xml'

interface SheetSpec {
    name: string
    rows: string
    tail?: string
}

function num(reference: string, value: number): string {
    return `<c r="${reference}"><v>${value}</v></c>`
}

function formulaCell(reference: string, text: string): string {
    return `<c r="${reference}"><f>${text}</f></c>`
}

function workbookOf(sheets: SheetSpec[], options: { names?: string, extraParts?: Record<string, string>, extraOverrides?: Record<string, string>, sheetRels?: Record<number, string> } = {}): Buffer {
    const parts: Record<string, string> = {}
    const overrides: Record<string, string> = { ...options.extraOverrides }
    let sheetTags = ''
    let relationships = ''
    for (let index = 0; index < sheets.length; index++) {
        const id = index + 1
        sheetTags += `<sheet name="${sheets[index].name}" sheetId="${id}" r:id="rId${id}"/>`
        relationships += `<Relationship Id="rId${id}" Type="${REL_NS}/worksheet" Target="worksheets/sheet${id}.xml"/>`
        parts[`xl/worksheets/sheet${id}.xml`] = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheetData>${sheets[index].rows}</sheetData>${sheets[index].tail ?? ''}</worksheet>`
        overrides[`xl/worksheets/sheet${id}.xml`] = `${CT}.spreadsheetml.worksheet+xml`
        const sheetRels = options.sheetRels?.[index]
        if (sheetRels !== undefined) parts[`xl/worksheets/_rels/sheet${id}.xml.rels`] = rels(sheetRels)
    }
    const names = options.names === undefined ? '' : `<definedNames>${options.names}</definedNames>`
    parts['xl/workbook.xml'] = `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets>${sheetTags}</sheets>${names}<calcPr calcId="191029"/></workbook>`
    parts['xl/_rels/workbook.xml.rels'] = rels(relationships)
    Object.assign(parts, options.extraParts)
    return buildPackage({ parts, overrides })
}

async function run(source: Buffer, fills: (writer: ReturnType<Awaited<ReturnType<typeof openTemplate>>['createWriter']>) => Promise<void>, values?: Record<string, unknown>, openOptions: Parameters<typeof openTemplate>[1] = {}) {
    const template = await openTemplate(source, openOptions)
    const sink = collect()
    const writer = template.createWriter(sink.stream, { values })
    await fills(writer)
    const result = await writer.end()
    await template.close()
    assertPackageStrict(sink.buffer())
    const files: Record<string, string> = {}
    for (const [name, bytes] of Object.entries(unzipSync(sink.buffer()))) files[name] = strFromU8(bytes)
    return { files, result, buffer: sink.buffer() }
}

type Plain = { number: number, values: unknown[] }

async function rowsOf(buffer: Buffer, sheet = 0): Promise<Plain[]> {
    const workbook = await openWorkbook(buffer)
    return await workbook.rows(sheet, { formulas: true }).toArray() as never
}

function at(rows: Plain[], number: number): unknown[] {
    const row = rows.find(candidate => candidate.number === number)
    assert.ok(row, `row ${number}`)
    return row.values
}

function formulaOf(value: unknown): string | undefined {
    return (value as { formula?: string }).formula
}

const SINGLES_AND_AREA = workbookOf([{
    name: 'Data',
    rows: `<row r="2">${inline('A2', '{{customer}}')}${inline('B2', '{{number}}')}</row>`
        + `<row r="4">${inline('A4', 'Item')}${inline('B4', 'Price')}</row>`
        + `<row r="5">${inline('A5', '{{item}}')}${inline('B5', '{{price}}')}${inline('C5', '{{price}}')}</row>`
        + `<row r="6">${inline('A6', 'Total')}${formulaCell('B6', 'SUM(B5:B5)')}</row>`
}])

test('a key in values is a single value, the other plain row is the default area', async () => {
    const template = await openTemplate(SINGLES_AND_AREA)
    assert.deepEqual(template.areas, [])
    await template.close()
    const out = await run(SINGLES_AND_AREA, async writer => {
        await writer.writeObjects([{ item: 'a', price: 1 }, { item: 'b', price: 2 }])
    }, { customer: 'PT Maju', number: 'INV-1' })
    const rows = await rowsOf(out.buffer)
    assert.deepEqual(at(rows, 2).slice(0, 2), ['PT Maju', 'INV-1'])
    assert.deepEqual(at(rows, 6).slice(0, 3), ['b', 2, 2])
    assert.equal(formulaOf(at(rows, 7)[1]), 'SUM(B5:B6)')
    assert.equal(out.result.areas[0].name, 'default')
})

test('a plain key that is not in values in two rows is BAD_AREA and the message names the rows and sheets', async () => {
    const source = workbookOf([{ name: 'Data', rows: `<row r="2">${inline('A2', '{{customer}}')}</row><row r="5">${inline('A5', '{{item}}')}</row>` }, { name: 'Other', rows: `<row r="1">${inline('A1', '{{x}}')}</row>` }])
    const template = await openTemplate(source)
    assert.throws(() => template.createWriter(collect().stream), (error: TemplateError) => {
        assert.equal(error.code, 'BAD_AREA')
        assert.ok(error.message.includes('sheet "Data" row 2'))
        assert.ok(error.message.includes('sheet "Data" row 5'))
        assert.ok(error.message.includes('sheet "Other" row 1'))
        assert.ok(error.message.includes('{{area.key}}') && error.message.includes('values'))
        return true
    })
    assert.doesNotThrow(() => template.createWriter(collect().stream, { values: { customer: 'x', x: 1 } }))
    await template.close()
})

test('the row with the most markers is not chosen', async () => {
    const source = workbookOf([{ name: 'Data', rows: `<row r="2">${inline('A2', '{{a}}')}${inline('B2', '{{b}}')}${inline('C2', '{{c}}')}</row><row r="5">${inline('A5', '{{d}}')}</row>` }])
    const template = await openTemplate(source)
    assert.throws(() => template.createWriter(collect().stream), (error: TemplateError) => error.code === 'BAD_AREA')
    const writer = template.createWriter(collect().stream, { values: { a: 1, b: 2, c: 3 } })
    await writer.writeObjects([{ d: 1 }])
    await writer.end()
    await template.close()
})

test('markers with an area name make several areas, and one key can fill several columns', async () => {
    const source = workbookOf([{
        name: 'Data',
        rows: `<row r="3">${inline('A3', '{{sales.date}}')}${inline('B3', '{{sales.amount}}')}${inline('C3', '{{sales.date}}')}</row>`
            + `<row r="4">${inline('A4', 'Sales total')}${formulaCell('B4', 'SUM(B3:B3)')}</row>`
            + `<row r="8">${inline('A8', '{{costs.name}}')}${inline('B8', '{{costs.amount}}')}</row>`
            + `<row r="9">${inline('A9', 'Costs total')}${formulaCell('B9', 'SUM(B8:B8)')}</row>`
    }])
    const template = await openTemplate(source)
    assert.deepEqual(template.areas.map(area => [area.name, area.row, area.keys]), [['sales', 3, ['date', 'amount']], ['costs', 8, ['name', 'amount']]])
    await template.close()
    const out = await run(source, async writer => {
        assert.deepEqual(writer.areaNames, ['sales', 'costs'])
        await writer.area('sales').writeObjects([{ date: 'd1', amount: 1 }, { date: 'd2', amount: 2 }, { date: 'd3', amount: 3 }])
        await writer.area('costs').writeObjects([{ name: 'x', amount: 10 }, { name: 'y', amount: 20 }])
    })
    const rows = await rowsOf(out.buffer)
    assert.deepEqual(at(rows, 5).slice(0, 3), ['d3', 3, 'd3'])
    assert.equal(formulaOf(at(rows, 6)[1]), 'SUM(B3:B5)')
    assert.deepEqual(at(rows, 10).slice(0, 2), ['x', 10])
    assert.deepEqual(at(rows, 11).slice(0, 2), ['y', 20])
    assert.equal(formulaOf(at(rows, 12)[1]), 'SUM(B10:B11)')
    assert.deepEqual(out.result.areas, [
        { name: 'sales', sheet: 'Data', rows: 3, firstRow: 3, lastRow: 5 },
        { name: 'costs', sheet: 'Data', rows: 2, firstRow: 10, lastRow: 11 }
    ])
})

test('areas that share a row, a name in two rows or a value in an area row are BAD_AREA', async () => {
    const side = workbookOf([{ name: 'Data', rows: `<row r="3">${inline('A3', '{{a.x}}')}${inline('B3', '{{b.y}}')}</row>` }])
    const template = await openTemplate(side)
    assert.deepEqual(template.areas, [])
    assert.throws(() => template.createWriter(collect().stream), (error: TemplateError) => error.code === 'BAD_AREA' && error.message.includes('side by side'))
    await template.close()
    const spread = workbookOf([{ name: 'Data', rows: `<row r="3">${inline('A3', '{{a.x}}')}</row><row r="6">${inline('A6', '{{a.y}}')}</row>` }])
    const second = await openTemplate(spread)
    assert.throws(() => second.createWriter(collect().stream), (error: TemplateError) => error.code === 'BAD_AREA' && error.message.includes('more than one row'))
    await second.close()
    const mixed = workbookOf([{ name: 'Data', rows: `<row r="3">${inline('A3', '{{a.x}}')}${inline('B3', '{{customer}}')}</row>` }])
    const third = await openTemplate(mixed)
    assert.throws(() => third.createWriter(collect().stream, { values: { customer: 'x' } }), (error: TemplateError) => error.code === 'BAD_AREA' && error.message.includes('single value'))
    await third.close()
})

const TWO_AREAS = workbookOf([{
    name: 'Data',
    rows: `<row r="2">${inline('A2', '{{a.v}}')}</row><row r="3">${formulaCell('A3', 'SUM(A2:A2)')}</row>`
        + `<row r="5">${inline('A5', '{{b.v}}')}</row><row r="6">${formulaCell('A6', 'SUM(A5:A5)+A3')}</row>`
}])

test('writing to an earlier area after a later one is AREA_ORDER', async () => {
    const template = await openTemplate(TWO_AREAS)
    const sink = collect()
    const writer = template.createWriter(sink.stream)
    await writer.area('b').writeObjects([{ v: 1 }])
    await assert.rejects(writer.area('a').writeObjects([{ v: 1 }]), (error: TemplateError) => error.code === 'AREA_ORDER' && error.message.includes('order of the sheets'))
    await template.close()
})

test('an area that gets no rows has one empty template row, and the other area shifts', async () => {
    const out = await run(TWO_AREAS, async writer => {
        await writer.area('b').writeObjects([{ v: 1 }, { v: 2 }])
    })
    const rows = await rowsOf(out.buffer)
    assert.equal(formulaOf(at(rows, 3)[0]), 'SUM(A2:A2)')
    assert.equal(at(rows, 5)[0], 1)
    assert.equal(at(rows, 6)[0], 2)
    assert.equal(formulaOf(at(rows, 7)[0]), 'SUM(A5:A6)+A3')
    assert.deepEqual(out.result.areas.map(area => area.rows), [0, 2])
})

test('a template row formula of a later area with relative references to its own row is not refused', async () => {
    const source = workbookOf([{
        name: 'Data',
        rows: `<row r="5">${inline('A5', '{{a.v}}')}</row><row r="6">${formulaCell('A6', 'SUM(A5:A5)')}</row>`
            + `<row r="10">${inline('A10', '{{b.v}}')}${formulaCell('B10', 'A10*2')}${formulaCell('C10', 'A10/$A$11')}</row><row r="11">${formulaCell('A11', 'SUM(A10:A10)')}</row>`
    }])
    const out = await run(source, async writer => {
        await writer.area('a').writeObjects([{ v: 1 }, { v: 2 }, { v: 3 }])
        await writer.area('b').writeObjects([{ v: 4 }, { v: 5 }])
    })
    const sheet = out.files['xl/worksheets/sheet1.xml']
    assert.ok(sheet.includes('<f>A12*2</f>'))
    assert.ok(sheet.includes('<f>A13*2</f>'))
    assert.ok(sheet.includes('<f>A13/_fill_1</f>'))
    assert.ok(out.files['xl/workbook.xml'].includes(`<definedName name="_fill_1" hidden="1">'Data'!$A$14</definedName>`))
})

test('the writer of one area throws for a template with two areas, and for an unknown name', async () => {
    const template = await openTemplate(TWO_AREAS)
    const writer = template.createWriter(collect().stream)
    assert.throws(() => writer.area('c'), (error: TemplateError) => error.code === 'NO_AREA' && error.message.includes('a, b'))
    await assert.rejects(writer.writeObjects([{ v: 1 }]), (error: TemplateError) => error.code === 'BAD_AREA' && error.message.includes('writer.area(name)'))
    await template.close()
})

test('areas on two sheets are filled in the order of the sheets, and totals on the first sheet use hidden names', async () => {
    const source = workbookOf([
        { name: 'Items', rows: `<row r="1">${formulaCell('A1', 'SUM(Payments!B3:B3)')}${formulaCell('B1', 'SUM(A3:A3)')}</row><row r="3">${inline('A3', '{{items.n}}')}</row>` },
        { name: 'Payments', rows: `<row r="3">${inline('A3', '{{pay.d}}')}${inline('B3', '{{pay.amount}}')}</row><row r="4">${formulaCell('B4', 'SUM(B3:B3)')}</row>` }
    ])
    const out = await run(source, async writer => {
        await writer.area('items').writeObjects([{ n: 1 }, { n: 2 }, { n: 3 }])
        await writer.area('pay').writeObjects([{ d: 'a', amount: 5 }, { d: 'b', amount: 6 }])
    })
    const sheet1 = out.files['xl/worksheets/sheet1.xml']
    assert.ok(sheet1.includes('<f>SUM(_fill_1)</f>'))
    assert.ok(sheet1.includes('<f>SUM(_fill_2)</f>'))
    assert.ok(out.files['xl/workbook.xml'].includes(`<definedName name="_fill_1" hidden="1">Payments!$B$3:$B$4</definedName>`))
    assert.ok(out.files['xl/workbook.xml'].includes(`<definedName name="_fill_2" hidden="1">'Items'!$A$3:$A$5</definedName>`))
    assert.ok(out.files['xl/worksheets/sheet2.xml'].includes('SUM(B3:B4)'))
    assert.ok(out.files['xl/workbook.xml'].indexOf('definedNames') < out.files['xl/workbook.xml'].indexOf('<calcPr'))
})

const HEAD_TOTAL = workbookOf([{
    name: 'Data',
    rows: `<row r="1">${formulaCell('B1', 'SUM(B5:B5)')}${formulaCell('C1', 'SUM(B5:B5)*2')}${formulaCell('D1', 'B6+1')}${formulaCell('E1', 'B2')}</row>`
        + `<row r="2">${num('B2', 7)}</row>`
        + `<row r="5">${inline('A5', '{{item}}')}${inline('B5', '{{price}}')}${formulaCell('C5', 'B5/$B$6')}</row>`
        + `<row r="6">${inline('A6', 'Total')}${formulaCell('B6', 'SUM(B5:B5)')}</row>`
}])

test('a total above the area is written with a hidden name, and equal references share a name', async () => {
    const out = await run(HEAD_TOTAL, async writer => {
        await writer.writeObjects([{ item: 'a', price: 1 }, { item: 'b', price: 2 }, { item: 'c', price: 3 }])
    })
    const sheet = out.files['xl/worksheets/sheet1.xml']
    assert.ok(sheet.includes('<c r="B1"><f>SUM(_fill_1)</f></c>'))
    assert.ok(sheet.includes('<c r="C1"><f>SUM(_fill_1)*2</f></c>'))
    assert.ok(sheet.includes('<c r="D1"><f>_fill_2+1</f></c>'))
    assert.ok(sheet.includes('<c r="E1"><f>B2</f></c>'))
    const workbook = out.files['xl/workbook.xml']
    assert.ok(workbook.includes(`<definedNames><definedName name="_fill_1" hidden="1">'Data'!$B$5:$B$7</definedName><definedName name="_fill_2" hidden="1">'Data'!$B$8</definedName></definedNames><calcPr`))
    assert.ok(sheet.includes('<c r="B8"><f>SUM(B5:B7)</f></c>'))
})

test('a template row formula that refers to a total below uses a hidden name with the absolute reference', async () => {
    const out = await run(HEAD_TOTAL, async writer => {
        await writer.writeObjects([{ item: 'a', price: 1 }, { item: 'b', price: 2 }])
    })
    const sheet = out.files['xl/worksheets/sheet1.xml']
    assert.ok(sheet.includes('<c r="C5" s="0"><f>B5/_fill_2</f></c>'))
    assert.ok(sheet.includes('<c r="C6" s="0"><f>B6/_fill_2</f></c>'))
    assert.ok(out.files['xl/workbook.xml'].includes(`<definedName name="_fill_2" hidden="1">'Data'!$B$7</definedName>`))
})

test('a relative reference to a row below in the template row is refused with a clear message', async () => {
    const source = workbookOf([{ name: 'Data', rows: `<row r="5">${inline('A5', '{{x}}')}${formulaCell('B5', 'A5/A6')}</row><row r="6">${num('A6', 10)}</row>` }])
    await assert.rejects(openTemplate(source), (error: TemplateError) => {
        assert.equal(error.code, 'UNSUPPORTED_FEATURE')
        assert.ok(error.message.includes('cell B5') && error.message.includes('A6') && error.message.includes('$A$6'))
        return true
    })
})

test('a total on a sheet before the sheet of the area is written with the final rows', async () => {
    const source = workbookOf([
        { name: 'Summary', rows: `<row r="1">${formulaCell('A1', 'SUM(Data!B5:B5)')}${formulaCell('B1', 'Data!B6')}</row>` },
        { name: 'Data', rows: `<row r="5">${inline('A5', '{{item}}')}${inline('B5', '{{price}}')}</row><row r="6">${formulaCell('B6', 'SUM(B5:B5)')}</row>` }
    ])
    const out = await run(source, async writer => {
        await writer.writeObjects([{ item: 'a', price: 1 }, { item: 'b', price: 2 }])
    })
    const summary = out.files['xl/worksheets/sheet1.xml']
    assert.ok(summary.includes('<f>SUM(Data!B5:B6)</f>'))
    assert.ok(summary.includes('<f>Data!B7</f>'))
    assert.ok(!out.files['xl/workbook.xml'].includes('_fill_'))
})

test('hidden names do not reuse a number that the template already has', async () => {
    const source = workbookOf([{
        name: 'Data', rows: `<row r="1">${formulaCell('A1', 'SUM(A5:A5)')}</row><row r="5">${inline('A5', '{{x}}')}</row>`
    }], { names: `<definedName name="_fill_7">Data!$A$1</definedName>` })
    const out = await run(source, async writer => {
        await writer.writeObjects([{ x: 1 }, { x: 2 }])
    })
    assert.ok(out.files['xl/worksheets/sheet1.xml'].includes('<f>SUM(_fill_8)</f>'))
    assert.ok(out.files['xl/workbook.xml'].includes('<definedName name="_fill_7">Data!$A$1</definedName><definedName name="_fill_8" hidden="1">'))
})

test('a workbook without defined names gets the element before calcPr', async () => {
    const out = await run(HEAD_TOTAL, async writer => {
        await writer.writeObjects([{ item: 'a', price: 1 }])
    })
    assert.ok(out.files['xl/workbook.xml'].includes('</sheets><definedNames>'))
})

test('the flags of the plans do not leak from one formula to the next', () => {
    const sheets = [{ name: 'Data' }, { name: 'Other' }]
    const set = new PlanSet([{ sheetIndex: 0, row: 5 }], sheets, new HiddenNames(1))
    set.setExtra(0, 2)
    assert.throws(() => set.move('SUM(Data:Other!A1:A9)', 1, 'cell A1 on the sheet "Other"'), (error: TemplateError) => error.code === 'UNSUPPORTED_FEATURE' && error.message.includes('cell A1'))
    assert.equal(set.move('Data!A9', 1, 'cell A2 on the sheet "Other"'), 'Data!A11')
    const long = 'Data!A9+'.repeat(1023) + 'Data!A9'
    assert.throws(() => set.move(long, 1, 'cell A3 on the sheet "Other"'), (error: XlsxReadError) => error.code === 'LIMIT' && error.message.includes('cell A3'))
    assert.equal(set.move('Data!A9', 1, 'cell A4 on the sheet "Other"'), 'Data!A11')
    assert.throws(() => set.move('SUM(Data:Other!A1:A9)', 1, 'cell A5 on the sheet "Other"'), (error: TemplateError) => error.message.includes('cell A5') && !error.message.includes('cell A1'))
})

const EXTERNAL_LINK = {
    extraParts: {
        'xl/externalLinks/externalLink1.xml': `<?xml version="1.0"?><externalLink xmlns="${MAIN_NS}"><externalBook/></externalLink>`
    },
    extraOverrides: { 'xl/externalLinks/externalLink1.xml': `${CT}.spreadsheetml.externalLink+xml` }
}

test('active content is refused by default and copied with allowActiveContent', async () => {
    const rows = `<row r="5">${inline('A5', '{{x}}')}</row>`
    const source = workbookOf([{ name: 'Data', rows }], EXTERNAL_LINK)
    await assert.rejects(openTemplate(source), (error: TemplateError) => error.code === 'ACTIVE_CONTENT' && error.message.includes('externalLink1') && error.message.includes('allowActiveContent'))
    const out = await run(source, async writer => {
        await writer.writeObjects([{ x: 1 }])
    }, undefined, { allowActiveContent: true })
    assert.ok('xl/externalLinks/externalLink1.xml' in out.files)
    const connections = workbookOf([{ name: 'Data', rows }], { extraParts: { 'xl/connections.xml': '<connections/>' }, extraOverrides: { 'xl/connections.xml': `${CT}.spreadsheetml.connections+xml` } })
    await assert.rejects(openTemplate(connections), (error: TemplateError) => error.code === 'ACTIVE_CONTENT')
    const ole = workbookOf([{ name: 'Data', rows }], {
        sheetRels: { 0: `<Relationship Id="rId1" Type="${REL_NS}/oleObject" Target="../embeddings/oleObject1.bin"/>` }
    })
    await assert.rejects(openTemplate(ole), (error: TemplateError) => error.code === 'ACTIVE_CONTENT' && error.message.includes('oleObject'))
})
