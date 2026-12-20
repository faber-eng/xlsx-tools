import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openTemplate, openWorkbook, TemplateError, XlsxReadError } from '../index'
import { buildPackage, collect, CT, fullTemplate, inline, MAIN_NS, rels, REL_NS, simpleTemplate, twoAreaTemplate } from './support/build-template'
import { assertPackageStrict } from './support/strict-xml'

const FULL_OPEN = { area: { sheet: 'Data', cell: 'A5' } } as { area: { sheet: string, cell: string } }

async function fillTemplate(source: Buffer, rows: Record<string, unknown>[], values: Record<string, unknown> | undefined, openOptions: Parameters<typeof openTemplate>[1] = FULL_OPEN) {
    const template = await openTemplate(source, openOptions)
    const sink = collect()
    const writer = template.createWriter(sink.stream, { values })
    await writer.writeObjects(rows)
    await writer.end()
    await template.close()
    const buffer = sink.buffer()
    assertPackageStrict(buffer)
    const files: Record<string, string> = {}
    for (const [name, bytes] of Object.entries(unzipSync(buffer))) files[name] = strFromU8(bytes)
    return { buffer, files }
}

function items(count: number): Record<string, unknown>[] {
    const rows: Record<string, unknown>[] = []
    for (let index = 1; index <= count; index++) rows.push({ date: index, item: `item${index}`, qty: index })
    return rows
}

function edited(source: Buffer, edits: Record<string, [string, string][]>): Buffer {
    const files = unzipSync(source)
    for (const [part, pairs] of Object.entries(edits)) {
        let text = strFromU8(files[part])
        for (const [from, to] of pairs) {
            assert.ok(text.includes(from), `${part} has ${from}`)
            text = text.split(from).join(to)
        }
        files[part] = strToU8(text)
    }
    return Buffer.from(zipSync(files))
}

async function formulaResults(buffer: Buffer, sheet: number): Promise<unknown[]> {
    const workbook = await openWorkbook(buffer)
    const rows = await workbook.rows(sheet, { formulas: true }).toArray() as { values: unknown[] }[]
    const results: unknown[] = []
    for (const row of rows) {
        for (const value of row.values) {
            if (typeof value === 'object' && value !== null && 'formula' in value) results.push((value as unknown as { result: unknown }).result)
        }
    }
    return results
}

const STALE_ROWS = `<row r="1">${inline('A1', 'Report')}</row>`
    + `<row r="2">${inline('A2', 'Customer: {{customer}}')}${inline('C2', '{{customer}}')}<c r="F2" t="str"><f>"x"&amp;"y"</f><v>xy</v></c><c r="G2" t="b"><f>1=1</f><v>1</v></c><c r="H2" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>`
    + `<row r="4">${inline('A4', 'Date')}${inline('B4', 'Item')}${inline('C4', 'Qty')}${inline('D4', 'Double')}</row>`
    + `<row r="5">${inline('A5', '{{date}}')}${inline('B5', '{{item}}')}${inline('C5', '{{qty}}')}<c r="D5"><f>C5*2</f><v>2</v></c></row>`
    + `<row r="6">${inline('A6', 'Total')}<c r="C6"><f>SUM(C5:C5)</f><v>1</v></c><c r="D6" t="str"><f>"s"</f><v>stale</v></c><c r="E6" t="b"><v>1</v></c><c r="F6"><v>3</v></c></row>`

test('formula cells lose the cached value and its type, other cells keep both', async () => {
    const out = await fillTemplate(fullTemplate({ sheet1Rows: STALE_ROWS }), items(3), { customer: 'x' })
    const sheet = out.files['xl/worksheets/sheet1.xml']
    assert.ok(sheet.includes('<c r="F2"><f>&quot;x&quot;&amp;&quot;y&quot;</f></c>'))
    assert.ok(sheet.includes('<c r="G2"><f>1=1</f></c>'))
    assert.ok(sheet.includes('<c r="H2"><f>1/0</f></c>'))
    assert.ok(sheet.includes('<c r="D8"><f>&quot;s&quot;</f></c>'))
    assert.ok(sheet.includes('<c r="C8"><f>SUM(C5:C7)</f></c>'))
    assert.ok(sheet.includes('<c r="E8" t="b"><v>1</v></c>'))
    assert.ok(sheet.includes('<c r="F8"><v>3</v></c>'))
    assert.ok(!sheet.includes('stale'))
    for (const result of await formulaResults(out.buffer, 0)) assert.equal(result, null)
})

test('a formula cell in the area row is written without a cached value', async () => {
    const out = await fillTemplate(fullTemplate({ sheet1Rows: STALE_ROWS }), items(2), { customer: 'x' })
    const sheet = out.files['xl/worksheets/sheet1.xml']
    assert.ok(sheet.includes('<f>C6*2</f></c>'))
    assert.ok(!sheet.includes('<f>C6*2</f><v>'))
})

const FORMULA_SHEET2 = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1"><c r="A1"><f>SUM(Data!B:B)</f><v>9</v></c><c r="B1" t="str"><f>"k"</f><v>old</v></c><c r="C1"><v>5</v></c></row></sheetData></worksheet>`

for (const count of [0, 1, 3]) {
    test(`a sheet with formulas is rewritten on every fill (${count} rows), the cached results go`, async () => {
        const out = await fillTemplate(fullTemplate({ sheet2: FORMULA_SHEET2 }), items(count), { customer: 'x' })
        const sheet = out.files['xl/worksheets/sheet2.xml']
        assert.ok(sheet.includes('<c r="A1"><f>SUM(Data!B:B)</f></c>'), sheet)
        assert.ok(sheet.includes('<c r="B1"><f>&quot;k&quot;</f></c>'))
        assert.ok(sheet.includes('<c r="C1"><v>5</v></c>'))
        assert.ok(!sheet.includes('<v>9</v>'))
        for (const result of await formulaResults(out.buffer, 1)) assert.equal(result, null)
    })
}

test('a sheet without formulas is still copied as it is', async () => {
    const plain = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1"><c r="A1"><v>5</v></c></row></sheetData></worksheet>`
    const source = fullTemplate({ sheet2: plain })
    const out = await fillTemplate(source, items(1), { customer: 'x' })
    assert.equal(out.files['xl/worksheets/sheet2.xml'], plain)
})

const CACHE_CHART = `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart>`
    + `<c:ser><c:tx><c:strRef><c:f>Data!$C$4</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Qty</c:v></c:pt></c:strCache></c:strRef></c:tx>`
    + `<c:cat><c:strRef><c:f>Data!$B$5</c:f><c:strCache><c:ptCount val="1"/></c:strCache></c:strRef></c:cat>`
    + `<c:val><c:numRef><c:f>Data!$C$5</c:f><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>`
    + `<c:ser><c:val><c:numRef><c:f>Data!$C$1:$C$3</c:f><c:numCache><c:ptCount val="1"/></c:numCache></c:numRef></c:val></c:ser>`
    + `<c:ser><c:val><c:numLit><c:ptCount val="1"/></c:numLit></c:val></c:ser>`
    + `<c:ser><c:val><c:numRef><c:f>Summary!$A$1</c:f><c:numCache><c:ptCount val="1"/></c:numCache></c:numRef></c:val></c:ser>`
    + `</c:barChart></c:plotArea></c:chart></c:chartSpace>`

for (const count of [1, 3]) {
    test(`a chart series that reads an area sheet loses its cache, also when the range does not move (${count} rows)`, async () => {
        const out = await fillTemplate(fullTemplate({ extraParts: { 'xl/charts/chart1.xml': CACHE_CHART } }), items(count), { customer: 'x' })
        const chart = out.files['xl/charts/chart1.xml']
        assert.ok(chart.includes('<c:f>Data!$C$1:$C$3</c:f></c:numRef>'), chart)
        assert.ok(chart.includes('<c:f>Data!$C$4</c:f></c:strRef>'))
        assert.ok(chart.includes('<c:numLit><c:ptCount val="1"/></c:numLit>'))
        assert.ok(chart.includes('<c:f>Summary!$A$1</c:f><c:numCache>'))
        assert.equal(chart.split('Data!').length - 1, 4)
        assert.equal(chart.split('numCache').length - 1, 2)
        assert.ok(!chart.includes('strCache'))
    })
}

test('in the data of a series a single cell on the area row grows, the name of the series does not', async () => {
    const out = await fillTemplate(fullTemplate({ extraParts: { 'xl/charts/chart1.xml': CACHE_CHART.replace('<c:f>Data!$C$4</c:f>', '<c:f>Data!$C$5</c:f>') } }), items(4), { customer: 'x' })
    const chart = out.files['xl/charts/chart1.xml']
    assert.ok(chart.includes('<c:tx><c:strRef><c:f>Data!$C$5</c:f></c:strRef></c:tx>'))
    assert.ok(chart.includes('<c:cat><c:strRef><c:f>Data!$B$5:$B$8</c:f></c:strRef></c:cat>'))
    assert.ok(chart.includes('<c:val><c:numRef><c:f>Data!$C$5:$C$8</c:f></c:numRef></c:val>'))
})

test('a series of x and y values and of bubble sizes grows too', async () => {
    const scatter = `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:bubbleChart><c:ser>`
        + `<c:xVal><c:numRef><c:f>Data!$A$5</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>Data!$C$5</c:f></c:numRef></c:yVal><c:bubbleSize><c:numRef><c:f>Data!$C$5</c:f></c:numRef></c:bubbleSize>`
        + `</c:ser></c:bubbleChart></c:plotArea></c:chart></c:chartSpace>`
    const out = await fillTemplate(fullTemplate({ extraParts: { 'xl/charts/chart1.xml': scatter } }), items(3), { customer: 'x' })
    const chart = out.files['xl/charts/chart1.xml']
    assert.ok(chart.includes('<c:f>Data!$A$5:$A$7</c:f>'))
    assert.equal(chart.split('Data!$C$5:$C$7').length - 1, 2)
})

test('a defined name and a cell formula keep the single cell rule', async () => {
    const sheet2 = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1"><c r="A1"><f>SUM(Data!C5)</f></c><c r="B1"><f>SUM(Data!C5:C5)</f></c></row></sheetData></worksheet>`
    const names = '<definedName name="One">Data!$C$5</definedName><definedName name="Many">Data!$C$5:$C$5</definedName>'
    const out = await fillTemplate(fullTemplate({ sheet2, workbookNames: names }), items(3), { customer: 'x' })
    assert.ok(out.files['xl/worksheets/sheet2.xml'].includes('<f>SUM(Data!C5)</f>'))
    assert.ok(out.files['xl/worksheets/sheet2.xml'].includes('<f>SUM(Data!C5:C7)</f>'))
    assert.ok(out.files['xl/workbook.xml'].includes('<definedName name="One">Data!$C$5</definedName>'))
    assert.ok(out.files['xl/workbook.xml'].includes('<definedName name="Many">Data!$C$5:$C$7</definedName>'))
})

test('an open writer fails with CLOSED after template.close(), and keeps the reason', async () => {
    const template = await openTemplate(await simpleTemplate())
    const sink = collect()
    const writer = template.createWriter(sink.stream)
    await writer.writeObjects([{ date: 1, item: 'a', qty: 1 }])
    await template.close()
    await assert.rejects(writer.writeObjects([{ date: 2, item: 'b', qty: 2 }]), (error: XlsxReadError) => error instanceof XlsxReadError && error.code === 'CLOSED' && error.message.includes('template is closed'))
    await assert.rejects(writer.end(), (error: XlsxReadError) => error.code === 'CLOSED')
})

test('a writer that was aborted or ended fails with CLOSED', async () => {
    const template = await openTemplate(await simpleTemplate())
    const first = template.createWriter(collect().stream)
    await first.writeObjects([{ date: 1, item: 'a', qty: 1 }])
    await first.abort(new Error('stop now'))
    await assert.rejects(first.writeObjects([{ date: 2 }]), (error: XlsxReadError) => error.code === 'CLOSED' && error.message.includes('stop now'))
    const second = template.createWriter(collect().stream)
    await second.writeObjects([{ date: 1, item: 'a', qty: 1 }])
    await second.end()
    await assert.rejects(second.writeObjects([{ date: 2 }]), (error: XlsxReadError) => error.code === 'CLOSED')
    await template.close()
})

function arrayAreaTemplate(): Buffer {
    const rows = `<row r="5">${inline('A5', '{{sales.item}}')}</row>`
        + `<row r="10">${inline('A10', '{{note}}')}<c r="C10"><f t="array" ref="C10:C11">1</f></c></row>`
    return buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml` },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>${rows}</sheetData></worksheet>`
        }
    })
}

test('a rule failure of the plan leaves an existing output file untouched', async () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'template-keep-'))
    const target = path.join(folder, 'out.xlsx')
    fs.writeFileSync(target, 'old report')
    try {
        const template = await openTemplate(arrayAreaTemplate())
        const writer = template.createWriter(target)
        await assert.rejects(writer.area('sales').writeObjects([{ item: 'a' }]), (error: TemplateError) => error.code === 'UNSUPPORTED_FEATURE')
        assert.equal(fs.readFileSync(target, 'utf8'), 'old report')
        await template.close()
    } finally {
        fs.rmSync(folder, { recursive: true, force: true })
    }
})

test('the file is made at the first write, and a good fill replaces the old file', async () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'template-new-'))
    const target = path.join(folder, 'out.xlsx')
    fs.writeFileSync(target, 'old report')
    try {
        const template = await openTemplate(await simpleTemplate())
        const writer = template.createWriter(target)
        assert.equal(fs.readFileSync(target, 'utf8'), 'old report')
        await writer.writeObjects(items(2))
        await writer.end()
        await template.close()
        assert.ok(fs.readFileSync(target).subarray(0, 2).toString() === 'PK')
    } finally {
        fs.rmSync(folder, { recursive: true, force: true })
    }
})

test('markers lists every {{key}} cell and does not depend on the values', async () => {
    const template = await openTemplate(twoAreaTemplate())
    const markers = template.markers
    assert.deepEqual(markers.map(marker => `${marker.sheet}!${marker.cell}=${marker.key}|${marker.area}`), [
        'Data!A5=sales.item|sales', 'Data!B5=sales.amount|sales', 'Data!A10=costs.item|costs', 'Data!B10=costs.amount|costs'
    ])
    markers[0].key = 'changed'
    assert.equal(template.markers[0].key, 'sales.item')
    await template.close()
    const plain = await openTemplate(fullTemplate(), FULL_OPEN)
    const keys = plain.markers.map(marker => marker.key)
    assert.ok(keys.includes('customer') && keys.includes('date'))
    assert.ok(plain.markers.every(marker => marker.area === null))
    await plain.close()
})

test('markers of a template whose areas depend on the values are listed while areas is empty', async () => {
    const rows = `<row r="2">${inline('A2', '{{customer}}')}</row><row r="5">${inline('A5', '{{item}}')}${inline('B5', '{{qty}}')}</row><row r="9">${inline('A9', '{{items.name}}')}</row>`
    const source = buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml` },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>${rows}</sheetData></worksheet>`
        }
    })
    const template = await openTemplate(source)
    assert.deepEqual(template.areas, [])
    assert.equal(template.markers.length, 4)
    await template.close()
})

test('remainingRows is exact before the first write when the plan is known', async () => {
    const template = await openTemplate(fullTemplate(), FULL_OPEN)
    const writer = template.createWriter(collect().stream, { values: { customer: 'x' } })
    assert.equal(writer.remainingRows, 1048576 - 4 - (6 - 5))
    assert.equal(writer.rowCount, 4)
    await writer.writeObjects(items(3))
    assert.equal(writer.remainingRows, 1048576 - writer.rowCount - 1)
    await writer.end()
    await template.close()
})

test('remainingRows follows maxRows before the first write', async () => {
    const template = await openTemplate(fullTemplate(), FULL_OPEN)
    const writer = template.createWriter(collect().stream, { values: { customer: 'x' }, maxRows: 100 })
    assert.equal(writer.remainingRows, 100 - 4 - 1)
    await writer.abort()
    await template.close()
})

test('writeObjects with no key of the area throws UNKNOWN_KEYS and lists the keys', async () => {
    const template = await openTemplate(await simpleTemplate())
    const writer = template.createWriter(collect().stream)
    const rows = [{ Date: 1, Item: 'a', Qty: 1, other: 2 }]
    await assert.rejects(writer.writeObjects(rows), (error: TemplateError) => {
        assert.equal(error.code, 'UNKNOWN_KEYS')
        assert.ok(error.message.includes('Date, Item, Qty, other'))
        assert.ok(error.message.includes('date, item, qty'))
        return true
    })
    await template.close()
})

test('UNKNOWN_KEYS lists at most 10 object keys and 20 area keys', async () => {
    const markers = []
    for (let index = 0; index < 25; index++) markers.push(inline(`${String.fromCharCode(65 + (index % 26))}5`, `{{k${index}}}`))
    const source = buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml` },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="5">${markers.join('')}</row></sheetData></worksheet>`
        }
    })
    const template = await openTemplate(source)
    const writer = template.createWriter(collect().stream)
    const object: Record<string, unknown> = {}
    for (let index = 0; index < 14; index++) object[`wrong${index}`] = index
    await assert.rejects(writer.writeObjects([object]), (error: TemplateError) => {
        assert.equal(error.code, 'UNKNOWN_KEYS')
        assert.ok(error.message.includes('wrong9') && !error.message.includes('wrong10,') && error.message.includes('and 4 more'))
        assert.ok(error.message.includes('k19') && !error.message.includes('k20') && error.message.includes('and 5 more'))
        return true
    })
    await template.close()
})

test('an object with one key of the area ignores the other keys, and an empty object is a row of template cells', async () => {
    const out = await fillTemplate(await simpleTemplate(), [{ qty: 4, extra: 1 }, {}], undefined, {})
    const rows = await (await openWorkbook(out.buffer)).rows(0).toArray() as { number: number, values: unknown[] }[]
    assert.equal(rows.find(row => row.number === 5)!.values[2], 4)
})

test('a table area matches the keys of an object to the column names without regard to case', async () => {
    const out = await fillTemplate(fullTemplate(), [{ Date: 1, ITEM: 'a', qty: 2 }, { Date: 3, ITEM: 'b', qty: 4 }], { customer: 'x' }, { area: { table: 'Sales' } } as never)
    const rows = await (await openWorkbook(out.buffer)).rows(0).toArray() as { number: number, values: unknown[] }[]
    assert.deepEqual(rows.find(row => row.number === 5)!.values.slice(1, 3), ['a', 2])
    assert.deepEqual(rows.find(row => row.number === 6)!.values.slice(1, 3), ['b', 4])
    assert.ok(rows.find(row => row.number === 6)!.values[0] instanceof Date)
})

test('an exact name wins over a name that differs in case, and two columns that differ only in case are not matched by case', async () => {
    const twin = edited(fullTemplate(), { 'xl/tables/table1.xml': [['<tableColumn id="3" name="qty"/>', '<tableColumn id="3" name="Date"/>']] })
    const out = await fillTemplate(twin, [{ date: 1, Date: 2, item: 'a' }], { customer: 'x' }, { area: { table: 'Sales' } } as never)
    const rows = await (await openWorkbook(out.buffer)).rows(0).toArray() as { number: number, values: unknown[] }[]
    assert.deepEqual(rows.find(row => row.number === 5)!.values.slice(1, 3), ['a', 2])
    assert.ok(rows.find(row => row.number === 5)!.values[0] instanceof Date)
    await assert.rejects(fillTemplate(twin, [{ DATE: 1 }], { customer: 'x' }, { area: { table: 'Sales' } } as never), (error: TemplateError) => error.code === 'UNKNOWN_KEYS')
})

test('a marker area matches the keys exactly', async () => {
    await assert.rejects(fillTemplate(await simpleTemplate(), [{ DATE: 1 }], undefined, {}), (error: TemplateError) => error.code === 'UNKNOWN_KEYS')
})

test('a sheet and a table with the capital dotted I work in a 3-D reference and in a table name', async () => {
    const renamed = edited(fullTemplate(), {
        'xl/workbook.xml': [['<sheet name="Data"', '<sheet name="\u0130stanbul"'], ['Data!', "'\u0130stanbul'!"]],
        'xl/worksheets/sheet2.xml': [['Data!', "'\u0130stanbul'!"]],
        'xl/tables/table1.xml': [['name="Sales" displayName="Sales"', 'name="\u0130tems" displayName="\u0130tems"']],
        'xl/charts/chart1.xml': [['Data!', "'\u0130stanbul'!"]]
    })
    const out = await fillTemplate(renamed, items(3), { customer: 'x' }, { area: { table: '\u0130TEMS' } } as never)
    assert.ok(out.files['xl/worksheets/sheet2.xml'].includes("'\u0130stanbul'!C8*2"))
    assert.ok(out.files['xl/charts/chart1.xml'].includes("'\u0130stanbul'!$C$5:$C$7"))
    const refused = edited(fullTemplate(), {
        'xl/workbook.xml': [['<sheet name="Data"', '<sheet name="\u0130stanbul"'], ['Data!', "'\u0130stanbul'!"]],
        'xl/worksheets/sheet2.xml': [['<f>Data!C6*2</f>', "<f>SUM('\u0130stanbul:Summary'!A1:A9)</f>"], ['Data!', "'\u0130stanbul'!"]]
    })
    await assert.rejects(openTemplate(refused, { area: { sheet: '\u0130stanbul', cell: 'A5' } } as never), (error: TemplateError) => error.code === 'UNSUPPORTED_FEATURE')
})
