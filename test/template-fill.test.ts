import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openTemplate, openWorkbook, TemplateError, XlsxReadError } from '../index'
import { BufferByteSource, ZipArchive } from '../src/zip-reader'
import { buildPackage, collect, CT, fullTemplate, inline, MAIN_NS, rels, REL_NS, simpleTemplate, STYLES, FULL_SHEET1_HEAD } from './support/build-template'

async function fill(source: Buffer, rows: Record<string, unknown>[], options: { values?: Record<string, unknown> } = {}, openOptions: Parameters<typeof openTemplate>[1] = {}): Promise<{ buffer: Buffer, files: Record<string, string>, result: unknown }> {
    const template = await openTemplate(source, openOptions)
    const sink = collect()
    const writer = template.createWriter(sink.stream, { values: options.values })
    await writer.writeObjects(rows)
    const result = await writer.end()
    await template.close()
    const buffer = sink.buffer()
    const files: Record<string, string> = {}
    for (const [name, bytes] of Object.entries(unzipSync(buffer))) files[name] = strFromU8(bytes)
    return { buffer, files, result }
}

type Plain = { number: number, values: unknown[] }

function at(rows: Plain[], number: number): unknown[] {
    const row = rows.find(candidate => candidate.number === number)
    assert.ok(row, 'row ' + number)
    return row.values
}

function formulaOf(value: unknown): string | undefined {
    return (value as { formula?: string }).formula
}

async function rowsOf(buffer: Buffer, sheet = 0): Promise<Plain[]> {
    const workbook = await openWorkbook(buffer)
    return await workbook.rows(sheet, { formulas: true }).toArray() as never
}

async function crcs(buffer: Buffer): Promise<Map<string, number>> {
    const map = new Map<string, number>()
    const archive = await ZipArchive.open(new BufferByteSource(buffer))
    for (const entry of archive.entryList()) map.set(entry.name, entry.crc)
    return map
}

const FULL_OPEN = { area: { sheet: 'Data', cell: 'A5' } } as { area: { sheet: string, cell: string } }

test('default area: the {{key}} row grows, rows below move, formulas follow', async () => {
    const out = await fill(await simpleTemplate(), [{ date: 1, item: 'a', qty: 1 }, { date: 2, item: 'b', qty: 2 }, { date: 3, item: 'c', qty: 3 }])
    assert.deepEqual(out.result, { rows: 3, sheet: 'Data', firstRow: 5, lastRow: 7, movedRows: 1, areas: [{ name: 'default', sheet: 'Data', rows: 3, firstRow: 5, lastRow: 7 }] })
    const rows = await rowsOf(out.buffer)
    assert.equal(rows.length, 8)
    assert.deepEqual(at(rows, 7).slice(0, 3), [3, 'c', 3])
    assert.equal(formulaOf(at(rows, 7)[3]), 'C7*2')
    assert.equal(at(rows, 8)[0], 'Total')
    assert.equal(formulaOf(at(rows, 8)[2]), 'SUM(C5:C7)')
    assert.equal(formulaOf(at(rows, 8)[3]), 'SUM(D5:D7)')
})

test('area info lists the keys', async () => {
    const template = await openTemplate(await simpleTemplate())
    assert.deepEqual(template.area?.keys, ['date', 'item', 'qty'])
    assert.equal(template.area?.row, 5)
    assert.equal(template.area?.name, 'default')
    await template.close()
})

test('zero rows leave one empty template row', async () => {
    const out = await fill(await simpleTemplate(), [])
    const rows = await rowsOf(out.buffer)
    assert.equal(rows.length, 6)
    assert.equal(formulaOf(at(rows, 6)[2]), 'SUM(C5:C5)')
})

test('full template: every reference kind moves, calcChain goes, caches drop', async () => {
    const source = fullTemplate()
    const out = await fill(source, [{ date: 1, item: 'a', qty: 1 }, { date: 2, item: 'b', qty: 2 }, { date: 3, item: 'c', qty: 3 }], { values: { customer: 'PT Maju' } }, FULL_OPEN)
    const files = out.files
    assert.ok(!('xl/calcChain.xml' in files))
    assert.ok(!files['[Content_Types].xml'].includes('calcChain'))
    assert.ok(!files['xl/_rels/workbook.xml.rels'].includes('calcChain'))
    assert.ok(files['xl/workbook.xml'].includes('fullCalcOnLoad="1"'))
    assert.ok(files['xl/workbook.xml'].includes('<definedName name="Total">Data!$C$8</definedName>'))
    assert.ok(files['xl/workbook.xml'].includes('Data!$A$1:$C$8'))
    assert.ok(files['xl/workbook.xml'].includes('Data!$A$1:$D$4'))
    const sheet = files['xl/worksheets/sheet1.xml']
    assert.ok(!sheet.includes('<dimension'))
    assert.ok(sheet.includes('<mergeCell ref="A8:B8"/>'))
    assert.ok(sheet.includes('sqref="A5:C7"'))
    assert.ok(sheet.includes('$C5&gt;$C$8'))
    assert.ok(sheet.includes('<c r="D8"><f>$C$8+C8</f></c>'))
    assert.ok(sheet.includes('PT Maju'))
    assert.ok(files['xl/tables/table1.xml'].includes('ref="A4:C7"'))
    assert.ok(files['xl/tables/table1.xml'].includes('<autoFilter ref="A4:C7"/>'))
    assert.ok(files['xl/charts/chart1.xml'].includes('Data!$C$5:$C$7'))
    assert.ok(!files['xl/charts/chart1.xml'].includes('<c:pt idx="0"><c:v>1</c:v>'))
    assert.ok(files['xl/charts/chart1.xml'].includes('<c:numCache><c:ptCount val="1"/></c:numCache>'))
    assert.ok(files['xl/drawings/drawing1.xml'].includes('<xdr:row>9</xdr:row>'))
    assert.ok(files['xl/drawings/drawing1.xml'].includes('<xdr:row>3</xdr:row>'))
    assert.ok(files['xl/worksheets/sheet2.xml'].includes('<f>Data!C8*2</f>'))
    assert.ok(files['xl/worksheets/sheet2.xml'].includes('SUM(Data!C5:C7)'))
    assert.ok(files['xl/worksheets/sheet2.xml'].includes('<f>Data!C3</f>'))
    const before = await crcs(source)
    const after = await crcs(out.buffer)
    assert.equal(after.get('docProps/app.xml'), before.get('docProps/app.xml'))
    assert.equal(after.get('xl/drawings/_rels/drawing1.xml.rels'), before.get('xl/drawings/_rels/drawing1.xml.rels'))
    assert.equal(after.get('_rels/.rels'), before.get('_rels/.rels'))
    const rows = await rowsOf(out.buffer)
    assert.equal(rows.length, 7)
})

test('with zero extra rows the tables, charts and other sheets are copied unchanged', async () => {
    const source = fullTemplate()
    const out = await fill(source, [{ date: 1, item: 'a', qty: 1 }], { values: { customer: 'x' } }, FULL_OPEN)
    const before = await crcs(source)
    const after = await crcs(out.buffer)
    for (const name of ['xl/tables/table1.xml', 'xl/charts/chart1.xml', 'xl/drawings/drawing1.xml', 'xl/worksheets/sheet2.xml']) assert.equal(after.get(name), before.get(name), name)
})

test('date values get a derived style when the template cell is not a date', async () => {
    const template = await openTemplate(fullTemplate(), FULL_OPEN)
    const sink = collect()
    const writer = template.createWriter(sink.stream, { values: { customer: 'x' } })
    await writer.writeRows([{ cells: [{ value: 'x' }, { value: 'y' }, { value: new Date(Date.UTC(2024, 0, 5)) }] }])
    await writer.end()
    await template.close()
    const files = unzipSync(sink.buffer())
    const styles = strFromU8(files['xl/styles.xml'])
    assert.ok(styles.includes('<cellXfs count="4">'))
    assert.ok(styles.includes('<numFmts count="1">'))
    const rows = await rowsOf(sink.buffer())
    assert.ok(at(rows, 5)[2] instanceof Date)
})

test('template cells stay when the row has null values', async () => {
    const template = await openTemplate(fullTemplate(), FULL_OPEN)
    const sink = collect()
    const writer = template.createWriter(sink.stream, { values: { customer: 'x' } })
    await writer.writeRows([{ cells: [{ value: 1 }, { value: null }, { value: 5 }] }])
    await writer.end()
    await template.close()
    const sheet = strFromU8(unzipSync(sink.buffer())['xl/worksheets/sheet1.xml'])
    assert.ok(sheet.includes('<c r="D5" s="2"><f>C5*2</f></c>'))
    assert.ok(sheet.includes('<c r="E5" s="0"><v>7</v></c>'))
})

test('.xltx main content type becomes .xlsx', async () => {
    const xltx = `${CT}.spreadsheetml.template.main+xml`
    const out = await fill(fullTemplate({ mainType: xltx }), [{ date: 1, item: 'a', qty: 1 }], { values: { customer: 'x' } }, FULL_OPEN)
    assert.ok(out.files['[Content_Types].xml'].includes(`${CT}.spreadsheetml.sheet.main+xml`))
    assert.ok(!out.files['[Content_Types].xml'].includes('template.main'))
})

test('table area uses the table columns', async () => {
    const out = await fill(fullTemplate(), [{ date: 1, item: 'a', qty: 1 }, { date: 2, item: 'b', qty: 2 }], { values: { customer: 'x' } }, { area: { table: 'Sales' } } as never)
    assert.equal((await rowsOf(out.buffer)).length, 6)
})

test('missing table lists the existing names', async () => {
    await assert.rejects(openTemplate(fullTemplate(), { area: { table: 'Nope' } } as never), (error: TemplateError) => {
        assert.equal(error.code, 'NO_AREA')
        assert.ok(error.message.includes('Sales'))
        return true
    })
})

test('NO_AREA without a marker row', async () => {
    const source = buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml` },
        parts: {
            'xl/workbook.xml': `<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN_NS}"><sheetData><row r="1">${inline('A1', 'x')}</row></sheetData></worksheet>`
        }
    })
    await assert.rejects(openTemplate(source), (error: TemplateError) => error.code === 'NO_AREA' && /Fix:/.test(error.message))
})

test('BAD_AREA when plain markers that are not values sit in two rows', async () => {
    const rows = `<row r="1">${inline('A1', '{{a}}')}</row><row r="2">${inline('A2', '{{b}}')}</row>`
    const template = await openTemplate(fullTemplate({ sheet1Rows: rows }))
    assert.deepEqual(template.areas, [])
    assert.throws(() => template.createWriter(collect().stream), (error: TemplateError) => error.code === 'BAD_AREA' && error.message.includes('row 1') && error.message.includes('row 2') && error.message.includes('{{area.key}}'))
    await template.close()
})

test('MISSING_VALUE for a single-value marker without a value', async () => {
    const template = await openTemplate(fullTemplate(), FULL_OPEN)
    assert.throws(() => template.createWriter(collect().stream), (error: TemplateError) => error.code === 'MISSING_VALUE' && error.message.includes('customer'))
    await template.close()
})

test('NO_KEYS for writeObjects on a keyless area', async () => {
    const rows = `<row r="1">${inline('A1', 'a')}</row>`
    const template = await openTemplate(fullTemplate({ sheet1Rows: rows }), { area: { sheet: 'Data', cell: 'A1' } } as never)
    const writer = template.createWriter(collect().stream)
    await assert.rejects(writer.writeObjects([{ a: 1 }]), (error: TemplateError) => error.code === 'NO_KEYS')
    await template.close()
})

test('macro, strict and non-zip sources are refused', async () => {
    const macro = fullTemplate({ mainType: `${CT}.spreadsheetml.sheet.macroEnabled.main+xml` })
    await assert.rejects(openTemplate(macro, FULL_OPEN), (error: TemplateError) => error.code === 'MACROS')
    await assert.rejects(openTemplate(Buffer.from('not a zip')), (error: unknown) => error instanceof XlsxReadError)
})

test('comments below the area are refused', async () => {
    const parts = { 'xl/comments1.xml': `<comments xmlns="${MAIN_NS}"><authors><author>a</author></authors><commentList><comment ref="A6" authorId="0"><text><t>x</t></text></comment></commentList></comments>` }
    const source = fullTemplate({
        extraParts: parts,
        extraOverrides: { 'xl/comments1.xml': `${CT}.spreadsheetml.comments+xml` },
        sheet1Rels: `<Relationship Id="rId1" Type="${REL_NS}/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId2" Type="${REL_NS}/table" Target="../tables/table1.xml"/><Relationship Id="rId9" Type="${REL_NS}/comments" Target="../comments1.xml"/>`
    })
    await assert.rejects(openTemplate(source, FULL_OPEN), (error: TemplateError) => error.code === 'UNSUPPORTED_FEATURE')
})

test('a 3-D reference that spans the target sheet is refused', async () => {
    const sheet2 = `<worksheet xmlns="${MAIN_NS}"><sheetData><row r="1"><c r="A1"><f>SUM(Data:Summary!A1:A9)</f></c></row></sheetData></worksheet>`
    await assert.rejects(openTemplate(fullTemplate({ sheet2 }), FULL_OPEN), (error: TemplateError) => error.code === 'UNSUPPORTED_FEATURE')
})

test('source size limit is a named error', async () => {
    await assert.rejects(openTemplate(fullTemplate(), { maxSourceBytes: 100 } as never), (error: unknown) => error instanceof XlsxReadError && (error as XlsxReadError).code === 'LIMIT')
})

test('inflate limit is a named error', async () => {
    await assert.rejects(openTemplate(fullTemplate(), { ...FULL_OPEN, maxUncompressedBytes: 200 } as never), (error: unknown) => error instanceof XlsxReadError)
})

test('abort removes the output file and closes the template', async () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'template-abort-'))
    const target = path.join(folder, 'out.xlsx')
    const template = await openTemplate(await simpleTemplate())
    const writer = template.createWriter(target)
    await writer.writeObjects([{ date: 1, item: 'a', qty: 1 }])
    await writer.abort(new Error('stop'))
    await assert.rejects(writer.writeObjects([{ date: 1, item: 'a', qty: 1 }]))
    await template.close()
    assert.deepEqual(fs.readdirSync(folder), [])
    fs.rmSync(folder, { recursive: true })
})

test('a bad row aborts the writer and removes the file', async () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'template-bad-'))
    const target = path.join(folder, 'out.xlsx')
    const template = await openTemplate(await simpleTemplate())
    const writer = template.createWriter(target)
    await assert.rejects(writer.writeRows([{ cells: [{ value: 1 }, { value: 2 }, { value: 3 }, { value: 4 }, { value: 5 }] }]))
    await template.close()
    assert.deepEqual(fs.readdirSync(folder), [])
    fs.rmSync(folder, { recursive: true })
})

test('close stops open writers with CLOSED', async () => {
    const template = await openTemplate(await simpleTemplate())
    const writer = template.createWriter(collect().stream)
    await template.close()
    await assert.rejects(writer.writeObjects([{ date: 1, item: 'a', qty: 1 }]))
    assert.throws(() => template.createWriter(collect().stream), (error: XlsxReadError) => error.code === 'CLOSED')
})

test('maxRows limit raises the sheet row limit error', async () => {
    const template = await openTemplate(await simpleTemplate())
    const writer = template.createWriter(collect().stream, { maxRows: 6 })
    await assert.rejects(writer.writeObjects([{ date: 1, item: 'a', qty: 1 }, { date: 1, item: 'a', qty: 1 }, { date: 1, item: 'a', qty: 1 }]), /row/i)
    await template.close()
})

test('writeChunk reads HTML rows', async () => {
    const template = await openTemplate(await simpleTemplate())
    const sink = collect()
    const writer = template.createWriter(sink.stream)
    await writer.writeChunk('<tr><td>x</td><td>y</td><td>9</td></tr>')
    await writer.end()
    await template.close()
    assert.equal(at(await rowsOf(sink.buffer()), 5)[1], 'y')
})

test('a moved formula over the length limit is a LIMIT error', async () => {
    const text = 'Data!C9+'.repeat(1023) + 'Data!C9'
    const sheet2 = `<worksheet xmlns="${MAIN_NS}"><sheetData><row r="1"><c r="A1"><f>${text}</f></c></row></sheetData></worksheet>`
    const rows = [{ date: 1, item: 'a', qty: 1 }, { date: 2, item: 'b', qty: 2 }, { date: 3, item: 'c', qty: 3 }]
    await assert.rejects(fill(fullTemplate({ sheet2 }), rows, { values: { customer: 'x' } }, FULL_OPEN), (error: unknown) => error instanceof XlsxReadError && error.code === 'LIMIT')
})

test('a table area fills a sheet whose sheetData is empty, and refuses a self-closing one', async () => {
    const tableTail = `</sheetData><tableParts count="1"><tablePart r:id="rId2"/></tableParts></worksheet>`
    const rows = [{ date: 1, item: 'a', qty: 1 }, { date: 2, item: 'b', qty: 2 }]
    const empty = fullTemplate({ sheet1Rows: '', sheet1Tail: tableTail, sheet1Rels: `<Relationship Id="rId2" Type="${REL_NS}/table" Target="../tables/table1.xml"/>` })
    const out = await fill(empty, rows, { values: { customer: 'x' } }, { area: { table: 'Sales' } } as never)
    assert.equal((await rowsOf(out.buffer)).length, 2)
    const files = unzipSync(empty)
    const sheet = strFromU8(files['xl/worksheets/sheet1.xml']).replace('<sheetData></sheetData>', '<sheetData/>')
    assert.ok(sheet.includes('<sheetData/>'))
    files['xl/worksheets/sheet1.xml'] = strToU8(sheet)
    const selfClosing = Buffer.from(zipSync(files))
    await assert.rejects(fill(selfClosing, rows, { values: { customer: 'x' } }, { area: { table: 'Sales' } } as never), (error: TemplateError) => error.code === 'NO_AREA')
})

test('an unsafe entry name in a template is BAD_ZIP', async () => {
    for (const name of ['../evil.xml', '/abs.xml', 'xl\\bad.xml']) {
        const source = fullTemplate({ extraParts: { [name]: '<x/>' } })
        await assert.rejects(openTemplate(source, FULL_OPEN), (error: unknown) => error instanceof XlsxReadError && error.code === 'BAD_ZIP', name)
    }
})

test('unused helper constants stay referenced', () => {
    assert.ok(STYLES.length > 0 && FULL_SHEET1_HEAD.length > 0)
})
