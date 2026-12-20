import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openTemplate, openWorkbook, TemplateError, XlsxReadError } from '../index'
import { buildPackage, collect, CT, inline, MAIN_NS, rels, REL_NS } from './support/build-template'
import { assertPackageStrict } from './support/strict-xml'

const WORKSHEET_TYPE = `${CT}.spreadsheetml.worksheet+xml`
const X14AC = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac'

interface SheetOptions {
    tail?: string
    workbookExtra?: string
    parts?: Record<string, string>
    overrides?: Record<string, string>
    sheetRels?: string
    head?: string
}

function oneSheet(rows: string, options: SheetOptions = {}): Buffer {
    const parts: Record<string, string> = {
        'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>${options.workbookExtra ?? ''}<calcPr calcId="1"/></workbook>`,
        'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
        'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" xmlns:x14ac="${X14AC}">${options.head ?? ''}<sheetData>${rows}</sheetData>${options.tail ?? ''}</worksheet>`,
        ...options.parts
    }
    if (options.sheetRels !== undefined) parts['xl/worksheets/_rels/sheet1.xml.rels'] = rels(options.sheetRels)
    return buildPackage({ overrides: { 'xl/worksheets/sheet1.xml': WORKSHEET_TYPE, ...options.overrides }, parts })
}

function twoSheets(first: string, second: string, options: { firstTail?: string, secondTail?: string } = {}): Buffer {
    return buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': WORKSHEET_TYPE, 'xl/worksheets/sheet2.xml': WORKSHEET_TYPE },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="One" sheetId="1" r:id="rId1"/><sheet name="Two" sheetId="2" r:id="rId2"/></sheets><calcPr calcId="1"/></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL_NS}/worksheet" Target="worksheets/sheet2.xml"/>`),
            'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheetData>${first}</sheetData>${options.firstTail ?? ''}</worksheet>`,
            'xl/worksheets/sheet2.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheetData>${second}</sheetData>${options.secondTail ?? ''}</worksheet>`
        }
    })
}

interface Filled {
    files: Record<string, string>
    buffer: Buffer
}

async function fill(source: Buffer, rows: Record<string, unknown>[], values?: Record<string, unknown>, openOptions: Parameters<typeof openTemplate>[1] = {}): Promise<Filled> {
    const template = await openTemplate(source, openOptions)
    try {
        const sink = collect()
        const writer = template.createWriter(sink.stream, { values })
        await writer.writeObjects(rows)
        await writer.end()
        assertPackageStrict(sink.buffer())
        return unpack(sink.buffer())
    } finally {
        await template.close()
    }
}

function unpack(buffer: Buffer): Filled {
    const files: Record<string, string> = {}
    for (const [name, bytes] of Object.entries(unzipSync(buffer))) files[name] = strFromU8(bytes)
    return { files, buffer }
}

type Plain = { number: number, values: unknown[] }

async function rowsOf(buffer: Buffer, sheet = 0): Promise<Plain[]> {
    const workbook = await openWorkbook(buffer)
    return await workbook.rows(sheet, { formulas: true }).toArray() as never
}

function formulaOf(value: unknown): string | undefined {
    return (value as { formula?: string }).formula
}

function tailOf(files: Record<string, string>, part = 'xl/worksheets/sheet1.xml'): string {
    return files[part].substring(files[part].indexOf('</sheetData>') + '</sheetData>'.length)
}

test('security 1: a shared formula that starts in the area row still works in the rows below', async () => {
    const source = oneSheet(
        `<row r="5">${inline('A5', '{{a}}')}<c r="B5"><f t="shared" ref="B5:B7" si="0">A5*2</f></c></row>` +
        '<row r="6"><c r="B6"><f t="shared" si="0"/></c></row><row r="7"><c r="B7"><f t="shared" si="0"/><v>3</v></c></row>')
    const out = await fill(source, [{ a: 1 }, { a: 2 }, { a: 3 }])
    const rows = await rowsOf(out.buffer)
    assert.deepEqual(rows.map(row => row.number), [5, 6, 7, 8, 9])
    assert.equal(formulaOf(rows[3].values[1]), 'A8*2')
    assert.equal(formulaOf(rows[4].values[1]), 'A9*2')
    assert.ok(!out.files['xl/worksheets/sheet1.xml'].includes('<f></f>'))
})

test('security 1: shared masters of a second area row work too', async () => {
    const source = oneSheet(
        `<row r="2">${inline('A2', '{{one.a}}')}<c r="B2"><f t="shared" ref="B2:B3" si="3">A2+1</f></c></row><row r="3"><c r="B3"><f t="shared" si="3"/></c></row>` +
        `<row r="6">${inline('A6', '{{two.b}}')}<c r="B6"><f t="shared" ref="B6:B7" si="4">A6+2</f></c></row><row r="7"><c r="B7"><f t="shared" si="4"/></c></row>`)
    const template = await openTemplate(source)
    const sink = collect()
    const writer = template.createWriter(sink.stream)
    await writer.area('one').writeObjects([{ a: 1 }, { a: 2 }])
    await writer.area('two').writeObjects([{ b: 1 }, { b: 2 }, { b: 3 }])
    await writer.end()
    await template.close()
    const rows = await rowsOf(sink.buffer())
    const byNumber = new Map(rows.map(row => [row.number, row]))
    assert.equal(formulaOf(byNumber.get(4)?.values[1]), 'A4+1')
    assert.equal(formulaOf(byNumber.get(10)?.values[1]), 'A10+2')
})

test('security 2: a relative reference in a rule to an area on a later sheet is refused at open with a fix', async () => {
    const tail = `<conditionalFormatting sqref="C1:C3"><cfRule type="expression" dxfId="0" priority="1"><formula>Two!B6&gt;0</formula></cfRule></conditionalFormatting>`
    const source = twoSheets(`<row r="5">${inline('A5', '{{a.x}}')}</row>`, `<row r="5">${inline('A5', '{{b.y}}')}</row><row r="6"><c r="B6"><v>1</v></c></row>`, { firstTail: tail })
    await assert.rejects(openTemplate(source), (error: TemplateError) =>
        error.code === 'UNSUPPORTED_FEATURE' && error.message.includes('B6') && error.message.includes('C1:C3') && error.message.includes('absolute') && error.message.includes('earlier sheet'))
    const validation = `<dataValidations count="1"><dataValidation type="custom" sqref="D1:D3"><formula1>Two!B6&gt;0</formula1></dataValidation></dataValidations>`
    const second = twoSheets(`<row r="5">${inline('A5', '{{a.x}}')}</row>`, `<row r="5">${inline('A5', '{{b.y}}')}</row><row r="6"><c r="B6"><v>1</v></c></row>`, { firstTail: validation })
    await assert.rejects(openTemplate(second), (error: TemplateError) => error.code === 'UNSUPPORTED_FEATURE' && error.message.includes('D1:D3'))
})

test('security 2: an absolute reference, a rule on a later sheet and a rule on a sheet without an area still work', async () => {
    const absolute = `<conditionalFormatting sqref="C1:C3"><cfRule type="expression" dxfId="0" priority="1"><formula>Two!$B$6&gt;0</formula></cfRule></conditionalFormatting>`
    const source = twoSheets(`<row r="5">${inline('A5', '{{a.x}}')}</row>`, `<row r="5">${inline('A5', '{{b.y}}')}</row><row r="6"><c r="B6"><v>1</v></c></row>`, { firstTail: absolute })
    const template = await openTemplate(source)
    const sink = collect()
    const writer = template.createWriter(sink.stream)
    await writer.area('a').writeObjects([{ x: 1 }])
    await writer.area('b').writeObjects([{ y: 1 }, { y: 2 }, { y: 3 }])
    await writer.end()
    await template.close()
    const files = unpack(sink.buffer()).files
    assert.match(tailOf(files), /<formula>_fill_1&gt;0<\/formula>/)
    assert.match(files['xl/workbook.xml'], /<definedName name="_fill_1" hidden="1">Two!\$B\$8<\/definedName>/)

    const later = twoSheets(`<row r="5">${inline('A5', '{{a.x}}')}</row><row r="6"><c r="B6"><v>1</v></c></row>`, `<row r="5">${inline('A5', '{{b.y}}')}</row>`,
        { secondTail: `<conditionalFormatting sqref="C1:C3"><cfRule type="expression" dxfId="0" priority="1"><formula>One!B6&gt;0</formula></cfRule></conditionalFormatting>` })
    const second = await openTemplate(later)
    const secondSink = collect()
    const secondWriter = second.createWriter(secondSink.stream)
    await secondWriter.area('a').writeObjects([{ x: 1 }, { x: 2 }, { x: 3 }])
    await secondWriter.area('b').writeObjects([{ y: 1 }])
    await secondWriter.end()
    await second.close()
    assert.match(tailOf(unpack(secondSink.buffer()).files, 'xl/worksheets/sheet2.xml'), /<formula>One!B8&gt;0<\/formula>/)
})

test('security 3: the location of a hyperlink moves, on the sheet of the area and on another sheet', async () => {
    const rows = `<row r="1">${inline('A1', 'go')}</row><row r="5">${inline('A5', '{{a}}')}</row><row r="6">${inline('A6', 'total')}</row>`
    const here = await fill(oneSheet(rows, { tail: '<hyperlinks><hyperlink ref="A1" location="Data!A6" display="go"/><hyperlink ref="A6" location="A6"/></hyperlinks>' }), [{ a: 1 }, { a: 2 }, { a: 3 }])
    assert.match(tailOf(here.files), /<hyperlink ref="A1" location="Data!A8" display="go"\/>/)
    assert.match(tailOf(here.files), /<hyperlink ref="A8" location="A8"\/>/)

    const source = twoSheets(`<row r="5">${inline('A5', '{{a}}')}</row><row r="6">${inline('A6', 'total')}</row>`,
        `<row r="1">${inline('A1', 'go')}</row>`, { secondTail: '<hyperlinks><hyperlink ref="A1" location="\'One\'!A6"/></hyperlinks>' })
    const other = await fill(source, [{ a: 1 }, { a: 2 }, { a: 3 }])
    assert.match(tailOf(other.files, 'xl/worksheets/sheet2.xml'), /<hyperlink ref="A1" location="&apos;One&apos;!A8"\/>|<hyperlink ref="A1" location="'One'!A8"\/>/)
})

test('security 4: shared formulas that expand to more than maxUncompressedBytes characters are refused with LIMIT', async () => {
    const master = Array.from({ length: 500 }, (_, index) => `A${index + 1}`).join('+')
    const children = 500
    let rows = `<row r="1"><c r="B1"><f t="shared" ref="B1:B${children + 1}" si="0">${master}</f></c></row>`
    for (let row = 2; row <= children + 1; row++) rows += `<row r="${row}"><c r="B${row}"><f t="shared" si="0"/></c></row>`
    rows += `<row r="${children + 5}">${inline(`A${children + 5}`, '{{x}}')}</row>`
    const source = oneSheet(rows)
    await assert.rejects(openTemplate(source, { maxUncompressedBytes: 600000 }), (error: XlsxReadError) => error.code === 'LIMIT' && error.message.includes('shared formulas') && error.message.includes('maxUncompressedBytes'))
    const out = await fill(source, [{ x: 1 }], undefined, { maxUncompressedBytes: 20_000_000 })
    assert.ok(out.files['xl/worksheets/sheet1.xml'].length > 1_000_000)
})

const EXTERNAL_TARGET = 'file:///\\\\attacker\\share\\data.xlsx'

function activeCase(parts: Record<string, string>, overrides: Record<string, string> = {}, rootRelationships?: string): Buffer {
    const source = oneSheet(`<row r="5">${inline('A5', '{{x}}')}</row>`, { parts, overrides })
    return rootRelationships === undefined ? source : withRootRelationships(source, rootRelationships)
}

function withRootRelationships(source: Buffer, extra: string): Buffer {
    const files: Record<string, string> = {}
    for (const [name, bytes] of Object.entries(unzipSync(source))) files[name] = strFromU8(bytes)
    files['_rels/.rels'] = files['_rels/.rels'].replace('</Relationships>', `${extra}</Relationships>`)
    return repack(files)
}

function repack(files: Record<string, string>): Buffer {
    const data: Record<string, Uint8Array> = {}
    for (const [name, text] of Object.entries(files)) data[name] = strToU8(text)
    return Buffer.from(zipSync(data))
}

test('security 5: every relationships part is read, not only those of the workbook and the sheets', async () => {
    const chart = activeCase({
        'xl/charts/chart1.xml': `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL_NS}"><c:chart/><c:externalData r:id="rId1"/></c:chartSpace>`,
        'xl/charts/_rels/chart1.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/oleObject" Target="${EXTERNAL_TARGET}" TargetMode="External"/>`)
    }, { 'xl/charts/chart1.xml': `${CT}.drawingml.chart+xml` })
    await assert.rejects(openTemplate(chart), (error: TemplateError) => error.code === 'ACTIVE_CONTENT' && error.message.includes('xl/charts/_rels/chart1.xml.rels'))

    const picture = activeCase({ 'xl/drawings/_rels/drawing1.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/image" Target="${EXTERNAL_TARGET}" TargetMode="External"/>`) })
    await assert.rejects(openTemplate(picture), (error: TemplateError) => error.code === 'ACTIVE_CONTENT' && error.message.includes('drawing1.xml.rels'))

    const taskPane = withRootRelationships(oneSheet(`<row r="5">${inline('A5', '{{x}}')}</row>`),
        '<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="xl/webextensions/taskpanes.xml"/>')
    await assert.rejects(openTemplate(taskPane), (error: TemplateError) => error.code === 'ACTIVE_CONTENT' && error.message.includes('_rels/.rels'))
})

test('security 5: macro sheets, dialog sheets and a type in other letter case are refused', async () => {
    const macroSheet = twoSheets(`<row r="5">${inline('A5', '{{x}}')}</row>`, '')
    const files = unzipSync(macroSheet)
    const changed: Record<string, string> = {}
    for (const [name, bytes] of Object.entries(files)) changed[name] = strFromU8(bytes)
    changed['xl/_rels/workbook.xml.rels'] = changed['xl/_rels/workbook.xml.rels'].replace(`${REL_NS}/worksheet" Target="worksheets/sheet2.xml"`, `${REL_NS}/XLMACROSHEET" Target="worksheets/sheet2.xml"`)
    await assert.rejects(openTemplate(repack(changed)), (error: TemplateError) => error.code === 'ACTIVE_CONTENT' && error.message.includes('XLMACROSHEET'))

    const dialog = oneSheet(`<row r="5">${inline('A5', '{{x}}')}</row>`, {
        parts: { 'xl/dialogsheets/sheet1.xml': '<dialogsheet/>' }, overrides: { 'xl/dialogsheets/sheet1.xml': `${CT}.spreadsheetml.dialogsheet+xml` }
    })
    await assert.rejects(openTemplate(dialog), (error: TemplateError) => error.code === 'ACTIVE_CONTENT')

    const upper = oneSheet(`<row r="5">${inline('A5', '{{x}}')}</row>`, { sheetRels: `<Relationship Id="rId1" Type="${REL_NS}/OLEOBJECT" Target="../embeddings/o.bin"/>` })
    await assert.rejects(openTemplate(upper), (error: TemplateError) => error.code === 'ACTIVE_CONTENT')
})

test('security 5: a hyperlink to another file is allowed, and allowActiveContent copies the parts', async () => {
    const link = oneSheet(`<row r="5">${inline('A5', '{{x}}')}</row>`, {
        tail: '<hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks>',
        sheetRels: `<Relationship Id="rId1" Type="${REL_NS}/hyperlink" Target="https://example.com/" TargetMode="External"/>`
    })
    const out = await fill(link, [{ x: 1 }])
    assert.ok(out.files['xl/worksheets/_rels/sheet1.xml.rels'].includes('https://example.com/'))

    const chart = activeCase({
        'xl/charts/chart1.xml': `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart/></c:chartSpace>`,
        'xl/charts/_rels/chart1.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/oleObject" Target="${EXTERNAL_TARGET}" TargetMode="External"/>`)
    }, { 'xl/charts/chart1.xml': `${CT}.drawingml.chart+xml` })
    const allowed = await fill(chart, [{ x: 1 }], undefined, { allowActiveContent: true })
    assert.ok('xl/charts/_rels/chart1.xml.rels' in allowed.files)
})

test('security 6: each analysis has its own inflate budget, so fills with other value keys do not use up the open budget', async () => {
    const pad = `<row r="1">${`<c t="inlineStr"><is><t>${'p'.repeat(200)}</t></is></c>`.repeat(12000)}</row>`
    const source = oneSheet(`${pad}<row r="2">${inline('A2', '{{t}}')}</row><row r="5">${inline('A5', '{{x}}')}</row>`)
    const template = await openTemplate(source, { maxUncompressedBytes: 5_000_000 })
    const valueSets: Record<string, unknown>[] = [{ t: 1 }, { x: 1 }, { t: 2 }, { x: 2 }]
    for (const values of valueSets) {
        const sink = collect()
        const writer = template.createWriter(sink.stream, { values })
        await writer.writeObjects([{ x: 1, t: 1 }])
        await writer.end()
        assert.ok(sink.buffer().length > 0)
    }
    await template.close()
})

test('security 7: a plain {{key}} row next to a named area opens, and the values decide the areas', async () => {
    const source = oneSheet(`<row r="2">${inline('A2', '{{customer}}')}<c r="B2"><f>SUM(C5:C6)</f></c></row><row r="5">${inline('C5', '{{items.qty}}')}</row><row r="6"><c r="C6"><v>0</v></c></row>`)
    const template = await openTemplate(source)
    assert.deepEqual(template.areas, [])
    const sink = collect()
    const writer = template.createWriter(sink.stream, { values: { customer: 'PT' } })
    await writer.area('items').writeObjects([{ qty: 1 }, { qty: 2 }])
    await writer.end()
    await template.close()
    const rows = await rowsOf(sink.buffer())
    assert.equal(rows[0].values[0], 'PT')
    assert.equal(formulaOf(rows[0].values[1]), 'SUM(_fill_1)')
})

test('security 8: a row tag with spaces around the equal sign, single quotes and prefixed attributes gives well-formed rows', async () => {
    const spaced = await fill(oneSheet(`<row r = "5" ht="20">${inline('A5', '{{a}}')}</row>`), [{ a: 1 }, { a: 2 }])
    assert.match(spaced.files['xl/worksheets/sheet1.xml'], /<row r = "6" ht="20">/)
    assert.deepEqual((await rowsOf(spaced.buffer)).map(row => row.number), [5, 6])

    const quoted = await fill(oneSheet(`<row r='5' x14ac:dyDescent="55" spans="1:1">${inline('A5', '{{a}}')}</row>`), [{ a: 1 }, { a: 2 }])
    assert.match(quoted.files['xl/worksheets/sheet1.xml'], /<row r='6' x14ac:dyDescent="55" spans="1:1">/)
    assert.deepEqual((await rowsOf(quoted.buffer)).map(row => row.number), [5, 6])

    const bare = await fill(oneSheet(`<row ht="20">${inline('A1', '{{a}}')}</row>`), [{ a: 1 }, { a: 2 }])
    assert.deepEqual((await rowsOf(bare.buffer)).map(row => row.number), [1, 2])

    const selfClosing = await fill(oneSheet(`<row r="4"/><row r="5">${inline('A5', '{{a}}')}</row><row r="6"/>`), [{ a: 1 }, { a: 2 }])
    assert.deepEqual((await rowsOf(selfClosing.buffer)).map(row => row.number), [4, 5, 6, 7])
})

test('security 9: a formula text of more than 8,192 characters in a name, a chart or a table is a LIMIT error at open', async () => {
    const rows = `<row r="5">${inline('A5', '{{a}}')}</row>`
    const limit = 8192
    const nameWith = (length: number): string => `<definedNames><definedName name="Long">"${'x'.repeat(length - 2)}"</definedName></definedNames>`
    await openTemplate(oneSheet(rows, { workbookExtra: nameWith(limit) })).then(template => template.close())
    await assert.rejects(openTemplate(oneSheet(rows, { workbookExtra: nameWith(limit + 1) })), (error: XlsxReadError) => error.code === 'LIMIT')

    const chart = (length: number): Buffer => oneSheet(rows, {
        parts: { 'xl/charts/chart1.xml': `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:f>${'x'.repeat(length)}</c:f></c:chart></c:chartSpace>` },
        overrides: { 'xl/charts/chart1.xml': `${CT}.drawingml.chart+xml` }
    })
    await openTemplate(chart(limit)).then(template => template.close())
    await assert.rejects(openTemplate(chart(limit + 1)), (error: XlsxReadError) => error.code === 'LIMIT')

    const table = (length: number): Buffer => oneSheet(rows, {
        tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
        sheetRels: `<Relationship Id="rId1" Type="${REL_NS}/table" Target="../tables/table1.xml"/>`,
        parts: { 'xl/tables/table1.xml': `<?xml version="1.0"?><table xmlns="${MAIN_NS}" id="1" name="T" displayName="T" ref="A4:A5"><tableColumns count="1"><tableColumn id="1" name="a"><calculatedColumnFormula>${'x'.repeat(length)}</calculatedColumnFormula></tableColumn></tableColumns></table>` },
        overrides: { 'xl/tables/table1.xml': `${CT}.spreadsheetml.table+xml` }
    })
    await openTemplate(table(limit)).then(template => template.close())
    await assert.rejects(openTemplate(table(limit + 1)), (error: XlsxReadError) => error.code === 'LIMIT')
})

test('security 10: a hidden name does not use the name or the display name of a table', async () => {
    const source = oneSheet(
        `<row r="1"><c r="A1"><f>SUM(A5:A6)</f></c></row><row r="5">${inline('A5', '{{a}}')}</row><row r="6"><c r="A6"><v>1</v></c></row>`,
        {
            tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
            sheetRels: `<Relationship Id="rId1" Type="${REL_NS}/table" Target="../tables/table1.xml"/>`,
            parts: { 'xl/tables/table1.xml': `<?xml version="1.0"?><table xmlns="${MAIN_NS}" id="1" name="_fill_1" displayName="_FILL_7" ref="C1:C2"><tableColumns count="1"><tableColumn id="1" name="x"/></tableColumns></table>` },
            overrides: { 'xl/tables/table1.xml': `${CT}.spreadsheetml.table+xml` }
        })
    const out = await fill(source, [{ a: 1 }, { a: 2 }])
    assert.match(out.files['xl/workbook.xml'], /<definedName name="_fill_8" hidden="1">/)
    assert.ok(!out.files['xl/workbook.xml'].includes('name="_fill_1"') && !out.files['xl/workbook.xml'].includes('name="_fill_7"'))
})

test('security 11 and 13: a range that moves past the last row is dropped, and the counts follow', async () => {
    const rows = `<row r="5">${inline('A5', '{{a}}')}</row>`
    const tail = '<mergeCells count="2"><mergeCell ref="A1:B1"/><mergeCell ref="A1048576:B1048576"/></mergeCells>' +
        '<conditionalFormatting sqref="B1048575"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>' +
        '<dataValidations count="2"><dataValidation type="whole" sqref="B1048575"><formula1>0</formula1></dataValidation><dataValidation type="whole" sqref="C1"><formula1>0</formula1></dataValidation></dataValidations>'
    const out = await fill(oneSheet(rows, { tail }), [{ a: 1 }, { a: 2 }, { a: 3 }])
    const after = tailOf(out.files)
    assert.match(after, /<mergeCells count="1"><mergeCell ref="A1:B1"\/><\/mergeCells>/)
    assert.ok(!after.includes('sqref=""') && !after.includes('1048575') && !after.includes('1048576'))
    assert.match(after, /<dataValidations count="1"><dataValidation type="whole" sqref="C1">/)
    assert.ok(!after.includes('conditionalFormatting'))

    const allGone = await fill(oneSheet(rows, { tail: '<dataValidations count="1"><dataValidation type="whole" sqref="B1048575"><formula1>0</formula1></dataValidation></dataValidations>' }), [{ a: 1 }, { a: 2 }, { a: 3 }])
    assert.ok(!tailOf(allGone.files).includes('dataValidation'))
    assert.ok((await rowsOf(allGone.buffer)).length === 3)
})

test('security 11: a range in an extension that moves past the last row is a LIMIT error', async () => {
    const tail = '<extLst><ext uri="{x}"><xm:sqref xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">B1048575</xm:sqref></ext></extLst>'
    const template = await openTemplate(oneSheet(`<row r="5">${inline('A5', '{{a}}')}</row>`, { tail }))
    const writer = template.createWriter(collect().stream)
    await assert.rejects(async () => {
        await writer.writeObjects([{ a: 1 }, { a: 2 }, { a: 3 }])
        await writer.end()
    }, (error: XlsxReadError) => error.code === 'LIMIT')
    await template.close()
})

test('security 12: writeObjects reads only own properties', async () => {
    const source = oneSheet(`<row r="5">${inline('A5', '{{constructor}}')}${inline('B5', '{{__proto__}}')}${inline('C5', '{{toString}}')}</row>`)
    const empty = await fill(source, [{}])
    assert.ok(!empty.files['xl/worksheets/sheet1.xml'].includes('[object'))
    for (const value of (await rowsOf(empty.buffer))[0].values.slice(0, 3)) assert.ok(typeof value !== 'string', String(value))
    const own = await fill(source, [JSON.parse('{"constructor":"c","__proto__":"p","toString":"t"}')])
    assert.deepEqual((await rowsOf(own.buffer))[0].values.slice(0, 3), ['c', 'p', 't'])
})

test('security 13: a template with too many areas is refused with LIMIT', async () => {
    let rows = ''
    for (let index = 1; index <= 200; index++) rows += `<row r="${index}">${inline(`A${index}`, `{{a${index}.x}}`)}</row>`
    await assert.rejects(openTemplate(oneSheet(rows)), (error: XlsxReadError) => error.code === 'LIMIT' && error.message.includes('64 areas'))
})

test('two writers fill one template at the same time and each gets its own hidden names and rows', async () => {
    const source = oneSheet(`<row r="1"><c r="A1"><f>SUM(A5:A5)</f></c></row><row r="5">${inline('A5', '{{x}}')}</row>`)
    const template = await openTemplate(source)
    const first = collect()
    const second = collect()
    const a = template.createWriter(first.stream)
    const b = template.createWriter(second.stream)
    await Promise.all([
        a.writeObjects([{ x: 1 }, { x: 2 }]),
        b.writeObjects([{ x: 10 }, { x: 20 }, { x: 30 }, { x: 40 }])
    ])
    await Promise.all([a.end(), b.end()])
    await template.close()
    const one = unpack(first.buffer())
    const two = unpack(second.buffer())
    assert.match(one.files['xl/workbook.xml'], /<definedName name="_fill_1" hidden="1">'Data'!\$A\$5:\$A\$6<\/definedName>/)
    assert.match(two.files['xl/workbook.xml'], /<definedName name="_fill_1" hidden="1">'Data'!\$A\$5:\$A\$8<\/definedName>/)
    const oneRows = await rowsOf(one.buffer)
    const twoRows = await rowsOf(two.buffer)
    assert.deepEqual(oneRows.map(row => row.number), [1, 5, 6])
    assert.deepEqual(twoRows.map(row => row.number), [1, 5, 6, 7, 8])
    assert.deepEqual(twoRows.slice(1).map(row => row.values[0]), [10, 20, 30, 40])
    assert.deepEqual(oneRows.slice(1).map(row => row.values[0]), [1, 2])
})

test('an element that loses all its children is dropped: mergeCells, conditionalFormatting, dataValidations, hyperlinks', async () => {
    const rows = `<row r="1">${inline('A1', 'x')}</row><row r="5">${inline('A5', '{{a}}')}</row>`
    const tail = '<mergeCells count="1"><mergeCell ref="A1048576:B1048576"/></mergeCells>' +
        '<conditionalFormatting sqref="B1048575"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>' +
        '<dataValidations count="1"><dataValidation type="whole" sqref="B1048575"><formula1>0</formula1></dataValidation></dataValidations>' +
        '<hyperlinks><hyperlink ref="A5" location="Data!A1"/><hyperlink ref="A1048576" location="Data!A1"/></hyperlinks>'
    const out = await fill(oneSheet(rows, { tail }), [{ a: 1 }, { a: 2 }, { a: 3 }])
    const after = tailOf(out.files)
    for (const name of ['mergeCell', 'conditionalFormatting', 'dataValidation', 'hyperlink']) assert.ok(!after.includes(name), `${name} in ${after}`)
    assert.equal(after, '</worksheet>')
    assert.equal((await rowsOf(out.buffer)).length, 4)
})

test('hyperlinks that keep one hyperlink stay, and hyperlinks with an unreadable range stay', async () => {
    const rows = `<row r="1">${inline('A1', 'x')}</row><row r="5">${inline('A5', '{{a}}')}</row>`
    const kept = await fill(oneSheet(rows, { tail: '<hyperlinks><hyperlink ref="A5" location="Data!A1"/><hyperlink ref="A1" location="Data!A5"/></hyperlinks>' }), [{ a: 1 }, { a: 2 }])
    assert.match(tailOf(kept.files), /<hyperlinks><hyperlink ref="A1" location="Data!A5"\/><\/hyperlinks>/)
    const odd = await fill(oneSheet(rows, { tail: '<hyperlinks><hyperlink ref="A5" location="Data!A1"/><hyperlink ref="A:A" location="Data!A1"/></hyperlinks>' }), [{ a: 1 }, { a: 2 }])
    assert.match(tailOf(odd.files), /<hyperlinks><hyperlink ref="A:A"/)
})

function imageLink(target: string, type = 'image'): Buffer {
    return activeCase({ 'xl/drawings/_rels/drawing1.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/${type}" Target="${target}" TargetMode="External"/>`) })
}

test('active content message: a part appears once and the list stops at 10 names', async () => {
    const duplicate = activeCase({
        'xl/externalLinks/externalLink1.xml': '<externalLink/>',
        'xl/externalLinks/externalLink2.xml': '<externalLink/>'
    }, {
        'xl/externalLinks/externalLink1.xml': `${CT}.spreadsheetml.externalLink+xml`,
        'xl/externalLinks/externalLink2.xml': `${CT}.spreadsheetml.externalLink+xml`
    })
    await assert.rejects(openTemplate(duplicate), (error: TemplateError) => {
        const list = error.message.split('active content: ')[1].split('. External links')[0]
        const names = list.split(', ')
        return error.code === 'ACTIVE_CONTENT' && names.length === new Set(names).size && names.length === 2
    })

    const parts: Record<string, string> = {}
    const overrides: Record<string, string> = {}
    for (let index = 1; index <= 15; index++) {
        parts[`xl/externalLinks/externalLink${index}.xml`] = '<externalLink/>'
        overrides[`xl/externalLinks/externalLink${index}.xml`] = `${CT}.spreadsheetml.externalLink+xml`
    }
    await assert.rejects(openTemplate(activeCase(parts, overrides)), (error: TemplateError) => {
        const list = error.message.split('active content: ')[1].split('. External links')[0]
        return error.code === 'ACTIVE_CONTENT' && list.endsWith(' and 5 more') && list.split(', ').length === 10 && error.message.includes('Fix: remove them')
    })
})

test('cid: link on an image opens and fills', async () => {
    for (const target of ['cid:image002.png@01D8FD9C.F41DAA60', 'CID:image002.png']) {
        const result = await fill(imageLink(target), [{ x: 'a' }])
        assert.ok(result.files['xl/drawings/_rels/drawing1.xml.rels'].includes(target))
    }
})

test('cid: link is refused on other types and with a bad target', async () => {
    const refused = [
        imageLink('cid:object1', 'oleObject'),
        imageLink('cid:x', 'hlinkClick'),
        imageLink('cid:x', 'video'),
        imageLink('cid:x', 'audio'),
        imageLink('file:///x.png'),
        imageLink('\\\\host\\share\\x.png'),
        imageLink('http://x/y.png'),
        imageLink(' cid:x.png'),
        imageLink('&#9;cid:x.png'),
        imageLink('&#10;cid:x.png'),
        imageLink('cid:x&#9;.png'),
        imageLink('cid:x\\y.png'),
        imageLink('%63id:x.png'),
        imageLink(`cid:${'a'.repeat(1030)}`)
    ]
    for (const source of refused) {
        await assert.rejects(openTemplate(source), (error: TemplateError) => error.code === 'ACTIVE_CONTENT')
    }
})

test('external image targets: only cid: is allowed', async () => {
    const schemes = ['file:///x.png', '\\\\host\\share\\x.png', '//host/x.png', 'http://x/y.png', 'https://x/y.png', 'ftp://x/y.png', 'smb://x/y.png',
        'mhtml:x', 'ms-excel:x', 'javascript:x', 'data:image/png;base64,AA', '../x.png', 'x.png', '']
    for (const target of schemes) {
        await assert.rejects(openTemplate(imageLink(target)), (error: TemplateError) => error.code === 'ACTIVE_CONTENT', target)
    }
    for (const target of ['cid:x', 'CID:x']) {
        const template = await openTemplate(imageLink(target))
        await template.close()
    }
})
