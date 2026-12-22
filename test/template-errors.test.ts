import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { image, openTemplate, readRows, TemplateError, XlsxReadError } from '../index'
import { buildPackage, collect, CT, fullTemplate, inline, MAIN_NS, rels, REL_NS, simpleTemplate, twoAreaTemplate } from './support/build-template'

const FULL_OPEN = { area: { sheet: 'Data', cell: 'A5' } } as { area: { sheet: string, cell: string } }
const TABLE_RELS = `<Relationship Id="rId1" Type="${REL_NS}/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId2" Type="${REL_NS}/table" Target="../tables/table1.xml"/>`
const SHEET_END = '</sheetData></worksheet>'

function messageHas(error: TemplateError, code: string, ...parts: string[]): true {
    assert.ok(error instanceof TemplateError, `not a TemplateError: ${error}`)
    assert.equal(error.code, code, error.message)
    for (let index = 0; index < parts.length; index++) assert.ok(error.message.includes(parts[index]), `"${parts[index]}" is not in: ${error.message}`)
    return true
}

function areaRow(extra = ''): string {
    return `<row r="5">${inline('A5', '{{date}}')}${inline('B5', '{{item}}')}${inline('C5', '{{qty}}')}${extra}</row>`
}

function withRows(rows: string, tail = SHEET_END, extra: Parameters<typeof fullTemplate>[0] = {}): Buffer {
    return fullTemplate({ sheet1Rows: rows, sheet1Tail: tail, ...extra })
}

function rejectsOpen(source: Buffer, code: string, ...parts: string[]): Promise<void> {
    return assert.rejects(openTemplate(source, FULL_OPEN), (error: TemplateError) => messageHas(error, code, ...parts))
}

function oneSheetTemplate(rows: string): Buffer {
    return buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml` },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>${rows}</sheetData></worksheet>`
        }
    })
}

test('NO_AREA: no marker, with the fix in the message', async () => {
    const source = oneSheetTemplate(`<row r="1">${inline('A1', 'Report')}</row>`)
    await assert.rejects(openTemplate(source), (error: TemplateError) => messageHas(error, 'NO_AREA', 'no area to fill', '{{key}}', 'Fix:', 'table', 'cell'))
})

test('a key that starts or ends with white space is not a marker', async () => {
    const texts = ['{{ date }}', '{{date }}', '{{ date}}', '{{\u00a0date}}', '{{date\u2003}}', '{{\u3000date}}', '{{ }}', '{{\u00a0}}', '{{  }}']
    for (let index = 0; index < texts.length; index++) {
        const source = oneSheetTemplate(`<row r="1">${inline('A1', texts[index])}</row>`)
        await assert.rejects(openTemplate(source), (error: TemplateError) => messageHas(error, 'NO_AREA'), texts[index])
    }
})

const INVISIBLE_ENDS = [0xad, 0x61c, 0x180e, 0x200b, 0x200c, 0x200d, 0x200e, 0x200f, 0x202a, 0x202e, 0x2060, 0x2064, 0x206f, 0xfeff]

test('a key that starts or ends with an invisible character is not a marker', async () => {
    for (let index = 0; index < INVISIBLE_ENDS.length; index++) {
        const hidden = String.fromCharCode(INVISIBLE_ENDS[index])
        const texts = [`{{${hidden}date}}`, `{{date${hidden}}}`, `{{${hidden}}}`, `{{items${hidden}.price}}`, `{{items.${hidden}price}}`]
        for (let position = 0; position < texts.length; position++) {
            const source = oneSheetTemplate(`<row r="1">${inline('A1', texts[position])}</row>`)
            await assert.rejects(openTemplate(source), (error: TemplateError) => messageHas(error, 'NO_AREA'), JSON.stringify(texts[position]))
        }
    }
})

test('an invisible character inside a key stays, and the characters next to the list are not in it', async () => {
    const keys = ['a.b\u200b.c', 'a.b.\u200bc', 'St. Name', 'a\u200cb', 'a\u00adb', '\u00acx\u00ae', '\u2010x\u2027', '\u2070x\u2070', '\ud83c\udff4\udb40\udc67\udb40\udc7f']
    for (let index = 0; index < keys.length; index++) {
        const template = await openTemplate(oneSheetTemplate(`<row r="1">${inline('A1', `{{${keys[index]}}}`)}</row>`))
        assert.deepEqual(template.markers.map(marker => marker.key), [keys[index]])
        await template.close()
    }
})

type FillWriter = ReturnType<Awaited<ReturnType<typeof openTemplate>>['createWriter']>

async function rejectsWrite(source: Buffer, write: (writer: FillWriter) => Promise<unknown>, check: (error: Error) => true, values?: Record<string, never>): Promise<void> {
    const template = await openTemplate(source)
    try {
        const writer = template.createWriter(collect().stream, { values })
        await assert.rejects(async () => {
            await write(writer)
            await writer.end()
        }, check)
    } finally {
        await template.close()
    }
}

test('TOO_MANY_CELLS: a row with more cells than the area', async () => {
    const source = oneSheetTemplate(`<row r="1">${inline('A1', '{{a}}')}${inline('B1', '{{b}}')}</row>`)
    await rejectsWrite(source, writer => writer.writeRows([{ cells: [{ value: 1 }, { value: 2 }, { value: 3 }] }]),
        error => messageHas(error as TemplateError, 'TOO_MANY_CELLS', 'The row has 3 cells, but the area has 2 columns (A to B).'))
})

test('UNSUPPORTED_FEATURE: a header row and a picture in the rows or in a single value', async () => {
    const source = oneSheetTemplate(`<row r="1">${inline('A1', '{{a}}')}</row>`)
    const picture = image(Buffer.from('not read'))
    await rejectsWrite(source, writer => writer.writeRows([{ header: true, cells: [{ value: 1 }] }]), error => messageHas(error as TemplateError, 'UNSUPPORTED_FEATURE', 'no header rows'))
    await rejectsWrite(source, writer => writer.writeObjects([{ a: picture }]), error => messageHas(error as TemplateError, 'UNSUPPORTED_FEATURE', 'Pictures in the rows'))
    const single = oneSheetTemplate(`<row r="1">${inline('A1', '{{logo}}')}</row><row r="2">${inline('A2', '{{a}}')}</row>`)
    await rejectsWrite(single, writer => writer.writeObjects([{ a: 1 }]), error => messageHas(error as TemplateError, 'UNSUPPORTED_FEATURE', 'Pictures in the cells'), { logo: picture as never })
})

test('LIMIT: a new date style on a template with the largest number of cell styles', async () => {
    const styles = `<?xml version="1.0"?><styleSheet xmlns="${MAIN_NS}"><cellXfs count="65490">${'<xf numFmtId="0"/>'.repeat(65490)}</cellXfs></styleSheet>`
    const source = buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml`, 'xl/styles.xml': `${CT}.spreadsheetml.styles+xml` },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL_NS}/styles" Target="styles.xml"/>`),
            'xl/styles.xml': styles,
            'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1">${inline('A1', '{{a}}')}</row></sheetData></worksheet>`
        }
    })
    await rejectsWrite(source, writer => writer.writeObjects([{ a: new Date(0) }]), error => {
        assert.ok(error instanceof XlsxReadError, String(error))
        assert.equal(error.code, 'LIMIT')
        assert.ok(error.message.includes('65490 different cell styles'), error.message)
        return true
    })
})

test('a key with white space after a dot is a single value', async () => {
    const template = await openTemplate(oneSheetTemplate(`<row r="1">${inline('A1', '{{St. Name}}')}</row><row r="2">${inline('A2', '{{a}}')}</row>`))
    const target = collect()
    const writer = template.createWriter(target.stream, { values: { 'St. Name': 'ok' } })
    await writer.writeObjects([{ a: 'x' }])
    await writer.end()
    await template.close()
    const rows: unknown[][] = []
    for await (const row of readRows(target.buffer())) rows.push(row.values)
    assert.deepEqual(rows, [['ok'], ['x']])
})

test('one rule for shared strings, inline strings, text results, single values and markers', async () => {
    const sheet = `<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>`
        + `<row r="2"><c r="A2" t="str"><v>{{ b }}</v></c><c r="B2" t="str"><v>{{x y}}</v></c></row>`
        + `<row r="3">${inline('A3', '{{ c }}')}${inline('B3', '{{p q}}')}${inline('C3', '{{\u3000d}}')}</row>`
        + `<row r="5">${inline('A5', '{{item}}')}</row>`
    const source = buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml`, 'xl/sharedStrings.xml': `${CT}.spreadsheetml.sharedStrings+xml` },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL_NS}/sharedStrings" Target="sharedStrings.xml"/>`),
            'xl/sharedStrings.xml': `<?xml version="1.0"?><sst xmlns="${MAIN_NS}" count="2" uniqueCount="2"><si><t>{{ a }}</t></si><si><t>{{first name}}</t></si></sst>`,
            'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>${sheet}</sheetData></worksheet>`
        }
    })
    const template = await openTemplate(source)
    const found = template.markers.map(marker => marker.key)
    assert.deepEqual(found, ['first name', 'x y', 'p q', 'item'])
    const target = collect()
    const writer = template.createWriter(target.stream, { values: { 'first name': 'a', 'x y': 'b', 'p q': 'c' } })
    await writer.writeObjects([{ item: 'one' }])
    await writer.end()
    await template.close()
})

test('a key with inner spaces is a marker, and markers lists it', async () => {
    const source = oneSheetTemplate(`<row r="1">${inline('A1', '{{first name}}')}${inline('B1', '{{ skipped }}')}${inline('C1', '{{a}}')}</row>`)
    const template = await openTemplate(source)
    assert.deepEqual(template.markers.map(marker => `${marker.cell}=${marker.key}`), ['A1=first name', 'C1=a'])
    await template.close()
})

test('NO_AREA: a table that does not exist lists the tables that do', async () => {
    await assert.rejects(openTemplate(fullTemplate(), { area: { table: 'Nope' } } as never), (error: TemplateError) => messageHas(error, 'NO_AREA', '"Nope"', 'Sales'))
})

test('NO_AREA: a sheet that does not exist lists the sheets, and a bad cell is named', async () => {
    await assert.rejects(openTemplate(fullTemplate(), { area: { sheet: 'Nope', cell: 'A5' } } as never), (error: TemplateError) => messageHas(error, 'NO_AREA', '"Nope"', 'Data', 'Summary'))
    await assert.rejects(openTemplate(fullTemplate(), { area: { sheet: 'Data', cell: 'five' } } as never), (error: TemplateError) => messageHas(error, 'NO_AREA', '"five"', 'A5'))
})

test('BAD_AREA: plain keys in two rows name both rows', async () => {
    const source = oneSheetTemplate(`<row r="3">${inline('A3', '{{a}}')}</row><row r="7">${inline('A7', '{{b}}')}</row>`)
    const template = await openTemplate(source)
    assert.throws(() => template.createWriter(collect().stream), (error: TemplateError) => messageHas(error, 'BAD_AREA', 'more than one row', 'row 3', 'row 7', 'Fix:', 'values'))
    await template.close()
})

test('BAD_AREA: a merge across the area row names the range', async () => {
    const source = withRows(areaRow(), '</sheetData><mergeCells count="1"><mergeCell ref="A5:A6"/></mergeCells></worksheet>')
    await rejectsOpen(source, 'BAD_AREA', 'A5:A6', 'cross the area row 5', 'Fix:')
})

test('BAD_AREA: two named areas in the same row', async () => {
    const source = oneSheetTemplate(`<row r="5">${inline('A5', '{{one.a}}')}${inline('B5', '{{two.b}}')}</row>`)
    const template = await openTemplate(source)
    assert.throws(() => template.createWriter(collect().stream), (error: TemplateError) => messageHas(error, 'BAD_AREA', '"one"', '"two"', 'same row 5', 'side by side'))
    await template.close()
})

test('BAD_AREA: a single value in the area row names the cell', async () => {
    const source = oneSheetTemplate(`<row r="5">${inline('A5', '{{a}}')}${inline('B5', '{{title}}')}</row>`)
    const template = await openTemplate(source)
    assert.throws(() => template.createWriter(collect().stream, { values: { title: 'x' } }), (error: TemplateError) => messageHas(error, 'BAD_AREA', 'B5', '{{title}}', 'area row'))
    await template.close()
})

test('MISSING_VALUE: names the key and the fix', async () => {
    const source = oneSheetTemplate(`<row r="2">${inline('A2', '{{customer}}')}</row><row r="5">${inline('A5', '{{rows.item}}')}</row>`)
    const template = await openTemplate(source, { area: { sheet: 'Data', cell: 'A5' } } as never)
    assert.throws(() => template.createWriter(collect().stream), (error: TemplateError) => messageHas(error, 'MISSING_VALUE', '{{customer}}', 'values', 'Fix:'))
    assert.throws(() => template.createWriter(collect().stream, { values: { customer: undefined } }), (error: TemplateError) => messageHas(error, 'MISSING_VALUE', '{{customer}}'))
    await template.close()
})

test('AREA_ORDER: writing to an earlier area after a later one names both areas', async () => {
    const template = await openTemplate(twoAreaTemplate())
    const writer = template.createWriter(collect().stream)
    await writer.area('costs').writeObjects([{ item: 'a', amount: 1 }])
    await assert.rejects(writer.area('sales').writeObjects([{ item: 'b', amount: 2 }]), (error: TemplateError) => messageHas(error, 'AREA_ORDER', '"sales"', '"costs"', 'order of the sheets'))
    await writer.abort(new Error('done'))
    await template.close()
})

test('NO_KEYS: names writeRows as the way out', async () => {
    const template = await openTemplate(oneSheetTemplate(`<row r="1">${inline('A1', 'a')}</row>`), { area: { sheet: 'Data', cell: 'A1' } } as never)
    const writer = template.createWriter(collect().stream)
    await assert.rejects(writer.writeObjects([{ a: 1 }]), (error: TemplateError) => messageHas(error, 'NO_KEYS', 'no keys', 'writeRows', 'Fix:'))
    await template.close()
})

test('UNKNOWN_KEYS: lists the keys of the object and of the area', async () => {
    const template = await openTemplate(await simpleTemplate())
    const writer = template.createWriter(collect().stream)
    await assert.rejects(writer.writeObjects([{ wrong: 1, other: 2 }]), (error: TemplateError) => messageHas(error, 'UNKNOWN_KEYS', 'wrong, other', 'date, item, qty', 'Fix:'))
    await template.close()
})

test('MACROS: a macro-enabled main type and a vbaProject part both refuse', async () => {
    await assert.rejects(openTemplate(fullTemplate({ mainType: `${CT}.spreadsheetml.sheet.macroEnabled.main+xml` }), FULL_OPEN), (error: TemplateError) => messageHas(error, 'MACROS', '.xlsm', 'Fix:', '.xlsx'))
    await assert.rejects(openTemplate(fullTemplate({ extraParts: { 'xl/vbaProject.bin': 'x' } }), FULL_OPEN), (error: TemplateError) => messageHas(error, 'MACROS', 'macros'))
})

test('ACTIVE_CONTENT: names the part and the option that allows it', async () => {
    const source = fullTemplate({
        extraParts: { 'xl/externalLinks/externalLink1.xml': `<?xml version="1.0"?><externalLink xmlns="${MAIN_NS}"><externalBook/></externalLink>` },
        extraOverrides: { 'xl/externalLinks/externalLink1.xml': `${CT}.spreadsheetml.externalLink+xml` }
    })
    await rejectsOpen(source, 'ACTIVE_CONTENT', 'externalLink1', 'active content', 'allowActiveContent: true', 'Fix:')
})

test('CLOSED: a writer of a closed template fails with CLOSED and the message of the template', async () => {
    const template = await openTemplate(await simpleTemplate())
    const writer = template.createWriter(collect().stream)
    await writer.writeObjects([{ date: 1, item: 'a', qty: 1 }])
    await template.close()
    await assert.rejects(writer.writeObjects([{ date: 2 }]), (error: XlsxReadError) => error instanceof XlsxReadError && error.code === 'CLOSED' && error.message.includes('template is closed'))
    assert.throws(() => template.createWriter(collect().stream), (error: XlsxReadError) => error.code === 'CLOSED' && error.message.includes('The template is closed'))
})

test('UNSUPPORTED_FEATURE: an array formula over several cells in the area row', async () => {
    await rejectsOpen(withRows(areaRow('<c r="D5"><f t="array" ref="D5:D6">1</f></c>')), 'UNSUPPORTED_FEATURE', 'array formula', 'D5', '"Data"', 'Fix:')
})

test('UNSUPPORTED_FEATURE: vm and cm in the area row', async () => {
    await rejectsOpen(withRows(areaRow('<c r="D5" vm="1"><v>1</v></c>')), 'UNSUPPORTED_FEATURE', 'D5', 'vm or cm', 'Fix:')
    await rejectsOpen(withRows(areaRow('<c r="D5" cm="1"><f>1</f><v>1</v></c>')), 'UNSUPPORTED_FEATURE', 'D5', 'vm or cm')
})

test('UNSUPPORTED_FEATURE: a data table', async () => {
    const source = withRows(areaRow() + '<row r="6"><c r="B6"><f t="dataTable" ref="B6:B7" dt2D="0" dtr="0" r1="A1"/><v>1</v></c></row>')
    await rejectsOpen(source, 'UNSUPPORTED_FEATURE', 'B6', 'data table', 'Fix:')
})

test('UNSUPPORTED_FEATURE: a query table', async () => {
    const table = `<?xml version="1.0"?><table xmlns="${MAIN_NS}" id="1" name="Sales" displayName="Sales" ref="A4:C5" tableType="queryTable"><tableColumns count="1"><tableColumn id="1" name="date"/></tableColumns></table>`
    await rejectsOpen(fullTemplate({ extraParts: { 'xl/tables/table1.xml': table } }), 'UNSUPPORTED_FEATURE', 'Sales', 'query table', 'Fix:')
})

test('UNSUPPORTED_FEATURE: a chartex part that reads the sheet of the area', async () => {
    const chartEx = `<?xml version="1.0"?><cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series><cx:data><cx:numDim type="val"><cx:f>Data!$C$5:$C$5</cx:f></cx:numDim></cx:data></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>`
    const source = fullTemplate({ extraParts: { 'xl/charts/chartEx1.xml': chartEx }, extraOverrides: { 'xl/charts/chartEx1.xml': 'application/vnd.ms-office.chartex+xml' } })
    await rejectsOpen(source, 'UNSUPPORTED_FEATURE', 'chartEx1', 'newer chart type', 'Fix:')
})

test('UNSUPPORTED_FEATURE: a pivot cache that reads the sheet of the area', async () => {
    const cache = `<?xml version="1.0"?><pivotCacheDefinition xmlns="${MAIN_NS}"><cacheSource type="worksheet"><worksheetSource ref="A4:C8" sheet="data"/></cacheSource></pivotCacheDefinition>`
    const source = fullTemplate({ extraParts: { 'xl/pivotCache/pivotCacheDefinition1.xml': cache }, extraOverrides: { 'xl/pivotCache/pivotCacheDefinition1.xml': `${CT}.spreadsheetml.pivotCacheDefinition+xml` } })
    await rejectsOpen(source, 'UNSUPPORTED_FEATURE', 'pivotCacheDefinition1', '"data"', 'Fix:')
})

test('UNSUPPORTED_FEATURE: a sparkline at or below the area row', async () => {
    const extension = '<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
        + '<x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Data!A5:C5</xm:f><xm:sqref>D7</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>'
    await rejectsOpen(withRows(areaRow(), `</sheetData>${extension}</worksheet>`), 'UNSUPPORTED_FEATURE', 'sparkline', 'D7', 'area row 5', 'Move the sparkline')
})

test('UNSUPPORTED_FEATURE: scenarios and dataConsolidate', async () => {
    await rejectsOpen(withRows(areaRow(), '</sheetData><scenarios><scenario name="a" count="0"/></scenarios></worksheet>'), 'UNSUPPORTED_FEATURE', 'scenarios element', '"Data"')
    await rejectsOpen(withRows(areaRow(), '</sheetData><dataConsolidate function="sum"/></worksheet>'), 'UNSUPPORTED_FEATURE', 'dataConsolidate element', '"Data"')
})

test('UNSUPPORTED_FEATURE: an oleObjects or controls element', async () => {
    await rejectsOpen(withRows(areaRow(), '</sheetData><oleObjects><oleObject progId="x" shapeId="1"/></oleObjects></worksheet>'), 'UNSUPPORTED_FEATURE', 'oleObjects', 'OLE object', 'Remove it')
    await rejectsOpen(withRows(areaRow(), '</sheetData><controls><control shapeId="1"/></controls></worksheet>'), 'UNSUPPORTED_FEATURE', '(controls)', 'form control')
})

test('UNSUPPORTED_FEATURE: a worksheet relationship to a pivot table, a query table, an OLE object or a control', async () => {
    const kinds = ['pivotTable', 'queryTable', 'oleObject', 'ctrlProp', 'control', 'activeXControl']
    for (let index = 0; index < kinds.length; index++) {
        const relationship = `<Relationship Id="rId1" Type="${REL_NS}/${kinds[index]}" Target="../other/part1.xml"/>`
        const source = withRows(areaRow(), SHEET_END, { sheet1Rels: relationship, extraParts: { 'xl/other/part1.xml': '<x/>' } })
        await assert.rejects(openTemplate(source, { ...FULL_OPEN, allowActiveContent: true }), (error: TemplateError) => messageHas(error, 'UNSUPPORTED_FEATURE', kinds[index], '"Data"', 'Fix:'), kinds[index])
    }
})

test('UNSUPPORTED_FEATURE: a comment or a threaded comment at or below the area row', async () => {
    const comments = `<comments xmlns="${MAIN_NS}"><authors><author>a</author></authors><commentList><comment ref="A6" authorId="0"><text><t>x</t></text></comment></commentList></comments>`
    const threaded = `<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="B5" id="{1}"><text>x</text></threadedComment></ThreadedComments>`
    const rel = (type: string) => `${TABLE_RELS}<Relationship Id="rId9" Type="${type}" Target="../c1.xml"/>`
    await rejectsOpen(withRows(areaRow(), undefined, { sheet1Rels: rel(`${REL_NS}/comments`), extraParts: { 'xl/c1.xml': comments }, extraOverrides: { 'xl/c1.xml': `${CT}.spreadsheetml.comments+xml` } }),
        'UNSUPPORTED_FEATURE', 'comment in A6', 'area row 5', 'xl/c1.xml', 'Fix:')
    await rejectsOpen(withRows(areaRow(), undefined, { sheet1Rels: rel('http://schemas.microsoft.com/office/2017/10/relationships/threadedComment'), extraParts: { 'xl/c1.xml': threaded } }),
        'UNSUPPORTED_FEATURE', 'comment in B5', 'area row 5')
})

test('UNSUPPORTED_FEATURE: a 3-D reference that includes the sheet of an area', async () => {
    const sheet2 = `<worksheet xmlns="${MAIN_NS}"><sheetData><row r="1"><c r="A1"><f>SUM(Data:Summary!A1:A9)</f></c></row></sheetData></worksheet>`
    await rejectsOpen(fullTemplate({ sheet2 }), 'UNSUPPORTED_FEATURE', '3-D reference', 'cell A1', 'Fix:')
})

test('UNSUPPORTED_FEATURE: a relative reference of a rule to an area on a later sheet', async () => {
    const first = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="5">${inline('A5', '{{a.x}}')}</row></sheetData><conditionalFormatting sqref="A1:A3"><cfRule type="expression" priority="1"><formula>Second!B6&gt;1</formula></cfRule></conditionalFormatting></worksheet>`
    const second = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="5">${inline('A5', '{{b.y}}')}</row><row r="6"><c r="B6"><v>1</v></c></row></sheetData></worksheet>`
    const source = buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml`, 'xl/worksheets/sheet2.xml': `${CT}.spreadsheetml.worksheet+xml` },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="First" sheetId="1" r:id="rId1"/><sheet name="Second" sheetId="2" r:id="rId2"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL_NS}/worksheet" Target="worksheets/sheet2.xml"/>`),
            'xl/worksheets/sheet1.xml': first,
            'xl/worksheets/sheet2.xml': second
        }
    })
    await assert.rejects(openTemplate(source), (error: TemplateError) => messageHas(error, 'UNSUPPORTED_FEATURE', 'relative reference', 'B6', 'A1:A3', 'absolute', 'earlier sheet'))
})

test('UNSUPPORTED_FEATURE: a relative reference to a row below the area, in the area row', async () => {
    const source = withRows(areaRow('<c r="D5"><f>B9</f></c>') + '<row r="9"><c r="B9"><v>1</v></c></row>')
    await rejectsOpen(source, 'UNSUPPORTED_FEATURE', 'D5', 'relative reference', 'B9', 'absolute')
})

test('UNSUPPORTED_FEATURE: a second, empty mergeCells element when the fill adds merges', async () => {
    const tail = '</sheetData><mergeCells count="1"><mergeCell ref="A5:B5"/></mergeCells><mergeCells/></worksheet>'
    const source = withRows(`<row r="5">${inline('A5', '{{date}}')}${inline('C5', '{{qty}}')}</row>`, tail)
    const template = await openTemplate(source, FULL_OPEN)
    const writer = template.createWriter(collect().stream, { values: { customer: 'x' } })
    await assert.rejects(async () => {
        await writer.writeObjects([{ date: 1, qty: 1 }, { date: 2, qty: 2 }])
        await writer.end()
    }, (error: TemplateError) => messageHas(error, 'UNSUPPORTED_FEATURE', 'empty mergeCells'))
    await template.close()
})
