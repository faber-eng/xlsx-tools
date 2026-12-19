import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { strFromU8, unzipSync } from 'fflate'
import { openTemplate, TemplateError, XlsxReadError } from '../index'
import { buildPackage, collect, CT, fullTemplate, inline, MAIN_NS, rels, REL_NS } from './support/build-template'

const WORKSHEET_TYPE = `${CT}.spreadsheetml.worksheet+xml`
const SECOND_SHEET = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1"><c r="B6" t="n"><f t="dataTable" ref="B6:B7" dt2D="0" dtr="0" r1="A1"/><v>41</v></c><c r="C6"><v>42</v></c></row></sheetData></worksheet>`

function workbook(rows: string, options: { tail?: string, names?: string, second?: boolean } = {}): Buffer {
    const sheets = '<sheet name="Data" sheetId="1" r:id="rId1"/>' + (options.second === true ? '<sheet name="Other" sheetId="2" r:id="rId2"/>' : '')
    const relations = `<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>` + (options.second === true ? `<Relationship Id="rId2" Type="${REL_NS}/worksheet" Target="worksheets/sheet2.xml"/>` : '')
    const parts: Record<string, string> = {
        'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets>${sheets}</sheets>${options.names ?? ''}<calcPr calcId="1"/></workbook>`,
        'xl/_rels/workbook.xml.rels': rels(relations),
        'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheetData>${rows}</sheetData>${options.tail ?? ''}</worksheet>`
    }
    const overrides: Record<string, string> = { 'xl/worksheets/sheet1.xml': WORKSHEET_TYPE }
    if (options.second === true) {
        parts['xl/worksheets/sheet2.xml'] = SECOND_SHEET
        overrides['xl/worksheets/sheet2.xml'] = WORKSHEET_TYPE
    }
    return buildPackage({ overrides, parts })
}

type Writer = ReturnType<Awaited<ReturnType<typeof openTemplate>>['createWriter']>

async function fill(source: Buffer, write: (writer: Writer) => Promise<void>): Promise<Record<string, string>> {
    const template = await openTemplate(source)
    try {
        const sink = collect()
        const writer = template.createWriter(sink.stream)
        await write(writer)
        await writer.end()
        const files: Record<string, string> = {}
        for (const [name, bytes] of Object.entries(unzipSync(sink.buffer()))) files[name] = strFromU8(bytes)
        return files
    } finally {
        await template.close()
    }
}

test('a cell with its value before the formula is refused at open, with or without a type', async () => {
    for (const attribute of ['', ' t="str"', ' t="b"']) {
        const rows = `<row r="5">${inline('A5', '{{a}}')}</row><row r="6"><c r="B6"${attribute}><v>9</v><f>B5</f></c></row>`
        await assert.rejects(openTemplate(workbook(rows), { area: { sheet: 'Data', cell: 'A5' } }),
            (error: XlsxReadError) => error.code === 'BAD_XML' && error.message.includes('Cell B6') && error.message.includes('Data'), attribute)
    }
})

test('a cell with the formula before the value passes, and a value without a formula keeps its type', async () => {
    const rows = `<row r="1"><c r="A1" t="str"><f>B5</f><v>old</v></c>`
        + `<c r="C1" t="b"><f>1=1</f><v>1</v></c>`
        + `<c r="D1" t="str"><v>keep</v></c><c r="E1" t="str"><v>old</v><is><t>x</t></is></c></row>`
        + `<row r="5">${inline('A5', '{{a}}')}</row>`
    const files = await fill(workbook(rows), async writer => { await writer.writeObjects([{ a: 1 }, { a: 2 }]) })
    const sheet = files['xl/worksheets/sheet1.xml']
    assert.ok(sheet.includes('<c r="A1"><f>B5</f></c>'), sheet)
    assert.ok(sheet.includes('<c r="C1"><f>1=1</f></c>'), sheet)
    assert.ok(sheet.includes('<c r="D1" t="str"><v>keep</v></c>'), sheet)
    assert.ok(sheet.includes('<c r="E1" t="str"><v>old</v><is>'), sheet)
})

test('a chartex part that names the sheet of an area is refused also when its range does not move', async () => {
    const chartEx = `<?xml version="1.0"?><cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series><cx:data><cx:numDim type="val"><cx:f>Data!$C$1:$C$3</cx:f><cx:lvl ptCount="1"><cx:pt idx="0">9</cx:pt></cx:lvl></cx:numDim></cx:data></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>`
    const source = fullTemplate({ extraParts: { 'xl/charts/chartEx1.xml': chartEx }, extraOverrides: { 'xl/charts/chartEx1.xml': 'application/vnd.ms-office.chartex+xml' } })
    await assert.rejects(openTemplate(source, { area: { sheet: 'Data', cell: 'A5' } }), (error: TemplateError) => error.code === 'UNSUPPORTED_FEATURE' && error.message.includes('chartEx1'))
})

test('a data table cell on a rewritten sheet that has no area loses its cached value', async () => {
    const rows = `<row r="1"><c r="A1"><f>SUM(Data!A5:A5)</f></c></row><row r="5">${inline('A5', '{{a}}')}</row>`
    const files = await fill(workbook(rows, { second: true }), async writer => { await writer.writeObjects([{ a: 1 }, { a: 2 }]) })
    const other = files['xl/worksheets/sheet2.xml']
    assert.ok(!other.includes('<v>41</v>'), other)
    assert.ok(other.includes('<v>42</v>'), other)
    assert.ok(other.includes('<c r="B6"><f t="dataTable"'), other)
})

test('hidden names: a name with nine digits makes no duplicate, and a name at the largest number gives LIMIT', async () => {
    const rows = `<row r="1"><c r="A1"><f>SUM(A5:A5)</f></c><c r="B1"><f>A5</f></c></row><row r="5">${inline('A5', '{{a}}')}</row>`
    const near = await fill(workbook(rows, { names: '<definedNames><definedName name="_fill_999999999">Data!$A$1</definedName></definedNames>' }), async writer => { await writer.writeObjects([{ a: 1 }, { a: 2 }]) })
    assert.ok(near['xl/workbook.xml'].includes('name="_fill_1000000000" hidden="1"'))
    const names = near['xl/workbook.xml'].match(/name="_fill_\d+"/g) as string[]
    assert.equal(new Set(names).size, names.length)

    const limit = workbook(rows, { names: '<definedNames><definedName name="_fill_999999999999999">Data!$A$1</definedName></definedNames>' })
    const template = await openTemplate(limit)
    const writer = template.createWriter(collect().stream)
    await assert.rejects(async () => {
        await writer.writeObjects([{ a: 1 }, { a: 2 }])
        await writer.end()
    }, (error: XlsxReadError) => error.code === 'LIMIT' && error.message.includes('_fill_'))
    await template.close()
})

test('hyperlinks that all leave the sheet are dropped when the writer adds a new mergeCells element', async () => {
    const rows = `<row r="1">${inline('A1', 'x')}</row><row r="5">${inline('A5', '{{a}}')}${inline('B5', '{{b}}')}</row>`
    const tail = '<hyperlinks><hyperlink ref="A1048576" location="Data!A1"/></hyperlinks><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/>'
    const files = await fill(workbook(rows, { tail }), async writer => {
        await writer.writeRows([{ cells: [{ value: 'a', colspan: 2 }] }, { cells: [{ value: 'b', colspan: 2 }] }])
    })
    const sheet = files['xl/worksheets/sheet1.xml']
    const after = sheet.substring(sheet.indexOf('</sheetData>'))
    assert.ok(after.startsWith('</sheetData><mergeCells count="2">'), after)
    assert.ok(!after.includes('hyperlink'), after)
    assert.ok(after.includes('<pageMargins'), after)
})

test('a formula cell with more than 4 MiB of comments between the cell tag and the formula is a LIMIT error', async () => {
    const comments = '<!--c-->'.repeat(Math.ceil(4194304 / 8) + 1000)
    const rows = `<row r="1"><c r="B1" t="str">${comments}<f>A5</f><v>old</v></c></row><row r="5">${inline('A5', '{{item}}')}</row>`
    await assert.rejects(
        async () => {
            const template = await openTemplate(workbook(rows))
            try {
                const writer = template.createWriter(collect().stream)
                await writer.writeObjects([{ item: 'x' }])
                await writer.end()
            } finally {
                await template.close()
            }
        },
        (error: unknown) => error instanceof XlsxReadError && error.code === 'LIMIT' && error.message.includes('more than 4194304 characters after a held tag')
    )
})
