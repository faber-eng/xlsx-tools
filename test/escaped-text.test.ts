import './support/own-temporary-folder'
import { after, test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { strFromU8, unzipSync } from 'fflate'
import XlsxTools, {
    createXlsxWriter, csvToXlsx, formula, FormulaValue, link, openTemplate, openWorkbook, TemplateError, XlsxWriter, XlsxWriterOptions
} from '../index'
import { decodeEscapes } from '../src/read-values'
import { escapeExcelText, escapeForms } from '../src/xml'
import { buildPackage, collect, CT, inline, MAIN_NS, rels, REL_NS, STYLES } from './support/build-template'
import { cpuTimed } from './support/cpu-time'
import { colorPng } from './support/real-image'

const workFolder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-escaped-'))
after(() => fs.rmSync(workFolder, { recursive: true, force: true }))

const FORMS = [
    '_x0041_', '_x005F_x0041_', '_x00e9_', '_x00E9_', '_x000d_', '_X0041_', '_x0041_x0042_', '_x005F_', '__x0041_', '_xD83D__xDE00_',
    '_x041_', '_x00041_', '_x005F_x005F_x0041_', '_xD800_', '_x0000_', '_xFFFF_', '_x005F_x0041_x0042_', '_x00G1_', '_x005f_x0041_',
    '_x0041__x0042_', 'a_x0041_b', 'file_x0020_name', 'x_x0041_&<"y">', '_x00_x0041_41_', '_x00\u000141_', '_x00\ud80041_', '_x', 'plain'
]
const INVALID = /\u0001|\ud800(?![\udc00-\udfff])/g
const EXPECTED = FORMS.map(form => form.replace(INVALID, ''))
const HTML_FORMS = FORMS.filter((form, index) => form === EXPECTED[index])

async function written(options: XlsxWriterOptions, run: (writer: XlsxWriter) => Promise<void>): Promise<Buffer> {
    const sink = collect()
    const writer = createXlsxWriter(sink.stream, options)
    await run(writer)
    await writer.end()
    return sink.buffer()
}

function part(file: Buffer, name: string): string {
    return strFromU8(unzipSync(file)[name])
}

async function columnOf(file: Buffer, column = 0, sheet = 0, skip = 0): Promise<unknown[]> {
    const workbook = await openWorkbook(file)
    const values: unknown[] = []
    for await (const row of workbook.rows(sheet, { formulas: true })) values.push(row.values[column])
    await workbook.close()
    return values.slice(skip)
}

function resultOf(value: unknown): unknown {
    return value instanceof FormulaValue ? value.result : value
}

function unescapeXmlText(text: string): string {
    return text.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&')
}

test('the escape is _x005F_ before each form that Excel decodes, and only there', () => {
    assert.equal(escapeExcelText('a_x0041_b'), 'a_x005F_x0041_b')
    assert.equal(escapeExcelText('_x0041_x0042_'), '_x005F_x0041_x005F_x0042_')
    assert.equal(escapeExcelText('_x005F_'), '_x005F_x005F_')
    assert.equal(escapeExcelText('_x00e9_ _x00E9_'), '_x005F_x00e9_ _x005F_x00E9_')
    for (const same of ['_X0041_', '_x041_', '_x00041_', '_x00G1_', '_x0041', 'x0041_', '_x', 'a_b']) assert.equal(escapeExcelText(same), same)
    for (let index = 0; index < FORMS.length; index++) {
        assert.equal(decodeEscapes(unescapeXmlText(escapeExcelText(FORMS[index]))), EXPECTED[index], FORMS[index])
    }
    assert.equal(decodeEscapes(escapeForms('_x0041_x0042_')), '_x0041_x0042_')
})

test('writeRows, writeHeader, writeObjects and HTML keep each text', async () => {
    const file = await written({}, async writer => {
        await writer.writeHeader([{ cells: FORMS.map(value => ({ value })) }])
        await writer.writeRows(FORMS.map(value => ({ cells: [{ value, type: 'text' as const }] })))
        await writer.addSheet('objects')
        await writer.writeObjects(FORMS.map(value => ({ _x0041_: value })))
        await writer.addSheet('html')
        for (const value of HTML_FORMS) await writer.writeChunk(`<tr><td data-type="text">${value.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</td></tr>`)
    })
    const workbook = await openWorkbook(file)
    const first = await workbook.rows(0).toArray()
    assert.deepEqual(first[0].values, EXPECTED)
    await workbook.close()
    assert.deepEqual(await columnOf(file, 0, 0, 1), EXPECTED)
    assert.deepEqual(await columnOf(file, 0, 1), ['_x0041_', ...EXPECTED])
    assert.deepEqual(await columnOf(file, 0, 2), HTML_FORMS)
})

test('the old functions and a stream of HTML keep each text', async () => {
    const file = await XlsxTools.convertToBuffer('<table><tr><td>a_x0041_b</td><td>file_x0020_name</td></tr></table>')
    const workbook = await openWorkbook(file)
    assert.deepEqual((await workbook.rows(0).toArray())[0].values, ['a_x0041_b', 'file_x0020_name'])
    await workbook.close()
})

test('the packed rows of a CSV conversion keep each text', async () => {
    const lines = FORMS.slice(0, 20).map(value => `${value},,,,${value}`).join('\n')
    const sink = collect()
    await csvToXlsx(Buffer.from(lines), sink.stream, { delimiter: ',', header: false, typed: false } as never)
    assert.deepEqual(await columnOf(sink.buffer(), 4), FORMS.slice(0, 20))
    assert.deepEqual(await columnOf(sink.buffer(), 0), FORMS.slice(0, 20))
})

test('a formula keeps its quoted texts and its text result', async () => {
    const quoted = (text: string): string => `"${text.replace(/"/g, '""')}"`
    const file = await written({}, async writer => {
        await writer.writeObjects(FORMS.map((value, index) => ({ a: formula(`T(${quoted(value)})`, value), b: link(`https://example.com/${index}_x0020_`, value) })))
    })
    const workbook = await openWorkbook(file)
    const rows = await workbook.rows(0, { formulas: true }).toArray()
    await workbook.close()
    for (let index = 0; index < FORMS.length; index++) {
        const [a, b] = rows[index + 1].values as FormulaValue[]
        assert.equal(a.formula, `T(${quoted(EXPECTED[index])})`, FORMS[index])
        assert.equal(a.result, EXPECTED[index], FORMS[index])
        assert.equal(b.formula, `HYPERLINK("https://example.com/${index}_x0020_",${quoted(EXPECTED[index])})`, FORMS[index])
    }
    assert.match(part(file, 'xl/worksheets/sheet1.xml'), /<f>T\(&quot;_x005F_x0041_&quot;\)<\/f><v>_x005F_x0041_<\/v>/)
})

test('sheet names, the filter name, lists, rules, formats, series names keep their text, and titles and alternative text need no escape', async () => {
    const file = await written({
        sheetName: 'a_x0041_b', autoFilter: true,
        conditionalFormats: [
            { type: 'cellValue', range: 'A2:A3', operator: 'equal', value: { formula: '"_x0041_"' }, style: { color: '#ff0000' } },
            { type: 'colorScale', range: 'B2:B3', min: { type: 'formula', value: { formula: 'LEN("_x0042_")' }, color: '#ff0000' }, max: { color: '#00ff00' } }
        ]
    }, async writer => {
        await writer.writeHeader([{ cells: [{ value: 'x', list: ['_x0041_', 'b'] }, { value: 'y', listFormula: `'a_x0041_b'!$A$1:$A$2` }] }])
        await writer.writeRows([{ cells: [{ value: 1, style: { numberFormat: '"_x0041_"0' } }, { value: 2 }] }])
        await writer.addImage(colorPng(2, 2, 200), { cell: 'D1', alt: '_x0041_' })
        await writer.addChart({ cell: 'F1', type: 'column', title: '_x0041_', xAxisTitle: '_x0042_', numberFormat: '"_x0043_"0', series: [{ values: 'B', name: '_x0044_' }, { values: 'B' }] })
    })
    const sheet = part(file, 'xl/worksheets/sheet1.xml')
    assert.match(sheet, /<formula1>&quot;_x005F_x0041_,b&quot;<\/formula1>/)
    assert.match(sheet, /<formula1>'a_x005F_x0041_b'!\$A\$1:\$A\$2<\/formula1>/)
    assert.match(sheet, /<formula>&quot;_x005F_x0041_&quot;<\/formula>/)
    assert.match(sheet, /<cfvo type="formula" val="LEN\(&quot;_x005F_x0042_&quot;\)"\/>/)
    const workbookPart = part(file, 'xl/workbook.xml')
    assert.match(workbookPart, /<sheet name="a_x005F_x0041_b"/)
    assert.match(workbookPart, />'a_x005F_x0041_b'!\$A\$1:\$B\$2</)
    assert.match(part(file, 'xl/styles.xml'), /formatCode="&quot;_x005F_x0041_&quot;0"/)
    const chart = part(file, 'xl/charts/chart1.xml')
    assert.match(chart, /<a:t>_x0041_<\/a:t>/)
    assert.match(chart, /<a:t>_x0042_<\/a:t>/)
    assert.match(chart, /formatCode="&quot;_x005F_x0043_&quot;0"/)
    assert.match(chart, /<c:v>_x005F_x0044_<\/c:v>/)
    assert.match(chart, /<c:f>'a_x0041_b'!\$B\$2:\$B\$2<\/c:f>/)
    assert.match(part(file, 'xl/drawings/drawing1.xml'), /descr="_x0041_"/)
    const workbook = await openWorkbook(file)
    assert.equal(workbook.sheets[0].name, 'a_x0041_b')
    assert.equal((await workbook.rows('a_x0041_b').toArray()).length, 2)
    await workbook.close()
})

test('a workbook with a password keeps each text', async () => {
    const target = path.join(workFolder, 'password.xlsx')
    const writer = createXlsxWriter(target, { password: 'secret' })
    await writer.writeRows(FORMS.map(value => ({ cells: [{ value, type: 'text' as const }] })))
    await writer.end()
    const workbook = await openWorkbook(target, { password: 'secret' })
    assert.deepEqual((await workbook.rows(0).toArray()).map(row => row.values[0]), EXPECTED)
    await workbook.close()
})

const WORKSHEET = `${CT}.spreadsheetml.worksheet+xml`

function handPackage(sheetName: string, sheet: string, extra: { shared?: string, workbookNames?: string } = {}): Buffer {
    const parts: Record<string, string> = {
        'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="${sheetName}" sheetId="1" r:id="rId1"/></sheets>${extra.workbookNames ?? ''}</workbook>`,
        'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL_NS}/styles" Target="styles.xml"/>`
            + (extra.shared === undefined ? '' : `<Relationship Id="rId3" Type="${REL_NS}/sharedStrings" Target="sharedStrings.xml"/>`)),
        'xl/styles.xml': STYLES,
        'xl/worksheets/sheet1.xml': sheet
    }
    const overrides: Record<string, string> = { 'xl/worksheets/sheet1.xml': WORKSHEET, 'xl/styles.xml': `${CT}.spreadsheetml.styles+xml` }
    if (extra.shared !== undefined) {
        parts['xl/sharedStrings.xml'] = `<?xml version="1.0"?><sst xmlns="${MAIN_NS}">${extra.shared}</sst>`
        overrides['xl/sharedStrings.xml'] = `${CT}.spreadsheetml.sharedStrings+xml`
    }
    return buildPackage({ parts, overrides })
}

const RUNS = '<r><t>_x00</t></r><r><t>41_</t></r><r><t>_x0042_</t></r>'

test('the reader decodes each run of a text alone, as Excel does, and sheet names', async () => {
    const source = handPackage('s_x005F_x0041_', `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1">`
        + `<c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr"><is>${RUNS}</is></c><c r="C1" t="s"><v>1</v></c><c r="D1" t="str"><v>_x00e9_</v></c>`
        + '</row></sheetData></worksheet>', { shared: `<si>${RUNS}</si><si><t>_x005F_x0041_</t></si>` })
    const workbook = await openWorkbook(source)
    assert.equal(workbook.sheets[0].name, 's_x0041_')
    assert.deepEqual((await workbook.rows('s_x0041_').toArray())[0].values, ['_x0041_B', '_x0041_B', '_x0041_', '\u00e9'])
    await workbook.close()
})

async function filled(source: Buffer, values: Record<string, unknown>, rows: Record<string, unknown>[], openOptions: Parameters<typeof openTemplate>[1] = {}): Promise<Buffer> {
    const template = await openTemplate(source, openOptions)
    const sink = collect()
    const writer = template.createWriter(sink.stream, { values })
    await writer.writeObjects(rows)
    await writer.end()
    await template.close()
    return sink.buffer()
}

function templateSheet(prefix: string): string {
    const p = prefix === '' ? '' : `${prefix}:`
    const namespace = prefix === '' ? `xmlns="${MAIN_NS}"` : `xmlns:${prefix}="${MAIN_NS}"`
    const cell = (reference: string, type: string, body: string): string => `<${p}c r="${reference}"${type}>${body}</${p}c>`
    const text = (reference: string, runs: string): string => cell(reference, ' t="inlineStr"', `<${p}is>${runs.replace(/(<\/?)/g, `$1${p}`)}</${p}is>`)
    return `<?xml version="1.0"?><${p}worksheet ${namespace}><${p}sheetData>`
        + `<${p}row r="1">${text('A1', '<t>a_x005F_x0041_b</t>')}${text('B1', '<t>{{one}}</t>')}${text('C1', '<t>_x00{{one}}_</t>')}${cell('D1', '', `<${p}f>"_x005F_x0041_"</${p}f>`)}</${p}row>`
        + `<${p}row r="2">${text('A2', '<t>{{key_x005F_x0041_}}</t>')}${text('B2', '<t>c_x005F_x0041_d</t>')}${text('C2', '<r><t>_x00</t></r><r><t>41_</t></r>')}`
        + `${cell('D2', ' t="str"', `<${p}v>_x005F_x0042_</${p}v>`)}${cell('E2', '', `<${p}f>"_x005F_x0041_"&amp;A2</${p}f>`)}</${p}row>`
        + `</${p}sheetData></${p}worksheet>`
}

for (const prefix of ['', 'x']) {
    test(`a fill keeps the texts of the template and escapes the values, ${prefix === '' ? 'without' : 'with'} an element prefix`, async () => {
        const source = handPackage('s_x005F_x0041_', templateSheet(prefix))
        const file = await filled(source, { one: '_x0041_' }, [{ key_x0041_: '_x0042_' }, { key_x0041_: formula('"_x0043_"', '_x0043_') }], { sheet: 's_x0041_' })
        const sheet = part(file, 'xl/worksheets/sheet1.xml')
        assert.ok(sheet.includes('a_x005F_x0041_b'))
        assert.ok(sheet.includes('_x00{{one}}_'))
        assert.ok(sheet.includes('&quot;_x005F_x0041_&quot;</'))
        assert.ok(!sheet.includes('x005F_x005F'))
        const workbook = await openWorkbook(file)
        const rows = await workbook.rows(0, { formulas: true }).toArray()
        await workbook.close()
        const values = rows.map(row => row.values.map(resultOf))
        assert.deepEqual(values[0].slice(0, 3), ['a_x0041_b', '_x0041_', '_x00{{one}}_'])
        assert.equal((rows[0].values[3] as FormulaValue).formula, '"_x0041_"')
        assert.deepEqual(values[1].slice(0, 4), ['_x0042_', 'c_x0041_d', '_x0041_', '_x0042_'])
        assert.deepEqual(values[2].slice(0, 4), ['_x0043_', 'c_x0041_d', '_x0041_', '_x0042_'])
        assert.equal((rows[1].values[4] as FormulaValue).formula, '"_x0041_"&A2')
        assert.equal((rows[2].values[4] as FormulaValue).formula, '"_x0041_"&A3')
    })
}

test('a template gives the names that Excel shows, and takes them in the options', async () => {
    const source = await written({ sheetName: 'S_x0041_' }, async writer => {
        await writer.writeRows([{ cells: [{ value: '{{k_x0041_}}' }, { value: '_x0041_' }] }])
    })
    const template = await openTemplate(source, { area: { sheet: 'S_x0041_', cell: 'A1' } })
    assert.deepEqual(template.markers.map(marker => [marker.key, marker.sheet]), [['k_x0041_', 'S_x0041_']])
    await template.close()
    await assert.rejects(openTemplate(source, { sheet: 'SA' }), (error: TemplateError) => error.message.includes('S_x0041_') && !error.message.includes('x005F'))
})

test('a table of a template matches its name and columns as Excel shows them, and its chart moves', async () => {
    const source = await written({ sheetName: 'S_x0041_' }, async writer => {
        await writer.writeRows([{ cells: [{ value: 'h_x0041_' }, { value: 'n' }] }, { cells: [{ value: ' ' }, { value: 1 }] }])
        await writer.addChart({ cell: 'D1', type: 'column', series: [{ values: 'B2' }] })
    })
    const files = unzipSync(source)
    const parts: Record<string, string> = {}
    for (const [name, bytes] of Object.entries(files)) parts[name] = strFromU8(bytes)
    parts['xl/worksheets/_rels/sheet1.xml.rels'] = parts['xl/worksheets/_rels/sheet1.xml.rels'].replace('</Relationships>', `<Relationship Id="rId9" Type="${REL_NS}/table" Target="../tables/table1.xml"/></Relationships>`)
    parts['xl/tables/table1.xml'] = `<?xml version="1.0"?><table xmlns="${MAIN_NS}" id="1" name="T_x005F_x0041_" displayName="T_x005F_x0041_" ref="A1:B2"><tableColumns count="2"><tableColumn id="1" name="h_x005F_x0041_"/><tableColumn id="2" name="n"/></tableColumns></table>`
    const overrides: Record<string, string> = { 'xl/tables/table1.xml': `${CT}.spreadsheetml.table+xml` }
    for (const match of parts['[Content_Types].xml'].matchAll(/<Override PartName="\/([^"]+)" ContentType="([^"]+)"\/>/g)) {
        if (match[1] !== 'xl/workbook.xml') overrides[match[1]] = match[2]
    }
    delete parts['[Content_Types].xml']
    delete parts['_rels/.rels']
    const file = await filled(buildPackage({ parts, overrides }), {}, [{ h_x0041_: 'a', n: 2 }, { h_x0041_: 'b', n: 3 }], { area: { table: 'T_x0041_' } })
    assert.deepEqual(await columnOf(file, 0, 0, 1), ['a', 'b'])
    assert.match(part(file, 'xl/charts/chart1.xml'), /<c:f>'S_x0041_'!\$B\$2:\$B\$3<\/c:f>/)
})

test('the cut at 32,767 units counts the text of the user, not the escape', async () => {
    const texts: string[] = []
    for (const length of [32766, 32767, 32768]) {
        for (const tail of ['_x0041_', '_x0041_x', '_x0041_xy']) texts.push('a'.repeat(length - tail.length) + tail)
        texts.push('_x0041_'.repeat(Math.ceil(length / 7)).slice(0, length))
    }
    const file = await written({}, writer => writer.writeRows(texts.map(value => ({ cells: [{ value }, { value: null, formula: '1' }] }))))
    assert.deepEqual(await columnOf(file), texts.map(value => value.slice(0, 32767)))
})

test('a text of forms only grows by a fixed factor and takes little time', async () => {
    const text = '_x0041_'.repeat(4681)
    assert.equal(escapeExcelText(text).length, 4681 * 13)
    const chain = '_x0041'.repeat(5000) + '_'
    assert.equal(escapeExcelText(chain).length, chain.length + 5000 * 6)
    const { result, milliseconds } = await cpuTimed(() => written({}, async writer => {
        const rows = []
        for (let index = 0; index < 200; index++) rows.push({ cells: [{ value: text }] })
        await writer.writeRows(rows)
    }))
    assert.ok(milliseconds < 5000, `${milliseconds} ms`)
    assert.deepEqual((await columnOf(result))[199], text)
})

test('20,000 random texts come back the same', async () => {
    const alphabet = ['_', 'x', '0', '4', '1', '5', 'F', 'f', '&', '<', '\ud83d\ude00']
    let seed = 20261225
    const next = (limit: number): number => {
        seed = (seed * 48271) % 2147483647
        return seed % limit
    }
    const texts: string[] = []
    let forms = 0
    for (let index = 0; index < 20000; index++) {
        let value = ''
        const pieces = 1 + next(30)
        for (let piece = 0; piece < pieces; piece++) value += next(6) === 0 ? '_x00' + alphabet[2 + next(5)] + alphabet[2 + next(5)] + '_' : alphabet[next(alphabet.length)]
        if (/_x[0-9A-Fa-f]{4}_/.test(value)) forms++
        texts.push(value)
    }
    assert.ok(forms > 5000, `${forms}`)
    const file = await written({}, writer => writer.writeRows(texts.map(value => ({ cells: [{ value, type: 'text' as const }] }))))
    assert.deepEqual(await columnOf(file), texts)
})
