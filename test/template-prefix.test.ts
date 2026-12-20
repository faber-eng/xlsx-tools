import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import * as path from 'node:path'
import { strFromU8, unzipSync } from 'fflate'
import { openTemplate, readRows, XlsxReadError } from '../index'
import { prefixElements } from '../src/xml-rewriter'
import { buildPackage, CT, inline, MAIN_NS, rels, REL_NS, STYLES } from './support/build-template'
import { assertPackageStrict } from './support/strict-xml'
import { cellTags, cellXml, GridCell, prefixedCellXml } from '../src/workbook-writer'

const SHEET_TYPE = `${CT}.spreadsheetml.worksheet+xml`
const STYLES_TYPE = `${CT}.spreadsheetml.styles+xml`

const ROWS = `<row r="1"><c r="A1"><f>SUM(B5:B5)</f></c></row>`
    + `<row r="2">${inline('A2', 'Report')}</row>`
    + `<row r="5">${inline('A5', '{{when}}', 1)}${inline('B5', '{{amount}}')}<c r="E5"><f>B5*2</f></c></row>`
    + `<row r="6">${inline('A6', 'Total')}<c r="B6"><f>SUM(B5:B5)</f></c></row>`
const TAIL = `<mergeCells count="1"><mergeCell ref="C5:D5"/></mergeCells>`
    + `<conditionalFormatting sqref="B5:B6"><cfRule type="expression" dxfId="0" priority="1"><formula>$B5&gt;$B$6</formula></cfRule></conditionalFormatting>`
    + `<hyperlinks><hyperlink ref="A2" location="Data!A6"/></hyperlinks>`
const WORKBOOK = `<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029"/></workbook>`
const XML = '<?xml version="1.0"?>'

interface Variant {
    sheet: string
    workbook: string
    styles: string
}

function plainVariant(tail = TAIL): Variant {
    return {
        sheet: `${XML}<worksheet xmlns="${MAIN_NS}"><sheetData>${ROWS}</sheetData>${tail}</worksheet>`,
        workbook: XML + WORKBOOK,
        styles: STYLES
    }
}

function prefixedPart(text: string): string {
    const body = text.substring(XML.length)
    return XML + prefixElements(body, 'x').replace(`xmlns="${MAIN_NS}"`, `xmlns:x="${MAIN_NS}"`)
}

function prefixedVariant(tail = TAIL): Variant {
    const plain = plainVariant(tail)
    return { sheet: prefixedPart(plain.sheet), workbook: prefixedPart(plain.workbook), styles: prefixedPart(plain.styles) }
}

function packageOf(variant: Variant): Buffer {
    return buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': SHEET_TYPE, 'xl/styles.xml': STYLES_TYPE },
        parts: {
            'xl/workbook.xml': variant.workbook,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL_NS}/styles" Target="styles.xml"/>`),
            'xl/worksheets/sheet1.xml': variant.sheet,
            'xl/styles.xml': variant.styles
        }
    })
}

interface Filled {
    files: Record<string, string>
    rows: unknown[][]
}

async function fill(source: Buffer, withMerges: boolean): Promise<Filled> {
    const directory = mkdtempSync(path.join(tmpdir(), 'prefix-'))
    try {
        const target = path.join(directory, 'out.xlsx')
        const template = await openTemplate(source)
        try {
            const writer = template.createWriter(target)
            if (withMerges) {
                await writer.writeRows([
                    { cells: [{ value: 'spanned', colspan: 2 }] },
                    { cells: [{ value: 'b', link: 'https://example.com' }, { value: new Date(Date.UTC(2026, 0, 5)) }] }
                ])
            } else {
                await writer.writeObjects([{ when: new Date(Date.UTC(2026, 0, 2)), amount: 10 }, { when: new Date(Date.UTC(2026, 0, 3)), amount: 20 }, { when: new Date(Date.UTC(2026, 0, 4)), amount: 30 }])
            }
            await writer.end()
        } finally {
            await template.close()
        }
        const bytes = unzipSync(await readAll(target))
        const files: Record<string, string> = {}
        for (const [name, content] of Object.entries(bytes)) files[name] = strFromU8(content)
        const rows: unknown[][] = []
        for await (const row of readRows(target)) rows.push(row.values)
        return { files, rows }
    } finally {
        rmSync(directory, { recursive: true, force: true })
    }
}

async function readAll(file: string): Promise<Uint8Array> {
    const { readFile } = await import('node:fs/promises')
    const bytes = await readFile(file)
    assertPackageStrict(bytes)
    return bytes
}

const UNPREFIXED_ELEMENT = /<(c|row|v|f|is|t|mergeCells|mergeCell|definedNames|definedName|numFmts|numFmt|xf|calcPr|sheetData|worksheet)[ >/]/

function assertNoUnprefixedElements(files: Record<string, string>): void {
    for (const part of ['xl/worksheets/sheet1.xml', 'xl/workbook.xml', 'xl/styles.xml']) {
        const match = UNPREFIXED_ELEMENT.exec(files[part])
        assert.equal(match, null, `${part} has the unprefixed element ${match?.[0]}`)
    }
}

for (const withMerges of [false, true]) {
    const label = withMerges ? 'rows with a colspan (added merges)' : 'objects'
    test(`a template that uses the prefix x for all elements fills ${label} and reads back as the same template without a prefix`, async () => {
        const plain = await fill(packageOf(plainVariant()), withMerges)
        const prefixed = await fill(packageOf(prefixedVariant()), withMerges)
        assert.deepEqual(prefixed.rows, plain.rows)
        assert.ok(prefixed.rows.length >= 5)
        assert.match(prefixed.files['xl/styles.xml'], withMerges ? /<x:numFmt / : /<x:xf /)
        assertNoUnprefixedElements(prefixed.files)
        const sheet = prefixed.files['xl/worksheets/sheet1.xml']
        assert.match(sheet, /<x:mergeCell ref="C6:D6"\/>/)
        assert.match(sheet, /<x:f>/)
        assert.match(sheet, /<x:hyperlink ref="A2" location="Data!A\d+"\/>/)
        assert.match(sheet, /<x:conditionalFormatting sqref="B5:B\d+">/)
        if (withMerges) {
            assert.match(sheet, /<x:mergeCell ref="A5:B5"\/>/)
            assert.match(sheet, /<x:f>HYPERLINK\(/)
        }
        assert.match(prefixed.files['xl/workbook.xml'], /<x:definedName name="_fill_1" hidden="1">/)
    })
}

test('a template with no mergeCells element gets a prefixed mergeCells element', async () => {
    const tail = '<hyperlinks><hyperlink ref="A2" location="Data!A6"/></hyperlinks>'
    const prefixed = await fill(packageOf(prefixedVariant(tail)), true)
    const plain = await fill(packageOf(plainVariant(tail)), true)
    assert.deepEqual(prefixed.rows, plain.rows)
    assertNoUnprefixedElements(prefixed.files)
    assert.match(prefixed.files['xl/worksheets/sheet1.xml'], /<x:mergeCells count="1"><x:mergeCell ref="A5:B5"\/><\/x:mergeCells>/)
})

test('a sheet that binds the main namespace as the default and with a prefix gets unprefixed elements', async () => {
    const variant = prefixedVariant()
    variant.sheet = variant.sheet.replace(`<x:worksheet xmlns:x="${MAIN_NS}">`, `<x:worksheet xmlns:x="${MAIN_NS}" xmlns="${MAIN_NS}">`)
    const result = await fill(packageOf(variant), false)
    const plain = await fill(packageOf(plainVariant()), false)
    assert.deepEqual(result.rows, plain.rows)
    const sheet = result.files['xl/worksheets/sheet1.xml']
    assert.match(sheet, /<c r="A6"/)
    assert.match(sheet, /<mergeCell ref="C6:D6"\/>/)
    assert.doesNotMatch(sheet, /<x:c r="A6"/)
})

test('a prefix that sheetData binds again gives the elements inside sheetData that prefix', async () => {
    const variant = prefixedVariant()
    const start = variant.sheet.indexOf('<x:sheetData>')
    const end = variant.sheet.indexOf('</x:sheetData>') + '</x:sheetData>'.length
    const inner = variant.sheet.substring(start, end).replace(/<(\/?)x:/g, '<$1y:').replace('<y:sheetData>', `<y:sheetData xmlns:y="${MAIN_NS}">`)
    variant.sheet = variant.sheet.substring(0, start) + inner + variant.sheet.substring(end)
    const result = await fill(packageOf(variant), false)
    const plain = await fill(packageOf(plainVariant()), false)
    assert.deepEqual(result.rows, plain.rows)
    const sheet = result.files['xl/worksheets/sheet1.xml']
    assert.match(sheet, /<y:c r="A7"/)
    assert.doesNotMatch(sheet, /<x:c /)
    assert.match(sheet, /<x:mergeCell ref="C7:D7"\/>/)
})

test('a prefix of the row that another prefix replaces for the main namespace is used', async () => {
    const variant = prefixedVariant()
    variant.sheet = variant.sheet.replace(`<x:worksheet xmlns:x="${MAIN_NS}">`, `<x:worksheet xmlns:x="${MAIN_NS}" xmlns:z="urn:other">`)
        .replace('<x:row r="5">', `<x:row r="5" xmlns:x="urn:other">`)
    await assert.rejects(openTemplate(packageOf(variant)), (error: XlsxReadError) =>
        error.code === 'BAD_XML' && error.message === 'xl/worksheets/sheet1.xml has an element with a prefix that is not bound to the main namespace')
})

test('a worksheet element with a prefix that is not the main namespace is BAD_XML at open', async () => {
    const variant = prefixedVariant()
    variant.sheet = variant.sheet.replace(`xmlns:x="${MAIN_NS}"`, 'xmlns:x="urn:other"')
    await assert.rejects(openTemplate(packageOf(variant)), (error: XlsxReadError) =>
        error.code === 'BAD_XML' && error.message === 'xl/worksheets/sheet1.xml has an element with a prefix that is not bound to the main namespace')
})

test('a workbook or styles part with a prefix that is not the main namespace is BAD_XML at open', async () => {
    for (const part of ['workbook', 'styles'] as const) {
        const variant = prefixedVariant()
        variant[part] = variant[part].replace(`xmlns:x="${MAIN_NS}"`, 'xmlns:x="urn:other"')
        const name = part === 'workbook' ? 'xl/workbook.xml' : 'xl/styles.xml'
        await assert.rejects(openTemplate(packageOf(variant)), (error: XlsxReadError) =>
            error.code === 'BAD_XML' && error.message === `${name} has an element with a prefix that is not bound to the main namespace`, name)
    }
})

test('the prefixed cell writer gives the bytes of the plain cell writer, with the prefix on each element', () => {
    const cells: GridCell[] = [
        { value: null }, { value: '' }, { value: 12.5 }, { value: Number.NaN }, { value: true }, { value: 'a <b> & "c"' },
        { value: null, formula: 'A1+1' }, { value: 3, formula: 'A1+1' }, { value: 'text', formula: 'A1&"x"' }, { value: false, formula: 'A1>1' },
        { value: 1, formula: 'A1', arrayRange: 'C3:D4' }, { value: '#N/A', formula: 'NA()', errorResult: true }
    ]
    const tags = cellTags('x')
    for (const cell of cells) {
        const plain = cellXml('B7', 4, cell)
        const prefixed = prefixedCellXml('B7', 4, cell, tags)
        assert.equal(prefixed, prefixElements(plain, 'x'), JSON.stringify(cell))
    }
})
