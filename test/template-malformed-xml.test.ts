import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import * as path from 'node:path'
import { openTemplate, readRows, XlsxReadError } from '../index'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { fullTemplate } from './support/build-template'
import { ACCEPTED_SHEETS, FUZZ_SHEET, MALFORMED_CASES, singleSheetPackage } from './support/malformed-sheets'
import { assertPackageStrict, strictXmlProblem } from './support/strict-xml'

async function fillAndRead(source: Buffer): Promise<void> {
    const directory = mkdtempSync(path.join(tmpdir(), 'malformed-xml-'))
    try {
        const target = path.join(directory, 'out.xlsx')
        const template = await openTemplate(source)
        try {
            const writer = template.createWriter(target)
            await writer.writeObjects([{ m: 1 }])
            await writer.end()
        } finally {
            await template.close()
        }
        assertPackageStrict(readFileSync(target))
        for await (const row of readRows(target)) assert.ok(row)
    } finally {
        rmSync(directory, { recursive: true, force: true })
    }
}

test('the 77-byte fuzz input is BAD_XML at open with the exact message', async () => {
    await assert.rejects(openTemplate(singleSheetPackage(FUZZ_SHEET)), (error: XlsxReadError) =>
        error.code === 'BAD_XML' && error.message === 'xl/worksheets/sheet1.xml is not valid XML: an element or attribute name is not valid')
})

for (const { label, build, message } of MALFORMED_CASES) {
    test(`malformed sheet is BAD_XML at open: ${label}`, async () => {
        await assert.rejects(openTemplate(build()), (error: XlsxReadError) => error.code === 'BAD_XML' && error.message === message)
    })
}

for (const [label, sheet] of ACCEPTED_SHEETS) {
    test(`well formed sheet opens, fills and reads back: ${label}`, async () => {
        assert.equal(strictXmlProblem(sheet), undefined)
        await fillAndRead(singleSheetPackage(sheet))
    })
}

test('if the open passes, the fill reads back and every part is well formed', async () => {
    for (const { label, build } of MALFORMED_CASES) {
        const source = build()
        let opened = true
        try {
            const template = await openTemplate(source)
            await template.close()
        } catch {
            opened = false
        }
        if (opened) await fillAndRead(source)
        assert.equal(opened, false, `${label} must not open`)
    }
})

test('the strict checker refuses the classes of this file', () => {
    const bad = ['<a></>', '<a><b></c></a>', '<0/>', '<a/><b/>', '<a/>text', '<a>', '', '<a 1="x"/>']
    for (const text of bad) assert.notEqual(strictXmlProblem(text), undefined, text)
    assert.equal(strictXmlProblem('<?xml version="1.0"?><a x="1"><b/><!-- c --></a><!-- d -->'), undefined)
})

const REWRITTEN_PARTS = [
    '[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml',
    'xl/worksheets/_rels/sheet1.xml.rels', 'xl/styles.xml', 'xl/tables/table1.xml', 'xl/charts/chart1.xml', 'xl/drawings/drawing1.xml', 'xl/drawings/_rels/drawing1.xml.rels'
]

test('a wrong end tag in any part that the template reads or rewrites is BAD_XML at open', async () => {
    const source = fullTemplate()
    for (const part of REWRITTEN_PARTS) {
        const files = unzipSync(source)
        const text = strFromU8(files[part])
        const last = text.lastIndexOf('</')
        files[part] = strToU8(`${text.substring(0, last)}</zz>`)
        await assert.rejects(openTemplate(Buffer.from(zipSync(files))), (error: XlsxReadError) =>
            error.code === 'BAD_XML' && error.message === `${part} is not valid XML: an end tag does not name the open element`, part)
    }
})
