import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import { createXlsxWriter, openTemplate, RowInput, TemplateWriter, TemplateWriterOptions, WorkbookLimitError, XlsxTemplate } from '../index'
import { collect } from './support/build-template'
import { CollectingWritable, temporaryPath } from './support/convert-helpers'
import { assertLimitError, assertStops, withDefault } from './support/limit-helpers'

async function templateOf(sheets: RowInput[]): Promise<XlsxTemplate> {
    const sink = collect()
    const writer = createXlsxWriter(sink.stream, { sheetName: 'First', autoWidth: false })
    for (let index = 0; index < sheets.length; index++) {
        if (index > 0) await writer.addSheet(`Sheet${index + 1}`)
        await writer.writeRows([sheets[index]])
    }
    await writer.end()
    return openTemplate(sink.buffer())
}

function keyRow(area: string): RowInput {
    return { cells: [{ value: `{{${area}.x}}` }, { value: `{{${area}.y}}` }, { value: `{{${area}.z}}` }] }
}

const SPAN = '<tr><td colspan="3">s</td></tr>'
const PADDED = '<tr><td>p</td></tr>'
const CELLS_OF_A = 3 + 3 + 3
const CELLS_OF_B = 3 + 3
const TOTAL = CELLS_OF_A + CELLS_OF_B

async function fillBoth(writer: TemplateWriter): Promise<void> {
    await writer.area('a').writeChunk(SPAN)
    await writer.area('a').writeChunk('<tr><td>1</td><td>2</td></tr>')
    await writer.area('a').writeChunk(PADDED)
    await writer.area('b').writeChunk(SPAN + PADDED)
}

async function fill(options: TemplateWriterOptions, output: string | CollectingWritable = new CollectingWritable()): Promise<void> {
    const template = await templateOf([keyRow('a'), keyRow('b')])
    try {
        const writer = template.createWriter(output, options)
        await fillBoth(writer)
        await writer.end()
    } finally {
        await template.close()
    }
}

test('maxHtmlCells of a template writer counts colspan and padding cells over all areas and sheets', async () => {
    await fill({ maxHtmlCells: TOTAL })
    await assert.rejects(fill({ maxHtmlCells: TOTAL - 1 }), (error: Error) => {
        assert.ok(error instanceof WorkbookLimitError)
        return assertLimitError(error, 'maxHtmlCells', false)
    })
    await assert.rejects(fill({ maxHtmlCells: CELLS_OF_A }), { code: 'LIMIT' })
    await assert.rejects(fill({ maxHtmlCells: 0 }), { code: 'LIMIT' })
})

test('a template writer uses the HTML cell limit by default', async () => {
    await assertStops('maxHtmlCells', TOTAL - 1, options => fill(options))
})

test('the writeChunk of a template writer with one area counts rowspan cells', async () => {
    const template = await templateOf([{ cells: [{ value: '{{x}}' }, { value: '{{y}}' }] }])
    const rows = '<tr><td rowspan="2">r</td><td>1</td></tr><tr></tr>'
    const exact = template.createWriter(new CollectingWritable(), { maxHtmlCells: 4 })
    await exact.writeChunk(rows)
    await exact.end()
    const short = template.createWriter(new CollectingWritable(), { maxHtmlCells: 3 })
    await assert.rejects(short.writeChunk(rows), error => assertLimitError(error, 'maxHtmlCells', false))
    await template.close()
})

test('maxHtmlCells of a template writer does not count writeRows and writeObjects', async () => {
    await withDefault('maxHtmlCells', 1, async () => {
        const template = await templateOf([keyRow('a'), keyRow('b')])
        const writer = template.createWriter(new CollectingWritable(), { maxHtmlCells: 3 })
        await writer.area('a').writeRows([{ cells: [{ value: 1 }, { value: 2 }, { value: 3 }] }])
        await writer.area('a').writeObjects([{ x: 1, y: 2, z: 3 }])
        await writer.area('b').writeChunk(SPAN)
        await writer.area('b').writeRows([{ cells: [{ value: 1 }] }])
        await writer.end()
        await template.close()
    })
})

test('a template writer that stops at maxHtmlCells keeps the old file and destroys the stream', async () => {
    const file = temporaryPath('filled.xlsx')
    fs.writeFileSync(file, 'old')
    await assert.rejects(fill({ maxHtmlCells: 1 }, file), { code: 'LIMIT' })
    assert.equal(fs.readFileSync(file, 'utf8'), 'old')
    const sink = new CollectingWritable()
    await assert.rejects(fill({ maxHtmlCells: 1 }, sink), { code: 'LIMIT' })
    assert.equal(sink.destroyed, true)
    assert.equal(sink.writableFinished, false)
})

test('a bad maxHtmlCells of a template writer is a TypeError before the output opens', async () => {
    const template = await templateOf([keyRow('a')])
    const file = temporaryPath('bad.xlsx')
    fs.writeFileSync(file, 'old')
    for (const bad of [-1, NaN, -Infinity, '5' as unknown as number]) {
        assert.throws(() => template.createWriter(file, { maxHtmlCells: bad }), { name: 'TypeError', message: /^maxHtmlCells must be/ })
    }
    assert.equal(fs.readFileSync(file, 'utf8'), 'old')
    await template.close()
})
