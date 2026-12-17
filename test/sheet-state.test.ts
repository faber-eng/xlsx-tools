import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { strFromU8, unzipSync } from 'fflate'
import { SheetState, createXlsxWriter, openWorkbook } from '../index'
import { CollectingWritable } from './support/convert-helpers'

interface SheetSpec {
    name: string
    state?: SheetState
    position?: number
}

async function build(sheets: SheetSpec[], options: Parameters<typeof createXlsxWriter>[1] = {}): Promise<Buffer> {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink, options)
    for (let index = 0; index < sheets.length; index++) {
        const spec = sheets[index]
        await writer.addSheet(spec.name, { state: spec.state, position: spec.position })
        await writer.writeRows([{ cells: [{ value: spec.name }, { value: index }] }])
    }
    await writer.end()
    return sink.bytes
}

function workbookXml(bytes: Buffer): string {
    return strFromU8(unzipSync(new Uint8Array(bytes))['xl/workbook.xml'])
}

async function states(bytes: Buffer): Promise<[string, SheetState][]> {
    const workbook = await openWorkbook(bytes)
    try {
        return workbook.sheets.map(sheet => [sheet.name, sheet.state] as [string, SheetState])
    } finally {
        await workbook.close()
    }
}

test('addSheet writes the state and the reader reads it back', async () => {
    const bytes = await build([{ name: 'Report' }, { name: 'Lookup', state: 'hidden' }, { name: 'Secret', state: 'veryHidden' }, { name: 'Notes', state: 'visible' }])
    assert.deepEqual(await states(bytes), [['Report', 'visible'], ['Lookup', 'hidden'], ['Secret', 'veryHidden'], ['Notes', 'visible']])
    const xml = workbookXml(bytes)
    assert.match(xml, /<sheet name="Lookup" sheetId="2" state="hidden" r:id="rId2"\/>/)
    assert.match(xml, /<sheet name="Secret" sheetId="3" state="veryHidden" r:id="rId3"\/>/)
    assert.doesNotMatch(xml, /state="visible"/)
    assert.doesNotMatch(xml, /bookViews/)
})

test('rows of a hidden sheet can be read', async () => {
    const bytes = await build([{ name: 'Report' }, { name: 'Lookup', state: 'hidden' }])
    const workbook = await openWorkbook(bytes)
    try {
        assert.deepEqual(await workbook.rows('Lookup').toArray(), [{ number: 1, values: ['Lookup', 1] }])
    } finally {
        await workbook.close()
    }
})

test('a workbook with only visible sheets has no state attribute and no bookViews', async () => {
    const xml = workbookXml(await build([{ name: 'A' }, { name: 'B' }]))
    assert.doesNotMatch(xml, /state=|bookViews/)
})

test('the first sheet from the createXlsxWriter options can be hidden', async () => {
    const bytes = await build([{ name: 'Data' }, { name: 'Report' }], { sheetState: 'hidden' })
    assert.deepEqual(await states(bytes), [['Data', 'hidden'], ['Report', 'visible']])
    assert.match(workbookXml(bytes), /<bookViews><workbookView firstSheet="1" activeTab="1"\/><\/bookViews><sheets>/)
})

test('a hidden default sheet has the options state and an active visible sheet', async () => {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink, { sheetName: 'Lookup', sheetState: 'veryHidden' })
    await writer.writeRows([{ cells: [{ value: 1 }] }])
    await writer.addSheet('Report')
    await writer.writeRows([{ cells: [{ value: 2 }] }])
    await writer.end()
    assert.deepEqual(await states(sink.bytes), [['Lookup', 'veryHidden'], ['Report', 'visible']])
    assert.match(workbookXml(sink.bytes), /firstSheet="1" activeTab="1"/)
})

test('the state of addSheet has priority over the state in the options for the first sheet', async () => {
    const bytes = await build([{ name: 'Data', state: 'visible' }], { sheetState: 'hidden' })
    assert.deepEqual(await states(bytes), [['Data', 'visible']])
})

test('the active tab is the first visible sheet in tab order', async () => {
    const bytes = await build([{ name: 'A', state: 'hidden' }, { name: 'B', state: 'hidden' }, { name: 'C' }, { name: 'D', state: 'visible', position: 0 }])
    assert.deepEqual(await states(bytes), [['D', 'visible'], ['A', 'hidden'], ['B', 'hidden'], ['C', 'visible']])
    assert.doesNotMatch(workbookXml(bytes), /bookViews/)
    const moved = await build([{ name: 'A', state: 'hidden' }, { name: 'B', state: 'hidden' }, { name: 'C' }])
    assert.match(workbookXml(moved), /<workbookView firstSheet="2" activeTab="2"\/>/)
})

test('a workbook where all sheets are hidden fails at end() and leaves no file', async () => {
    const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-state-')), 'hidden.xlsx')
    const writer = createXlsxWriter(file)
    await writer.addSheet('A', { state: 'hidden' })
    await writer.writeRows([{ cells: [{ value: 1 }] }])
    await writer.addSheet('B', { state: 'veryHidden' })
    await writer.writeRows([{ cells: [{ value: 2 }] }])
    await assert.rejects(writer.end(), /At least one sheet must be visible\. The workbook has 2 sheets, and all of them are "hidden" or "veryHidden"\./)
    assert.equal(fs.existsSync(file), false)
})

test('a single hidden default sheet fails at end()', async () => {
    const writer = createXlsxWriter(new CollectingWritable(), { sheetState: 'hidden' })
    await writer.writeRows([{ cells: [{ value: 1 }] }])
    await assert.rejects(writer.end(), /At least one sheet must be visible/)
})

test('a bad state is an Error', async () => {
    assert.throws(() => createXlsxWriter(new CollectingWritable(), { sheetState: 'secret' as SheetState }), /The sheet state must be "visible", "hidden" or "veryHidden"\. The state is "secret"\./)
    const writer = createXlsxWriter(new CollectingWritable())
    await assert.rejects(writer.addSheet('A', { state: 'Hidden' as SheetState }), /The sheet state must be "visible", "hidden" or "veryHidden"\. The state is "Hidden"\./)
    const second = createXlsxWriter(new CollectingWritable())
    await assert.rejects(second.addSheet('A', { state: 1 as unknown as SheetState }), /The state is 1\./)
})
