import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { Writable } from 'stream'
import { strFromU8, unzipSync } from 'fflate'
import { ChartError, createXlsxWriter } from '../index'
import { WorkbookLimitError } from '../src/workbook-limits'
import { MAX_STORED_KEY_UNITS } from '../src/xlsx-writer'
import { CollectingWritable } from './support/convert-helpers'

function discard(): Writable {
    return new Writable({ write(_chunk, _encoding, callback) { callback() } })
}

const chart = { type: 'column' as const, cell: 'C2', series: [{ values: 'A' }] }

test('the entry budget is checked on every sheet, also with charts and no images', async () => {
    const writer = createXlsxWriter(discard())
    let failure: unknown
    try {
        for (let sheet = 1; sheet <= 4096; sheet++) {
            await writer.addSheet('S' + sheet)
            await writer.writeRows([{ cells: [{ value: 1 }] }])
            if (sheet <= 3999) await writer.addChart(chart)
        }
        await writer.end()
    } catch (error) {
        failure = error
    }
    assert.ok(failure instanceof WorkbookLimitError, String(failure))
    assert.match((failure as Error).message, /zip entries/)
})

test('a workbook at the entry budget is still readable by the reader limit', async () => {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink)
    for (let sheet = 1; sheet <= 3000; sheet++) {
        await writer.addSheet('S' + sheet)
        await writer.writeRows([{ cells: [{ value: 1 }] }])
        if (sheet <= 2000) await writer.addChart(chart)
    }
    await writer.end()
    assert.ok(Object.keys(unzipSync(sink.bytes)).length <= 20000)
})

test('keys of closed sheets stay under a workbook limit, and a key past the limit needs a column letter', async () => {
    const writer = createXlsxWriter(discard())
    const wide = (sheet: number): Record<string, number> => {
        const object: Record<string, number> = {}
        object[(sheet + '_').padEnd(MAX_STORED_KEY_UNITS / 2, 'k')] = 1
        return object
    }
    await writer.addSheet('One')
    await writer.writeObjects([wide(1)])
    await writer.addSheet('Two')
    await writer.writeObjects([wide(2)])
    await writer.addSheet('Three')
    await writer.writeObjects([wide(3), { early: 1 }])
    await writer.addSheet('Summary', { position: 0 })
    const stored = Object.keys(wide(1))[0]
    await writer.addChart({ type: 'column', cell: 'B2', dataSheet: 'One', series: [{ values: { key: stored } }] })
    const late = Object.keys(wide(3))[0]
    await assert.rejects(
        writer.addChart({ type: 'column', cell: 'B20', dataSheet: 'Three', series: [{ values: { key: late } }] }),
        (error: unknown) => error instanceof ChartError && error.code === 'BAD_RANGE' && /column letter/.test(error.message)
    )
})

test('a key resolves to the column where it was first placed, and a different later column is ambiguous', async () => {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink)
    await writer.addSheet('Data')
    await writer.writeObjects([{ a: 1, b: 2 }])
    await writer.writeObjects([{ b: 3 }], [{ key: 'b' }])
    await writer.writeObjects([{ a: 4 }], [{ key: 'a' }, { key: 'c' }])
    await writer.addSheet('Sum', { position: 0 })
    await assert.rejects(
        writer.addChart({ type: 'column', cell: 'B2', dataSheet: 'DATA', series: [{ values: { key: 'b' } }] }),
        (error: unknown) => error instanceof ChartError && error.code === 'BAD_RANGE' && /more than one column/.test(error.message)
    )
})

test('the same key in the same column in a second writeObjects call still resolves', async () => {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink)
    await writer.addSheet('Data')
    await writer.writeObjects([{ a: 1, b: 2 }])
    await writer.writeObjects([{ a: 3, b: 4 }], [{ key: 'a' }, { key: 'b' }])
    await writer.addSheet('Sum', { position: 0 })
    await writer.addChart({ type: 'column', cell: 'B2', dataSheet: 'Data', series: [{ values: { key: 'b' } }] })
    await writer.end()
    assert.ok(strFromU8(unzipSync(sink.bytes)['xl/charts/chart1.xml']).includes("<c:f>'Data'!$B$2:$B$3</c:f>"))
})

test('a sheet name with a character that XML cannot hold is refused', async () => {
    const names = ['A\u0001B', '\u0001\u0002', 'A\u0000', 'A\uD800B', 'A\uDC00', 'A￾', 'A￿']
    for (const name of names) {
        const writer = createXlsxWriter(discard())
        await writer.writeRows([{ cells: [{ value: 1 }] }])
        await assert.rejects(writer.addSheet(name), /sheet name is not valid/, JSON.stringify(name))
        assert.throws(() => createXlsxWriter(discard(), { sheetName: name }), /sheet name is not valid/)
    }
})

test('sheet names are unique without regard to case', async () => {
    const writer = createXlsxWriter(discard())
    await writer.addSheet('Data')
    await assert.rejects(writer.addSheet('dATA'), /already exists/)
})
