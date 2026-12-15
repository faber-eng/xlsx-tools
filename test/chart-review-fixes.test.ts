import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { Writable } from 'stream'
import { spawnSync } from 'child_process'
import * as path from 'path'
import { strFromU8, unzipSync } from 'fflate'
import { ChartError, createXlsxWriter } from '../index'
import { WorkbookLimitError } from '../src/workbook-limits'
import { MAX_STORED_KEY_UNITS } from '../src/xlsx-writer'
import { CollectingWritable } from './support/convert-helpers'
import { isBun } from './support/runtime'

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

async function chartOnKey(writer: ReturnType<typeof createXlsxWriter>, key: string, cell: string): Promise<void> {
    await writer.addChart({ type: 'column', cell, dataSheet: 'Data', series: [{ values: { key } }] })
}

function isAmbiguous(error: unknown): boolean {
    return error instanceof ChartError && error.code === 'BAD_RANGE' && /more than one column/.test(error.message)
}

async function swappedKeysWriter(closeSheet: boolean): Promise<ReturnType<typeof createXlsxWriter>> {
    const writer = createXlsxWriter(discard())
    await writer.addSheet('Data')
    await writer.writeObjects([{ a: 1, b: 2 }])
    await writer.writeObjects([{ c: 3, b: 4 }], [{ key: 'c' }, { key: 'b' }])
    if (closeSheet) await writer.addSheet('Sum', { position: 0 })
    return writer
}

test('two different keys in one column make both keys ambiguous', async () => {
    for (const closeSheet of [true, false]) {
        await assert.rejects((async () => chartOnKey(await swappedKeysWriter(closeSheet), 'a', 'B2'))(), isAmbiguous)
        await assert.rejects((async () => chartOnKey(await swappedKeysWriter(closeSheet), 'c', 'B2'))(), isAmbiguous)
        const writer = await swappedKeysWriter(closeSheet)
        await chartOnKey(writer, 'b', 'B2')
        await writer.end()
    }
})

test('each stored key costs its length plus 32 units, so many short keys reach the workbook limit', async () => {
    const writer = createXlsxWriter(discard())
    for (let sheet = 0; sheet < 4; sheet++) {
        await writer.addSheet('Data' + sheet)
        const columns: { key: string }[] = []
        for (let index = 0; index < 16384; index++) columns.push({ key: String.fromCharCode(0x4e00 + index) })
        await writer.writeObjects([{}], columns)
    }
    await writer.addSheet('Sum', { position: 0 })
    const early = String.fromCharCode(0x4e00)
    await writer.addChart({ type: 'column', cell: 'B2', dataSheet: 'Data0', series: [{ values: { key: early } }] })
    await assert.rejects(
        writer.addChart({ type: 'column', cell: 'B20', dataSheet: 'Data3', series: [{ values: { key: early } }] }),
        (error: unknown) => error instanceof ChartError && error.code === 'BAD_RANGE' && /column letter/.test(error.message)
    )
})

test('1,048,576 one-character keys over 64 sheets keep the heap small, and a stored key does not keep its parent string', { skip: isBun && 'the test reads V8 heap numbers' }, () => {
    const script = path.join(__dirname, '..', 'bench', 'chart-key-heap.ts')
    const register = require.resolve('ts-node/register/transpile-only')
    const run = (mode: string): Record<string, number> => {
        const child = spawnSync(process.execPath, ['--expose-gc', '-r', register, script, mode], { encoding: 'utf8', timeout: 120000 })
        assert.equal(child.status, 0, child.stderr)
        return JSON.parse(child.stdout.trim().split('\n').pop() as string)
    }
    assert.ok(run('many').heapMB < 8, 'the key maps use too much heap')
    assert.ok(run('sliced').retainedMB < 20, 'a stored key keeps a large parent string alive')
})
