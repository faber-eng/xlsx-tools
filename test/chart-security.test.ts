import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Writable } from 'stream'
import { strFromU8, unzipSync } from 'fflate'
import { AddChartOptions, ChartError, ChartErrorCode, createXlsxWriter } from '../index'
import { buildPng } from './support/build-image'
import { CollectingWritable } from './support/convert-helpers'

type Writer = ReturnType<typeof createXlsxWriter>

const columns = [{ key: 'a', header: 'A' }, { key: 'b', header: 'B' }]
const rows = [{ a: 'x', b: 1 }, { a: 'y', b: 2 }]

function tempFolder(): string {
    return fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-chart-test-'))
}

function discard(): Writable {
    return new Writable({ write(_chunk, _encoding, callback) { callback() } })
}

async function withWriter(write: (writer: Writer) => Promise<void>, sheetName?: string): Promise<{ bytes: Buffer, parts: Record<string, string> }> {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink, sheetName === undefined ? {} : { sheetName })
    await writer.writeObjects(rows, columns)
    await write(writer)
    await writer.end()
    const entries = unzipSync(sink.bytes)
    const parts: Record<string, string> = {}
    for (const name of Object.keys(entries)) parts[name] = strFromU8(entries[name])
    return { bytes: sink.bytes, parts }
}

async function refused(chart: Partial<AddChartOptions>, code: ChartErrorCode): Promise<void> {
    const writer = createXlsxWriter(discard())
    await writer.writeObjects(rows, columns)
    await assert.rejects(
        writer.addChart({ type: 'column', cell: 'D1', series: [{ values: 'B' }], ...chart } as AddChartOptions),
        (error: unknown) => error instanceof ChartError && error.code === code
    )
}

test('hostile sheet names stay quoted and escaped in every formula', async () => {
    const name = `A'B & <C> "D"`
    const { parts } = await withWriter(async writer => {
        await writer.addChart({ type: 'column', cell: 'D1', categories: 'A', series: [{ values: 'B' }] })
    }, name)
    const chart = parts['xl/charts/chart1.xml']
    assert.ok(chart.includes(`<c:f>'A''B &amp; &lt;C&gt; &quot;D&quot;'!$B$2:$B$3</c:f>`), chart)
    assert.ok(!chart.includes('<C>'))
})

test('a data sheet name with a quote works from another sheet', async () => {
    const { parts } = await withWriter(async writer => {
        await writer.addSheet("It's")
        await writer.writeRows([{ cells: [{ value: 'x' }] }])
        await writer.addChart({ type: 'column', cell: 'D1', dataSheet: 'Sheet1', series: [{ values: 'B' }] })
    })
    assert.ok(parts['xl/charts/chart1.xml'].includes("<c:f>'Sheet1'!$B$2:$B$3</c:f>"))
})

test('bad ranges are refused with BAD_RANGE', async () => {
    const bad = ['A0', 'A1048577', 'XFE1', 'XFD0', 'B2:C9', 'Sheet1!B2', "'Sheet1'!B2", 'b', 'B2:', ':B2', 'B 2', 'B2:B3:B4', '$B$', '1', '', ' B', 'B\n', '=SUM(B2)', 'B2,B3', 'AAAA', 'A99999999', 'B1:C']
    for (const range of bad) await refused({ series: [{ values: range }] }, 'BAD_RANGE')
    await refused({ categories: 'Sheet1!A1' }, 'BAD_RANGE')
    await refused({ categories: 'A1:B2' }, 'BAD_RANGE')
    await refused({ series: [{ values: 5 as never }] }, 'BAD_RANGE')
    await refused({ series: [{ values: { key: 'missing' } }] }, 'BAD_RANGE')
    await refused({ series: [{ values: 'B'.repeat(200) }] }, 'BAD_RANGE')
})

test('a key needs writeObjects on the data sheet first', async () => {
    const writer = createXlsxWriter(discard())
    await assert.rejects(
        writer.addChart({ type: 'column', cell: 'D1', series: [{ values: { key: 'b' } }] }),
        (error: unknown) => error instanceof ChartError && error.code === 'BAD_RANGE'
    )
})

test('formula injection in names, titles and keys never reaches a formula element', async () => {
    const attack = '=HYPERLINK("http://evil","x")'
    const { parts } = await withWriter(async writer => {
        await writer.addChart({
            type: 'column', cell: 'D1', title: attack, xAxisTitle: attack, yAxisTitle: attack, numberFormat: attack,
            series: [{ values: 'B', name: attack }]
        })
    })
    const chart = parts['xl/charts/chart1.xml']
    const formulas = [...chart.matchAll(/<c:f>(.*?)<\/c:f>/g)].map(match => match[1])
    assert.deepEqual(formulas, ["'Sheet1'!$B$2:$B$3"])
    assert.ok(!chart.includes('("http'))
    assert.ok(chart.includes('&quot;http://evil&quot;'))
})

test('a bad sheet name is BAD_SHEET', async () => {
    await refused({ dataSheet: 'Nope' }, 'BAD_SHEET')
    await refused({ dataSheet: 5 as never }, 'BAD_SHEET')
    await refused({ dataSheet: 'x'.repeat(500) }, 'BAD_SHEET')
})

test('a sheet that does not exist yet cannot be a data sheet, and the error stops the writer', async () => {
    const folder = tempFolder()
    const output = path.join(folder, 'out.xlsx')
    const writer = createXlsxWriter(output)
    await writer.writeObjects(rows, columns)
    await assert.rejects(writer.addChart({ type: 'column', cell: 'D1', dataSheet: 'Later', series: [{ values: 'B' }] }), /Later/)
    await assert.rejects(writer.addSheet('Later'), /closed|abort/i)
    assert.ok(!fs.existsSync(output))
})

test('series limits: 255 at most, a pie has exactly one', async () => {
    const many = []
    for (let index = 0; index < 300; index++) many.push({ values: 'B' })
    await refused({ series: many }, 'TOO_MANY_SERIES')
    await refused({ type: 'pie', series: [{ values: 'B' }, { values: 'B' }] }, 'TOO_MANY_SERIES')
    await refused({ series: [] }, 'BAD_OPTION')
    const edge: { values: string }[] = []
    for (let index = 0; index < 255; index++) edge.push({ values: 'B' })
    const { parts } = await withWriter(async writer => {
        await writer.addChart({ type: 'line', cell: 'D1', series: edge })
    })
    assert.equal(parts['xl/charts/chart1.xml'].split('<c:ser>').length - 1, 255)
})

test('chart limits: 64 for each sheet and 4,096 for each workbook', async () => {
    const writer = createXlsxWriter(discard())
    await writer.writeObjects(rows, columns)
    for (let index = 0; index < 64; index++) await writer.addChart({ type: 'column', cell: 'D1', series: [{ values: 'B' }] })
    await assert.rejects(
        writer.addChart({ type: 'column', cell: 'D1', series: [{ values: 'B' }] }),
        (error: unknown) => error instanceof ChartError && error.code === 'TOO_MANY_CHARTS'
    )

    const workbook = createXlsxWriter(discard())
    for (let sheet = 0; sheet < 64; sheet++) {
        await workbook.addSheet(`S${sheet}`)
        await workbook.writeRows([{ cells: [{ value: 'a' }, { value: 1 }] }])
        for (let index = 0; index < 64; index++) await workbook.addChart({ type: 'column', cell: 'D1', dataSheet: 'S0', series: [{ values: 'B' }] })
    }
    await workbook.addSheet('Last')
    await assert.rejects(
        workbook.addChart({ type: 'column', cell: 'D1', series: [{ values: 'B' }] }),
        (error: unknown) => error instanceof ChartError && error.code === 'TOO_MANY_CHARTS'
    )
})

test('bad options are refused with BAD_OPTION', async () => {
    const cases: Partial<AddChartOptions>[] = [
        { type: 'donut' as never }, { type: undefined as never }, { grouping: 'percentStacked' as never }, { type: 'line', grouping: 'stacked' },
        { type: 'pie', grouping: 'stacked' }, { cell: 'A0' }, { cell: 'XFE1' }, { cell: 'A1:B2' }, { cell: 5 as never }, { width: 0 }, { width: 65536 },
        { width: 1.5 }, { height: -1 }, { height: NaN }, { offsetX: -1 }, { offsetY: 70000 }, { legend: 'middle' as never }, { dataLabels: 'percent' },
        { dataLabels: 'all' as never }, { gridlines: 'yes' as never }, { markers: 1 as never }, { title: 5 as never },
        { title: 'x'.repeat(256) }, { xAxisTitle: 'x'.repeat(256) }, { yAxisTitle: 'x'.repeat(256) }, { numberFormat: 'x'.repeat(256) },
        { series: [{ values: 'B', name: 'x'.repeat(256) }] }, { series: [{ values: 'B', color: 'red' }] }, { series: [{ values: 'B', color: '#12345' }] },
        { series: [{ values: 'B', color: '#GGGGGG' }] }, { type: 'pie', series: [{ values: 'B', color: '#FF0000' }] }, { series: 5 as never },
        { series: [null as never] }
    ]
    for (const chart of cases) await refused(chart, 'BAD_OPTION')
    const writer = createXlsxWriter(discard())
    await assert.rejects(writer.addChart(null as never), (error: unknown) => error instanceof ChartError && error.code === 'BAD_OPTION')
})

test('a title of 255 characters is the longest', async () => {
    const { parts } = await withWriter(async writer => {
        await writer.addChart({ type: 'column', cell: 'D1', title: 'x'.repeat(255), series: [{ values: 'B' }] })
    })
    assert.ok(parts['xl/charts/chart1.xml'].includes(`<a:t>${'x'.repeat(255)}</a:t>`))
})

test('control characters and lone surrogates never reach the XML', async () => {
    const { parts } = await withWriter(async writer => {
        await writer.addChart({
            type: 'column', cell: 'D1', title: 'A\u0000B\u0001C\u001FD\uD800E￿F', series: [{ values: 'B', name: 'N\u0008M' }]
        })
    })
    const chart = parts['xl/charts/chart1.xml']
    assert.ok(chart.includes('<a:t>ABCDEF</a:t>'))
    assert.ok(chart.includes('<c:v>NM</c:v>'))
    assert.ok(!/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/.test(chart))
})

test('an abort with charts and images pending leaves no temporary file', async () => {
    const folder = tempFolder()
    const writer = createXlsxWriter(discard(), { tempDir: folder, widthSampleRows: 1 })
    await writer.writeObjects(rows, columns)
    for (let index = 0; index < 64; index++) await writer.addChart({ type: 'column', cell: 'D1', series: [{ values: 'B' }] })
    for (let index = 0; index < 200; index++) await writer.addImage(buildPng(4 + (index % 5), 4), { cell: 'H1' })
    await writer.abort(new Error('stop'))
    assert.deepEqual(fs.readdirSync(folder), [])
    await assert.rejects(writer.addChart({ type: 'column', cell: 'D1', series: [{ values: 'B' }] }))
    assert.deepEqual(fs.readdirSync(folder), [])
})

test('a chart that fills the anchor buffer spills to a temporary file and the end removes it', async () => {
    const folder = tempFolder()
    const output = path.join(folder, 'out.xlsx')
    const work = path.join(folder, 'work')
    fs.mkdirSync(work)
    const writer = createXlsxWriter(output, { tempDir: work })
    await writer.writeObjects(rows, columns)
    for (let index = 0; index < 64; index++) await writer.addChart({ type: 'column', cell: 'D1', series: [{ values: 'B' }] })
    for (let index = 0; index < 100; index++) await writer.addImage(buildPng(4, 4), { cell: 'H1', alt: 'x'.repeat(250) })
    assert.ok(fs.readdirSync(work).length > 0)
    await writer.end()
    assert.deepEqual(fs.readdirSync(work), [])
    assert.equal(unzipSync(fs.readFileSync(output))['xl/charts/chart64.xml'] !== undefined, true)
})

test('an abort from the output error leaves no temporary file', async () => {
    const folder = tempFolder()
    let armed = false
    const output = new Writable({
        highWaterMark: 512,
        write(_chunk, _encoding, callback) {
            if (armed) setImmediate(() => callback(new Error('disk full')))
            else setTimeout(callback, 1)
        }
    })
    const writer = createXlsxWriter(output, { tempDir: folder })
    await writer.writeObjects(rows, columns)
    for (let index = 0; index < 10; index++) await writer.addChart({ type: 'column', cell: 'D1', series: [{ values: 'B' }] })
    armed = true
    await assert.rejects(writer.end(), /disk full/)
    await writer.abort().catch(() => {})
    assert.deepEqual(fs.readdirSync(folder), [])
})

test('a chart is refused after end and after a failed operation', async () => {
    const writer = createXlsxWriter(discard())
    await writer.writeObjects(rows, columns)
    await writer.end()
    await assert.rejects(writer.addChart({ type: 'column', cell: 'D1', series: [{ values: 'B' }] }))
})
