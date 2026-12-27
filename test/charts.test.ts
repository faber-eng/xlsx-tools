import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { createHash } from 'crypto'
import { strFromU8, unzipSync } from 'fflate'
import { AddChartOptions, ChartError, createXlsxWriter, readRows } from '../index'
import { chartAnchorXml, drawingRelationshipsXml } from '../src/drawing-part'
import { buildPng } from './support/build-image'
import { CollectingWritable } from './support/convert-helpers'

type Writer = ReturnType<typeof createXlsxWriter>

const columns = [{ key: 'month', header: 'Month' }, { key: 'revenue', header: 'Revenue' }, { key: 'cost', header: 'Cost' }]

function monthObjects(count: number): Record<string, unknown>[] {
    const rows: Record<string, unknown>[] = []
    for (let index = 0; index < count; index++) rows.push({ month: `M${index + 1}`, revenue: index * 10, cost: index * 4 })
    return rows
}

async function build(write: (writer: Writer) => Promise<void>, options: Parameters<typeof createXlsxWriter>[1] = {}) {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink, options)
    await write(writer)
    const result = await writer.end()
    const entries = unzipSync(sink.bytes)
    const parts: Record<string, string> = {}
    for (const name of Object.keys(entries)) parts[name] = name.startsWith('xl/media/') ? `${entries[name].length} bytes` : strFromU8(entries[name])
    return { bytes: sink.bytes, result, parts, names: Object.keys(entries) }
}

async function oneChart(chart: Partial<AddChartOptions> & Pick<AddChartOptions, 'type'>, rows = 12) {
    return build(async writer => {
        await writer.writeObjects(monthObjects(rows), columns)
        await writer.addChart({ cell: 'F2', series: [{ values: 'B' }], ...chart })
    })
}

function assertOrder(xml: string, tags: string[]): void {
    let last = -1
    for (const tag of tags) {
        const at = xml.indexOf(tag, last + 1)
        assert.ok(at > last, `${tag} is missing or out of order in ${xml.slice(0, 400)}`)
        last = at
    }
}

test('a column chart has the parts, the relationships and the references of the data sheet', async () => {
    const { parts, names, result } = await oneChart({ type: 'column', categories: 'A', series: [{ values: 'B' }, { values: 'C' }] })
    const chart = parts['xl/charts/chart1.xml']
    assert.match(chart, /<c:barDir val="col"\/><c:grouping val="clustered"\/><c:varyColors val="0"\/>/)
    assert.ok(chart.includes("<c:f>'Sheet1'!$B$1</c:f>"))
    assert.ok(chart.includes("<c:f>'Sheet1'!$B$2:$B$13</c:f>"))
    assert.ok(chart.includes("<c:f>'Sheet1'!$C$2:$C$13</c:f>"))
    assert.ok(chart.includes("<c:cat><c:strRef><c:f>'Sheet1'!$A$2:$A$13</c:f>"))
    assert.ok(chart.includes('<c:roundedCorners val="0"/>'))
    assert.ok(chart.includes('<c:autoTitleDeleted val="1"/>'))
    assert.ok(!chart.includes('Cache'))
    assert.ok(chart.includes('<c:delete val="0"/>'))
    assert.ok(parts['[Content_Types].xml'].includes('<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>'))
    assert.ok(parts['xl/drawings/_rels/drawing1.xml.rels'].includes('Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"'))
    assert.ok(parts['xl/drawings/drawing1.xml'].includes('<xdr:oneCellAnchor>'))
    assert.ok(parts['xl/drawings/drawing1.xml'].includes('<xdr:graphicFrame macro="">'))
    assert.ok(parts['xl/drawings/drawing1.xml'].includes(`<xdr:ext cx="${480 * 9525}" cy="${288 * 9525}"/>`))
    assert.ok(parts['xl/worksheets/sheet1.xml'].includes('<drawing r:id="rId1"/>'))
    assert.equal(names.length, 5 + 1 + 3 + 1)
    assert.equal(result.images, undefined)
    assert.ok(!names.some(name => name.startsWith('xl/media/')))
})

test('the series follow the schema order and use the Office palette in order', async () => {
    const series = []
    for (let index = 0; index < 8; index++) series.push({ values: 'B' })
    const { parts } = await oneChart({ type: 'column', categories: 'A', dataLabels: true, series })
    const chart = parts['xl/charts/chart1.xml']
    const first = chart.slice(chart.indexOf('<c:ser>'), chart.indexOf('</c:ser>'))
    assertOrder(first, ['<c:idx', '<c:order', '<c:tx>', '<c:spPr>', '<c:invertIfNegative', '<c:dLbls>', '<c:cat>', '<c:val>'])
    const colors = [...chart.matchAll(/<c:ser>.*?<a:srgbClr val="([0-9A-F]{6})"/g)].map(match => match[1])
    assert.deepEqual(colors, ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '4472C4', 'ED7D31'])
    assertOrder(chart, ['<c:roundedCorners', '<c:chart>', '<c:autoTitleDeleted', '<c:plotArea>', '<c:barChart>', '<c:gapWidth', '<c:axId', '<c:catAx>', '<c:valAx>', '<c:legend>', '<c:plotVisOnly', '<c:dispBlanksAs'])
})

test('a color option replaces the palette color and is normalized', async () => {
    const { parts } = await oneChart({ type: 'column', series: [{ values: 'B', color: '#ff0000' }, { values: 'C', color: '00ff00' }] })
    assert.ok(parts['xl/charts/chart1.xml'].includes('<a:srgbClr val="FF0000"/>'))
    assert.ok(parts['xl/charts/chart1.xml'].includes('<a:srgbClr val="00FF00"/>'))
})

test('stacked column and bar charts set the overlap and the direction', async () => {
    const stacked = (await oneChart({ type: 'column', grouping: 'stacked', series: [{ values: 'B' }, { values: 'C' }] })).parts['xl/charts/chart1.xml']
    assert.ok(stacked.includes('<c:grouping val="stacked"/>'))
    assert.ok(stacked.includes('<c:gapWidth val="150"/><c:overlap val="100"/><c:axId'))
    const bar = (await oneChart({ type: 'bar', series: [{ values: 'B' }] })).parts['xl/charts/chart1.xml']
    assert.ok(bar.includes('<c:barDir val="bar"/><c:grouping val="clustered"/>'))
    assert.ok(bar.includes('<c:axPos val="l"/>') && bar.includes('<c:axPos val="b"/>'))
    assert.ok(!bar.includes('<c:overlap'))
})

test('a line chart has markers by default and none with markers: false', async () => {
    const withMarkers = (await oneChart({ type: 'line', series: [{ values: 'B' }] })).parts['xl/charts/chart1.xml']
    assert.ok(withMarkers.includes('<c:grouping val="standard"/>'))
    assert.ok(withMarkers.includes('<c:symbol val="circle"/>'))
    assert.ok(withMarkers.includes('<c:smooth val="0"/></c:ser><c:marker val="1"/>'))
    const plain = (await oneChart({ type: 'line', markers: false, series: [{ values: 'B' }] })).parts['xl/charts/chart1.xml']
    assert.ok(plain.includes('<c:symbol val="none"/>'))
    assert.ok(plain.includes('<c:marker val="0"/>'))
    const line = withMarkers.slice(withMarkers.indexOf('<c:ser>'), withMarkers.indexOf('</c:ser>'))
    assertOrder(line, ['<c:idx', '<c:order', '<c:tx>', '<c:spPr>', '<c:marker>', '<c:val>', '<c:smooth'])
})

test('a pie chart has one series, varyColors, percent labels and no axes', async () => {
    const { parts } = await oneChart({ type: 'pie', categories: 'A', dataLabels: 'percent', numberFormat: '0.0%' })
    const chart = parts['xl/charts/chart1.xml']
    assert.ok(chart.includes('<c:pieChart><c:varyColors val="1"/>'))
    assert.ok(chart.includes('<c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/>'))
    assert.ok(chart.includes('<c:numFmt formatCode="0.0%" sourceLinked="0"/>'))
    assert.ok(!chart.includes('<c:catAx>') && !chart.includes('<c:valAx>'))
    assert.ok(!chart.includes('<a:srgbClr'))
    assertOrder(chart, ['<c:pieChart>', '<c:ser>', '<c:cat>', '<c:val>', '<c:firstSliceAng', '</c:pieChart>', '<c:legend>'])
})

test('title, axis titles, legend, gridlines and the value axis format', async () => {
    const { parts } = await oneChart({
        type: 'column', title: 'Sales & <costs>', xAxisTitle: 'Month', yAxisTitle: 'Amount', legend: 'bottom', gridlines: false, numberFormat: '#,##0 "units"'
    })
    const chart = parts['xl/charts/chart1.xml']
    assert.ok(chart.includes('<a:t>Sales &amp; &lt;costs&gt;</a:t>'))
    assert.ok(chart.includes('<c:autoTitleDeleted val="0"/>'))
    assert.ok(chart.includes('<a:t>Month</a:t>') && chart.includes('<a:t>Amount</a:t>'))
    assert.ok(chart.includes('<c:legendPos val="b"/>'))
    assert.ok(!chart.includes('<c:majorGridlines'))
    assert.ok(chart.includes('<c:numFmt formatCode="#,##0 &quot;units&quot;" sourceLinked="0"/>'))
    assertOrder(chart.slice(chart.indexOf('<c:valAx>')), ['<c:axId', '<c:scaling>', '<c:delete', '<c:axPos', '<c:title>', '<c:numFmt', '<c:majorTickMark', '<c:crossAx', '<c:crossBetween'])
    const none = (await oneChart({ type: 'column', legend: 'none' })).parts['xl/charts/chart1.xml']
    assert.ok(!none.includes('<c:legend>'))
    const grid = (await oneChart({ type: 'column' })).parts['xl/charts/chart1.xml']
    assert.ok(grid.includes('<c:majorGridlines>'))
})

test('a literal series name replaces the header cell reference', async () => {
    const { parts } = await oneChart({ type: 'column', series: [{ values: 'B', name: 'Sales' }, { values: 'C' }] })
    const chart = parts['xl/charts/chart1.xml']
    assert.ok(chart.includes('<c:tx><c:v>Sales</c:v></c:tx>'))
    assert.ok(chart.includes("<c:tx><c:strRef><c:f>'Sheet1'!$C$1</c:f></c:strRef></c:tx>"))
})

test('range resolver: key, explicit range, one row, absolute and reversed forms', async () => {
    const { parts } = await oneChart({
        type: 'column', categories: '$A$2:$A$5',
        series: [{ values: { key: 'cost' } }, { values: 'B2:B5' }, { values: 'B3:E3' }, { values: 'D9:D2' }, { values: 'C4' }]
    })
    const chart = parts['xl/charts/chart1.xml']
    assert.ok(chart.includes("<c:f>'Sheet1'!$C$2:$C$13</c:f>"))
    assert.ok(chart.includes("<c:f>'Sheet1'!$B$2:$B$5</c:f>"))
    assert.ok(chart.includes("<c:f>'Sheet1'!$B$3:$E$3</c:f>"))
    assert.ok(chart.includes("<c:f>'Sheet1'!$D$2:$D$9</c:f>"))
    assert.ok(chart.includes("<c:f>'Sheet1'!$C$4</c:f>"))
    assert.ok(chart.includes("<c:cat><c:strRef><c:f>'Sheet1'!$A$2:$A$5</c:f>"))
})

test('range resolver: header rows move the first data row and set the name cell', async () => {
    const { parts } = await build(async writer => {
        await writer.writeHeader('<tr><th colspan="2">Group</th></tr><tr><th>Name</th><th>Total</th></tr>')
        await writer.writeRows([{ cells: [{ value: 'a' }, { value: 1 }] }, { cells: [{ value: 'b' }, { value: 2 }] }])
        await writer.addChart({ type: 'column', cell: 'D1', categories: 'A', series: [{ values: 'B' }] })
    })
    const chart = parts['xl/charts/chart1.xml']
    assert.ok(chart.includes("<c:f>'Sheet1'!$B$3:$B$4</c:f>"))
    assert.ok(chart.includes("<c:f>'Sheet1'!$B$2</c:f>"))
})

test('range resolver: no header rows gives no default series name', async () => {
    const { parts } = await build(async writer => {
        await writer.writeRows([{ cells: [{ value: 'a' }, { value: 1 }] }, { cells: [{ value: 'b' }, { value: 2 }] }])
        await writer.addChart({ type: 'column', cell: 'D1', series: [{ values: 'B' }] })
    })
    const chart = parts['xl/charts/chart1.xml']
    assert.ok(chart.includes("<c:f>'Sheet1'!$B$1:$B$2</c:f>"))
    assert.ok(!chart.includes('<c:tx>'))
})

test('range resolver: a sheet with no data rows gives the first data row', async () => {
    const { parts } = await build(async writer => {
        await writer.writeHeader('<tr><th>A</th><th>B</th></tr>')
        await writer.addChart({ type: 'column', cell: 'D1', series: [{ values: 'B' }] })
    })
    assert.ok(parts['xl/charts/chart1.xml'].includes("<c:f>'Sheet1'!$B$2:$B$2</c:f>"))
})

test('a chart on a summary sheet reads a closed data sheet', async () => {
    const { parts, result } = await build(async writer => {
        await writer.writeObjects(monthObjects(5), columns)
        await writer.addSheet('Summary', { position: 0 })
        await writer.writeRows([{ cells: [{ value: 'Dashboard' }] }])
        await writer.addChart({ type: 'bar', cell: 'C2', dataSheet: 'sheet1', categories: 'A', series: [{ values: { key: 'revenue' } }] })
        await writer.addChart({ type: 'line', cell: 'C20', dataSheet: 'Sheet1', series: [{ values: 'C' }] })
    })
    assert.deepEqual(result.sheets.map(sheet => sheet.name), ['Summary', 'Sheet1'])
    assert.ok(parts['xl/charts/chart1.xml'].includes("<c:f>'Sheet1'!$B$2:$B$6</c:f>"))
    assert.ok(parts['xl/charts/chart2.xml'].includes("<c:f>'Sheet1'!$C$2:$C$6</c:f>"))
    assert.ok(parts['xl/worksheets/_rels/sheet2.xml.rels'].includes('drawing1.xml'))
    assert.ok(!parts['xl/worksheets/sheet1.xml'].includes('<drawing'))
})

test('charts are numbered across sheets in placement order, also with a tab position', async () => {
    const { parts } = await build(async writer => {
        await writer.writeObjects(monthObjects(3), columns)
        await writer.addChart({ type: 'column', cell: 'F1', series: [{ values: 'B' }] })
        await writer.addSheet('Second', { position: 0 })
        await writer.writeObjects(monthObjects(4), columns)
        await writer.addChart({ type: 'line', cell: 'F1', series: [{ values: 'B' }] })
        await writer.addChart({ type: 'pie', cell: 'F20', series: [{ values: 'C' }] })
        await writer.addSheet('Third')
        await writer.writeObjects(monthObjects(2), columns)
        await writer.addChart({ type: 'bar', cell: 'F1', dataSheet: 'Sheet1', series: [{ values: 'B' }] })
    })
    assert.ok(parts['xl/charts/chart1.xml'].includes('<c:barDir val="col"/>') && parts['xl/charts/chart1.xml'].includes("'Sheet1'!$B$2:$B$4"))
    assert.ok(parts['xl/charts/chart2.xml'].includes('<c:lineChart>') && parts['xl/charts/chart2.xml'].includes("'Second'!$B$2:$B$5"))
    assert.ok(parts['xl/charts/chart3.xml'].includes('<c:pieChart>'))
    assert.ok(parts['xl/charts/chart4.xml'].includes('<c:barDir val="bar"/>') && parts['xl/charts/chart4.xml'].includes("'Sheet1'!$B$2:$B$4"))
    assert.ok(parts['xl/drawings/_rels/drawing2.xml.rels'].includes('chart2.xml') && parts['xl/drawings/_rels/drawing2.xml.rels'].includes('chart3.xml'))
    for (let chart = 1; chart <= 4; chart++) assert.ok(parts['[Content_Types].xml'].includes(`/xl/charts/chart${chart}.xml`))
    assert.ok(!parts['[Content_Types].xml'].includes('/xl/charts/chart5.xml'))
})

test('pictures and charts share one drawing, one shape id sequence and one relationship order', async () => {
    const { parts, result } = await build(async writer => {
        await writer.writeObjects(monthObjects(3), columns)
        await writer.addImage(buildPng(8, 8), { cell: 'F1' })
        await writer.addChart({ type: 'column', cell: 'F5', series: [{ values: 'B' }] })
        await writer.addImage(buildPng(9, 9), { cell: 'F25' })
        await writer.addImage(buildPng(8, 8), { cell: 'H25' })
        await writer.addChart({ type: 'pie', cell: 'F30', series: [{ values: 'C' }] })
    })
    const drawing = parts['xl/drawings/drawing1.xml']
    const ids = [...drawing.matchAll(/<xdr:cNvPr id="(\d+)" name="([^"]+)"/g)].map(match => `${match[1]}:${match[2]}`)
    assert.deepEqual(ids, ['2:Picture 1', '3:Chart 2', '4:Picture 3', '5:Picture 4', '6:Chart 5'])
    const relationships = [...drawing.matchAll(/r:(?:embed|id)="(rId\d+)"/g)].map(match => match[1])
    assert.deepEqual(relationships, ['rId1', 'rId2', 'rId3', 'rId1', 'rId4'])
    const rels = parts['xl/drawings/_rels/drawing1.xml.rels']
    assert.ok(rels.includes('Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"'))
    assert.ok(rels.includes('Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"'))
    assert.ok(rels.includes('Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.png"'))
    assert.ok(rels.includes('Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart2.xml"'))
    assert.equal(result.images, 3)
})

test('a chart-only workbook has no image count and no media', async () => {
    const { names, result } = await oneChart({ type: 'column' })
    assert.equal(result.images, undefined)
    assert.equal(result.skippedImages, undefined)
    assert.ok(names.includes('xl/charts/chart1.xml'))
})

test('placement: size, offset and the cell', async () => {
    const xml = chartAnchorXml(7, 3, 5, 9, 11, 13, { width: 300, height: 200 })
    assert.ok(xml.startsWith('<xdr:oneCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>' + 11 * 9525 + '</xdr:colOff><xdr:row>9</xdr:row>'))
    assert.ok(xml.includes('<xdr:cNvPr id="7" name="Chart 6"/>'))
    assert.ok(xml.includes('r:id="rId3"'))
    assert.equal(
        drawingRelationshipsXml([{ kind: 'chart', target: 4 }], () => 'x'),
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart4.xml"/></Relationships>'
    )
    const { parts } = await oneChart({ type: 'column', cell: 'AB10', width: 640, height: 360, offsetX: 5, offsetY: 6 })
    const drawing = parts['xl/drawings/drawing1.xml']
    assert.ok(drawing.includes(`<xdr:col>27</xdr:col><xdr:colOff>${5 * 9525}</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>${6 * 9525}</xdr:rowOff>`))
    assert.ok(drawing.includes(`<xdr:ext cx="${640 * 9525}" cy="${360 * 9525}"/>`))
})

test('the rows read back the same with and without charts', async () => {
    const withChart = await build(async writer => {
        await writer.writeObjects(monthObjects(40), columns)
        await writer.addChart({ type: 'column', cell: 'F2', categories: 'A', series: [{ values: 'B' }, { values: 'C' }] })
        await writer.addSheet('Two')
        await writer.writeObjects(monthObjects(3), columns)
    })
    const without = await build(async writer => {
        await writer.writeObjects(monthObjects(40), columns)
        await writer.addSheet('Two')
        await writer.writeObjects(monthObjects(3), columns)
    })
    async function read(bytes: Buffer, sheet: string) {
        const rows = []
        for await (const row of readRows(bytes, { sheet })) rows.push(row.values)
        return rows
    }
    assert.equal((await read(withChart.bytes, 'Sheet1')).length, 41)
    assert.deepEqual(await read(withChart.bytes, 'Sheet1'), await read(without.bytes, 'Sheet1'))
    assert.deepEqual(await read(withChart.bytes, 'Two'), await read(without.bytes, 'Two'))
})

function contentHash(zip: Uint8Array): string {
    const files = unzipSync(zip)
    const hash = createHash('sha256')
    for (const name of Object.keys(files).sort()) {
        // Version 0.23.0 wrote this attribute in each text cell.
        const content = name.startsWith('xl/worksheets/sheet') ? Buffer.from(files[name]).toString('utf8').replace(/<t>/g, '<t xml:space="preserve">') : files[name]
        hash.update(name).update('\0').update(content).update('\0')
    }
    return hash.digest('hex')
}

test('plain and image-only workbooks have the same entries and bytes as 0.23.0, except the space attribute of the texts (the compression is not compared, because zlib builds differ)', async () => {
    const realNow = Date.now
    Date.now = () => 1700000000000
    try {
        const hash = async (write: (writer: Writer) => Promise<void>) => contentHash((await build(write)).bytes)
        const png = buildPng(40, 30)
        const small = buildPng(20, 10)
        assert.equal(await hash(async writer => {
            await writer.writeHeader('<tr><th>A</th><th>B</th></tr>')
            await writer.writeRows([{ cells: [{ value: 'x' }, { value: 1 }] }, { cells: [{ value: 'y' }, { value: 2 }] }])
        }), 'b7bcd1d4de329545d22b59198297d3f6f917a0f432072cf2ba34f79d217c7596')
        assert.equal(await hash(async writer => {
            await writer.writeRows([{ cells: [{ value: 'x' }] }])
            await writer.addSheet('Two', { position: 0 })
            await writer.writeRows([{ cells: [{ value: 'z' }] }])
        }), 'a34459eec2d5faf0b677b48a2693edb39c881a4094f850e81ad2e0726a1dcd82')
        assert.equal(await hash(async writer => {
            await writer.writeRows([{ cells: [{ value: 'x' }] }])
            await writer.addImage(png, { cell: 'C3', alt: 'logo' })
            await writer.addImage(small, { cell: 'D5', width: 50 })
            await writer.addImage(png, { cell: 'E7' })
        }), '737e7bdc044a3e4f1a8c678fceced213a4564ba1f0d8744d3102eb855c0b867d')
        assert.equal(await hash(async writer => {
            await writer.writeRows([{ cells: [{ value: 'x' }, { value: '', image: { source: png } }] }, { cells: [{ value: 'y' }, { value: '', image: { source: small } }] }])
            await writer.addSheet('S2')
            await writer.writeRows([{ cells: [{ value: '', image: { source: png } }] }])
            await writer.addImage(small, { cell: 'B2' })
        }), '0a6671dfc9949f6580c034fd2b5ccf2fb5e6069b5ecf8e4b8eb8eb561ae9d735')
    } finally {
        Date.now = realNow
    }
})

test('ChartError has a code and a name', () => {
    const error = new ChartError('BAD_RANGE', 'x')
    assert.equal(error.code, 'BAD_RANGE')
    assert.equal(error.name, 'ChartError')
    assert.ok(error instanceof Error)
})
