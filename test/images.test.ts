import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable } from 'stream'
import { strFromU8, unzipSync } from 'fflate'
import { AddImageOptions, ImageError, ImageSource, createXlsxWriter, image, readRows } from '../index'
import { alignedOffset, cellAnchorXml, columnPixels, fitBox, fitWidth, requestedSize, rowPixels, spanPixels } from '../src/drawing-part'
import { parseCellReference } from '../src/image-anchor'
import { buildGif, buildJpeg, buildPng } from './support/build-image'
import { CollectingWritable } from './support/convert-helpers'
import { colorPng } from './support/real-image'

type Options = NonNullable<Parameters<typeof createXlsxWriter>[1]>

function tempFolder(): string {
    return fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-image-test-'))
}

function leftovers(folder: string): string[] {
    return fs.readdirSync(folder)
}

function parts(bytes: Buffer): Record<string, string> {
    const result: Record<string, string> = {}
    const entries = unzipSync(bytes)
    for (const name of Object.keys(entries)) result[name] = name.startsWith('xl/media/') ? `${entries[name].length} bytes` : strFromU8(entries[name])
    return result
}

function cellImageRow(source: ImageSource, extra: Record<string, unknown> = {}, value = '') {
    return { cells: [{ value }, { value: '', image: { source, ...extra } }] }
}

async function build(options: Options, write: (writer: ReturnType<typeof createXlsxWriter>) => Promise<void>) {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink, options)
    await write(writer)
    const result = await writer.end()
    return { bytes: sink.bytes, result, parts: parts(sink.bytes) }
}

test('pixel math: column pixels, spans, row pixels', () => {
    assert.equal(columnPixels(undefined), 64)
    assert.equal(columnPixels(10.83203125), 76)
    assert.equal(columnPixels(20), Math.floor((5120 + 18) * 7 / 256))
    assert.equal(spanPixels([10, undefined, 10], 0, 3), columnPixels(10) * 2 + 64)
    assert.equal(rowPixels(15), 20)
    assert.equal(rowPixels(409.5), 546)
})

test('pixel math: requested size and fit use floor steps', () => {
    assert.deepEqual(requestedSize(100, 50, undefined, undefined), { width: 100, height: 50 })
    assert.deepEqual(requestedSize(100, 50, 33, undefined), { width: 33, height: 16 })
    assert.deepEqual(requestedSize(100, 50, undefined, 7), { width: 14, height: 7 })
    assert.deepEqual(requestedSize(100, 50, 10, 99), { width: 10, height: 99 })
    assert.deepEqual(requestedSize(10, 1, undefined, 1), { width: 10, height: 1 })
    assert.deepEqual(requestedSize(1, 100, 1, undefined), { width: 1, height: 100 })
    assert.deepEqual(fitWidth(100, 50, 200), { width: 100, height: 50 })
    assert.deepEqual(fitWidth(100, 51, 33), { width: 33, height: 16 })
    assert.deepEqual(fitBox(100, 100, 50, 200), { width: 50, height: 50 })
    assert.deepEqual(fitBox(100, 100, 200, 30), { width: 30, height: 30 })
    assert.deepEqual(fitBox(1000, 1, 10, 10), { width: 10, height: 1 })
    assert.equal(alignedOffset(11, 'start'), 0)
    assert.equal(alignedOffset(11, 'middle'), 5)
    assert.equal(alignedOffset(11, 'end'), 11)
})

test('cell anchor: the offsets move into the next column and use EMU', () => {
    const xml = cellAnchorXml(7, 3, 'a & b', [10, 10], 0, 4, 70, 2, { width: 20, height: 10 })
    const first = columnPixels(10)
    assert.ok(xml.includes(`<xdr:from><xdr:col>0</xdr:col><xdr:colOff>${70 * 9525}</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>${2 * 9525}</xdr:rowOff></xdr:from>`) || first <= 70)
    assert.ok(xml.includes('<xdr:to><xdr:col>1</xdr:col>'))
    assert.ok(xml.includes('descr="a &amp; b"'))
    assert.ok(xml.includes('r:embed="rId3"'))
    assert.ok(xml.includes('<xdr:cNvPr id="7" name="Picture 6"'))
    assert.ok(xml.includes(`<a:ext cx="${20 * 9525}" cy="${10 * 9525}"/>`))
})

test('cell references', () => {
    assert.deepEqual(parseCellReference('A1'), { column: 0, row: 0 })
    assert.deepEqual(parseCellReference('xfd1048576'), { column: 16383, row: 1048575 })
    for (const bad of ['', 'A0', '1A', 'XFE1', 'A1048577', 'AAAA1', 'A-1']) assert.throws(() => parseCellReference(bad), /cell/)
})

test('a picture in a cell makes drawing, relationships, media and content types', async () => {
    const png = colorPng(60, 40, 255)
    const { parts: files, result } = await build({}, async writer => {
        await writer.writeHeader('<tr><th>Name</th><th>Picture</th></tr>')
        await writer.writeRows([cellImageRow(png, { alt: 'red' }, 'one'), cellImageRow(buildJpeg(10, 10)), cellImageRow(buildGif(8, 8))])
    })
    assert.deepEqual(result, { rows: 4, sheets: [{ name: 'Sheet1', rows: 4 }], images: 3, skippedImages: 0 })
    assert.deepEqual(Object.keys(files).sort(), [
        '[Content_Types].xml', '_rels/.rels', 'xl/_rels/workbook.xml.rels', 'xl/drawings/_rels/drawing1.xml.rels', 'xl/drawings/drawing1.xml',
        'xl/media/image1.png', 'xl/media/image2.jpeg', 'xl/media/image3.gif', 'xl/styles.xml', 'xl/workbook.xml', 'xl/worksheets/_rels/sheet1.xml.rels', 'xl/worksheets/sheet1.xml'
    ])
    const types = files['[Content_Types].xml']
    assert.ok(types.includes('<Default Extension="png" ContentType="image/png"/>'))
    assert.ok(types.includes('<Default Extension="jpeg" ContentType="image/jpeg"/>'))
    assert.ok(types.includes('<Default Extension="gif" ContentType="image/gif"/>'))
    assert.ok(types.includes('<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'))
    assert.ok(files['xl/worksheets/sheet1.xml'].endsWith('header="0.3" footer="0.3"/><drawing r:id="rId1"/></worksheet>'))
    assert.ok(files['xl/worksheets/_rels/sheet1.xml.rels'].includes('Target="../drawings/drawing1.xml"'))
    const rels = files['xl/drawings/_rels/drawing1.xml.rels']
    assert.ok(rels.includes('Id="rId1"') && rels.includes('Target="../media/image1.png"'))
    assert.ok(rels.includes('Target="../media/image2.jpeg"') && rels.includes('Target="../media/image3.gif"'))
    assert.equal((files['xl/drawings/drawing1.xml'].match(/<xdr:twoCellAnchor editAs="twoCell">/g) ?? []).length, 3)
    assert.ok(files['xl/drawings/drawing1.xml'].includes('descr="red"'))
})

test('a picture makes its row higher and scales down to the column width', async () => {
    const { parts: files } = await build({ columnWidths: [10, 10] }, async writer => {
        await writer.writeRows([cellImageRow(colorPng(300, 100, 1), {}, 'x'), cellImageRow(colorPng(20, 10, 2), {}, 'y')])
    })
    const sheet = files['xl/worksheets/sheet1.xml']
    const boxWidth = columnPixels(10) - 4
    const scaledHeight = Math.floor(100 * boxWidth / 300)
    assert.ok(sheet.includes(`<row r="1" ht="${(scaledHeight + 4) * 0.75}" customHeight="1">`))
    assert.ok(sheet.includes('<row r="2" ht="15" customHeight="1">'))
    const drawing = files['xl/drawings/drawing1.xml']
    assert.ok(drawing.includes(`<a:ext cx="${boxWidth * 9525}" cy="${scaledHeight * 9525}"/>`))
})

test('a row is capped by maxRowHeight and the picture scales down', async () => {
    const { parts: files } = await build({ columnWidths: [60, 60], maxRowHeight: 30 }, async writer => {
        await writer.writeRows([cellImageRow(colorPng(100, 100, 1))])
    })
    assert.ok(files['xl/worksheets/sheet1.xml'].includes('ht="30"'))
    const box = rowPixels(30) - 4
    assert.ok(files['xl/drawings/drawing1.xml'].includes(`<a:ext cx="${box * 9525}" cy="${box * 9525}"/>`))
})

test('automatic column width counts the picture width at 7 pixels for each character', async () => {
    const { parts: files } = await build({}, async writer => {
        await writer.writeRows([cellImageRow(colorPng(280, 10, 1))])
    })
    const characters = Math.min(Math.max(Math.ceil(280 / 7) + 2, 10), 50)
    const width = Math.floor((characters * 6 + 5) / 6 * 256) / 256
    assert.ok(files['xl/worksheets/sheet1.xml'].includes(`<col min="2" max="2" width="${width}" customWidth="1"/>`))
})

test('text align and vertical align place the picture in the cell box', async () => {
    const png = colorPng(20, 20, 3)
    const { parts: files } = await build({ columnWidths: [30, 30] }, async writer => {
        await writer.writeRows([
            { cells: [{ value: '' }, { value: '', image: { source: png }, style: { textAlign: 'left', verticalAlign: 'top' } }] },
            { cells: [{ value: '' }, { value: '', image: { source: png }, style: { textAlign: 'right', verticalAlign: 'bottom' } }] }
        ])
    })
    const drawing = files['xl/drawings/drawing1.xml']
    assert.ok(drawing.includes(`<xdr:from><xdr:col>1</xdr:col><xdr:colOff>${2 * 9525}</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>${2 * 9525}</xdr:rowOff></xdr:from>`))
    const boxWidth = columnPixels(30) - 4
    const rightOffset = 2 + boxWidth - 20
    assert.ok(drawing.includes(`<xdr:from><xdr:col>1</xdr:col><xdr:colOff>${rightOffset * 9525}</xdr:colOff><xdr:row>1</xdr:row>`))
})

test('colspan adds the widths of the spanned columns', async () => {
    const { parts: files } = await build({ columnWidths: [10, 10, 10] }, async writer => {
        await writer.writeRows([{ cells: [{ value: '', colspan: 3, image: { source: colorPng(200, 20, 4) } }] }])
    })
    assert.ok(files['xl/drawings/drawing1.xml'].includes(`<a:ext cx="${200 * 9525}" cy="${20 * 9525}"/>`))
    assert.ok(files['xl/drawings/drawing1.xml'].includes('<xdr:to><xdr:col>'))
})

test('the same image gives one media part, also from different sources', async () => {
    const folder = tempFolder()
    const png = colorPng(16, 16, 9)
    const source = tempFolder()
    const file = path.join(source, 'same.png')
    fs.writeFileSync(file, png)
    const other = colorPng(16, 16, 10)
    const { parts: files, result } = await build({ tempDir: folder }, async writer => {
        await writer.writeRows([
            cellImageRow(png), cellImageRow(Buffer.from(png)), cellImageRow(file), cellImageRow(Readable.from([png.subarray(0, 10), png.subarray(10)])),
            cellImageRow('data:image/png;base64,' + png.toString('base64')), cellImageRow(other), cellImageRow(png), cellImageRow(other)
        ])
    })
    assert.equal(result.images, 8)
    const media = Object.keys(files).filter(name => name.startsWith('xl/media/'))
    assert.deepEqual(media.sort(), ['xl/media/image1.png', 'xl/media/image2.png'])
    assert.equal(files['xl/media/image1.png'], `${png.length} bytes`)
    assert.equal(files['xl/media/image2.png'], `${other.length} bytes`)
    assert.equal((files['xl/drawings/_rels/drawing1.xml.rels'].match(/<Relationship /g) ?? []).length, 2)
    assert.deepEqual(leftovers(folder), [])
})

test('a duplicate after a bad image does not move the media bytes', async () => {
    const first = colorPng(8, 8, 1)
    const second = colorPng(9, 9, 2)
    const { bytes } = await build({}, async writer => {
        await writer.writeRows([cellImageRow(first), cellImageRow(Buffer.from('not an image')), cellImageRow(first), cellImageRow(second), cellImageRow(first)])
    })
    const entries = unzipSync(bytes)
    assert.deepEqual(Buffer.from(entries['xl/media/image1.png']), first)
    assert.deepEqual(Buffer.from(entries['xl/media/image2.png']), second)
})

test('a bad image is skipped, the cell keeps its text, and the result counts it', async () => {
    const { parts: files, result } = await build({}, async writer => {
        await writer.writeRows([
            { cells: [{ value: 'keep', image: { source: Buffer.from('not an image') } }] },
            { cells: [{ value: '', image: { source: Buffer.from('abc'), alt: 'alternative' } }] },
            { cells: [{ value: 'ok', image: { source: 5 as unknown as Buffer } }] },
            { cells: [{ value: 'file', image: { source: path.join(os.tmpdir(), 'xlsx-tools-no-such-file.png') } }] }
        ])
    })
    assert.equal(result.images, 0)
    assert.equal(result.skippedImages, 4)
    assert.ok(files['xl/worksheets/sheet1.xml'].includes('keep'))
    assert.ok(files['xl/worksheets/sheet1.xml'].includes('alternative'))
    assert.equal(files['xl/drawings/drawing1.xml'], undefined)
    assert.ok(!files['xl/worksheets/sheet1.xml'].includes('<drawing'))
})

test('maxImageBytes skips a big image, also from a stream, a file and a data URI', async () => {
    const folder = tempFolder()
    const big = colorPng(200, 200, 5)
    const source = tempFolder()
    const file = path.join(source, 'big.png')
    fs.writeFileSync(file, big)
    const { result } = await build({ maxImageBytes: big.length - 1, tempDir: folder }, async writer => {
        await writer.writeRows([cellImageRow(big), cellImageRow(file), cellImageRow(Readable.from([big])), cellImageRow('data:image/png;base64,' + big.toString('base64')), cellImageRow(colorPng(2, 2, 1))])
    })
    assert.equal(result.skippedImages, 4)
    assert.equal(result.images, 1)
    assert.deepEqual(leftovers(folder), [])
})

test('onImageError error throws ImageError with the code and removes the output', async () => {
    const folder = tempFolder()
    const output = path.join(folder, 'out.xlsx')
    const writer = createXlsxWriter(output, { onImageError: 'error', tempDir: folder })
    await assert.rejects(writer.writeRows([cellImageRow(Buffer.from('GIF89a'))]), (error: ImageError) => {
        assert.equal(error.name, 'ImageError')
        assert.equal(error.code, 'BAD_IMAGE')
        assert.match(error.message, /Image in row 1, cell 2/)
        return true
    })
    assert.deepEqual(leftovers(folder), [])
    const webp = createXlsxWriter(path.join(folder, 'w.xlsx'), { onImageError: 'error', tempDir: folder })
    await assert.rejects(webp.writeRows([cellImageRow(Buffer.concat([Buffer.from('RIFF'), Buffer.alloc(4), Buffer.from('WEBPVP8 ')]))]), { code: 'UNSUPPORTED_IMAGE' })
    const large = createXlsxWriter(path.join(folder, 'l.xlsx'), { onImageError: 'error', tempDir: folder, maxImageBytes: 10 })
    await assert.rejects(large.writeRows([cellImageRow(colorPng(4, 4, 1))]), { code: 'IMAGE_TOO_LARGE' })
    assert.deepEqual(leftovers(folder), [])
})

test('workbook limits always throw, also in skip mode', async () => {
    const folder = tempFolder()
    const output = (name: string) => path.join(folder, name)
    const images = (count: number) => {
        const rows = []
        for (let index = 0; index < count; index++) rows.push(cellImageRow(colorPng(2, 2, index)))
        return rows
    }
    await assert.rejects(createXlsxWriter(output('a.xlsx'), { maxImages: 3, tempDir: folder }).writeRows(images(4)), { code: 'TOO_MANY_IMAGES' })
    await assert.rejects(createXlsxWriter(output('b.xlsx'), { maxImageFiles: 2, tempDir: folder }).writeRows(images(3)), { code: 'TOO_MANY_IMAGE_FILES' })
    const total = colorPng(2, 2, 0).length + colorPng(2, 2, 1).length
    await assert.rejects(createXlsxWriter(output('c.xlsx'), { maxImageTotalBytes: total - 1, tempDir: folder }).writeRows(images(2)), { code: 'IMAGE_TOTAL_TOO_LARGE' })
    const same = createXlsxWriter(output('d.xlsx'), { maxImages: 3, maxImageFiles: 1, tempDir: folder })
    await same.writeRows([cellImageRow(colorPng(2, 2, 1)), cellImageRow(colorPng(2, 2, 1)), cellImageRow(colorPng(2, 2, 1))])
    await same.end()
    assert.deepEqual(leftovers(folder).sort(), ['d.xlsx'])
})

test('the writer fails before it makes a file that the reader refuses (more than 20,000 zip entries)', async () => {
    const folder = tempFolder()
    const writer = createXlsxWriter(path.join(folder, 'many.xlsx'), { maxImageFiles: 30000, tempDir: folder })
    const rows: any[] = []
    for (let index = 0; index < 20000; index++) rows.push(cellImageRow(colorPng(1, 1, index & 255, (index >> 8) & 255, 7)))
    await assert.rejects(writer.writeRows(rows), (error: ImageError) => error.code === 'TOO_MANY_ENTRIES' && /20000/.test(error.message))
    assert.deepEqual(leftovers(folder), [])
})

test('a file at the entry limit opens with the reader', async () => {
    const folder = tempFolder()
    const output = path.join(folder, 'edge.xlsx')
    const writer = createXlsxWriter(output, { maxImageFiles: 30000, tempDir: folder })
    const rows: any[] = []
    for (let index = 0; index < 19900; index++) rows.push({ cells: [{ value: index }, { value: '', image: { source: colorPng(1, 1, index & 255, (index >> 8) & 255, 7) } }] })
    for (let start = 0; start < rows.length; start += 1000) await writer.writeRows(rows.slice(start, start + 1000))
    await writer.end()
    let count = 0
    for await (const row of readRows(output)) {
        assert.equal(row.values[0], count)
        count++
    }
    assert.equal(count, 19900)
})

test('temp files are removed after end, abort and a failed write', async () => {
    const folder = tempFolder()
    const ended = createXlsxWriter(path.join(folder, 'ok.xlsx'), { tempDir: folder })
    await ended.writeRows([cellImageRow(colorPng(4, 4, 1))])
    assert.equal(leftovers(folder).filter(name => name !== 'ok.xlsx' && !name.endsWith('.tmp')).length, 1)
    await ended.end()
    assert.deepEqual(leftovers(folder), ['ok.xlsx'])

    const aborted = createXlsxWriter(path.join(folder, 'aborted.xlsx'), { tempDir: folder })
    const rows: any[] = []
    for (let index = 0; index < 2000; index++) rows.push(cellImageRow(colorPng(40, 40, index & 255), { alt: 'x'.repeat(100) }))
    await aborted.writeRows(rows)
    await aborted.abort()
    assert.deepEqual(leftovers(folder), ['ok.xlsx'])

    const failing = createXlsxWriter(path.join(folder, 'failing.xlsx'), { tempDir: folder, maxRows: 2 })
    await assert.rejects(failing.writeRows([cellImageRow(colorPng(4, 4, 1)), cellImageRow(colorPng(4, 4, 2)), cellImageRow(colorPng(4, 4, 3))]))
    assert.deepEqual(leftovers(folder), ['ok.xlsx'])
})

test('a writer without images makes no temp folder and no image fields', async () => {
    const folder = tempFolder()
    const { result, parts: files } = await build({ tempDir: folder }, async writer => {
        await writer.writeRows([{ cells: [{ value: 'a' }] }])
    })
    assert.deepEqual(result, { rows: 1, sheets: [{ name: 'Sheet1', rows: 1 }] })
    assert.ok(!Object.keys(files).some(name => name.includes('drawing') || name.includes('media')))
    assert.ok(!files['[Content_Types].xml'].includes('image/'))
    assert.deepEqual(leftovers(folder), [])
})

test('batch size does not change the output', async () => {
    const rows: any[] = []
    for (let index = 0; index < 300; index++) {
        rows.push({ cells: [{ value: index }, { value: '', image: { source: colorPng(10 + (index % 5), 12, index % 7), alt: `row ${index}` } }] })
    }
    const outputs: Record<string, string>[] = []
    for (const size of [1, 7, 300]) {
        const { parts: files } = await build({ widthSampleRows: 50 }, async writer => {
            for (let start = 0; start < rows.length; start += size) await writer.writeRows(rows.slice(start, start + size))
        })
        outputs.push(files)
    }
    assert.deepEqual(outputs[1], outputs[0])
    assert.deepEqual(outputs[2], outputs[0])
})

test('rows with images keep their text when the reader reads the file', async () => {
    const folder = tempFolder()
    const output = path.join(folder, 'round.xlsx')
    const writer = createXlsxWriter(output, { tempDir: folder })
    await writer.addSheet('Data')
    await writer.addImage(colorPng(50, 20, 1), { cell: 'D1', alt: 'logo' })
    await writer.writeHeader('<tr><th>Id</th><th>Name</th></tr>')
    await writer.writeRows([cellImageRow(colorPng(10, 10, 2), {}, 'first'), cellImageRow(colorPng(10, 10, 2), {}, 'second')])
    await writer.end()
    const rows: any[] = []
    for await (const row of readRows(output)) rows.push(row.values[0])
    assert.deepEqual(rows, ['Id', 'first', 'second'])
})

test('addImage checks its arguments', async () => {
    const attempt = (options: AddImageOptions) => createXlsxWriter(new CollectingWritable()).addImage(colorPng(2, 2, 1), options)
    await assert.rejects(attempt({ cell: 'bad' }), /cell/)
    await assert.rejects(attempt({ cell: 'A1', width: 0 }), /width/)
    await assert.rejects(attempt({ cell: 'A1', offsetX: -1 }), /offsetX/)
})

test('addImage writes a oneCellAnchor with the fixed size', async () => {
    const { parts: files, result } = await build({}, async writer => {
        await writer.addSheet('Logo')
        await writer.addImage(colorPng(80, 30, 1), { cell: 'C3', width: 40, offsetX: 4, offsetY: 6, alt: 'Company' })
        await writer.addImage(Buffer.from('bad'), { cell: 'A1' })
        await writer.writeRows([{ cells: [{ value: 'x' }] }])
    })
    assert.equal(result.images, 1)
    assert.equal(result.skippedImages, 1)
    const drawing = files['xl/drawings/drawing1.xml']
    assert.ok(drawing.includes(`<xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>${4 * 9525}</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>${6 * 9525}</xdr:rowOff></xdr:from>`))
    assert.ok(drawing.includes(`<xdr:ext cx="${40 * 9525}" cy="${15 * 9525}"/>`))
    assert.ok(files['xl/worksheets/sheet1.xml'].includes('<sheetData><row'))
})

test('each sheet has its own drawing, and the numbers follow the sheet order of closing', async () => {
    const { parts: files } = await build({}, async writer => {
        await writer.addSheet('One')
        await writer.writeRows([cellImageRow(colorPng(4, 4, 1))])
        await writer.addSheet('Two')
        await writer.writeRows([{ cells: [{ value: 'no picture' }] }])
        await writer.addSheet('Three')
        await writer.writeRows([cellImageRow(colorPng(4, 4, 1)), cellImageRow(colorPng(5, 5, 2))])
    })
    assert.ok(files['xl/worksheets/sheet1.xml'].includes('<drawing r:id="rId1"/>'))
    assert.ok(!files['xl/worksheets/sheet2.xml'].includes('<drawing'))
    assert.ok(files['xl/worksheets/sheet3.xml'].includes('<drawing r:id="rId1"/>'))
    assert.ok(files['xl/worksheets/_rels/sheet3.xml.rels'].includes('drawing2.xml'))
    assert.ok(files['xl/drawings/_rels/drawing2.xml.rels'].includes('image1.png'))
    assert.ok(files['xl/drawings/_rels/drawing2.xml.rels'].includes('image2.png'))
    assert.ok(files['[Content_Types].xml'].includes('/xl/drawings/drawing2.xml'))
})

test('writeObjects takes image() values', async () => {
    const png = colorPng(30, 30, 1)
    const { parts: files, result } = await build({}, async writer => {
        await writer.writeObjects([{ name: 'a', picture: image(png, { width: 15, alt: 'A' }) }, { name: 'b', picture: image(png) }])
    })
    assert.equal(result.images, 2)
    assert.ok(files['xl/drawings/drawing1.xml'].includes(`cx="${15 * 9525}" cy="${15 * 9525}"`))
    assert.ok(files['xl/drawings/drawing1.xml'].includes('descr="A"'))
})

test('sources: Uint8Array, file path, Readable, async generator, data URI', async () => {
    const folder = tempFolder()
    const png = colorPng(12, 12, 8)
    const file = path.join(folder, 'a.png')
    fs.writeFileSync(file, png)
    async function* generated() {
        yield png.subarray(0, 7)
        yield png.subarray(7)
    }
    const { result, parts: files } = await build({ tempDir: folder }, async writer => {
        await writer.writeRows([cellImageRow(new Uint8Array(png)), cellImageRow(file), cellImageRow(Readable.from([png])), cellImageRow(generated()), cellImageRow('data:image/png;base64,' + png.toString('base64'))])
    })
    assert.equal(result.images, 5)
    assert.equal(Object.keys(files).filter(name => name.startsWith('xl/media/')).length, 1)
})

test('a failing stream is skipped, or throws with onImageError error', async () => {
    const failing = () => new Readable({ read() { this.destroy(new Error('boom')) } })
    const { result } = await build({}, async writer => {
        await writer.writeRows([cellImageRow(failing() as unknown as Buffer)])
    })
    assert.equal(result.skippedImages, 1)
    const writer = createXlsxWriter(new CollectingWritable(), { onImageError: 'error' })
    await assert.rejects(writer.writeRows([cellImageRow(failing() as unknown as Buffer)]), { code: 'IMAGE_SOURCE', message: /boom/ })
})

test('option values are checked', () => {
    const sink = () => new CollectingWritable()
    assert.throws(() => createXlsxWriter(sink(), { maxImageBytes: 0 }), /maxImageBytes/)
    assert.throws(() => createXlsxWriter(sink(), { maxImages: 1.5 }), /maxImages/)
    assert.throws(() => createXlsxWriter(sink(), { maxImageTotalBytes: 5e9 }), /maxImageTotalBytes/)
    assert.throws(() => createXlsxWriter(sink(), { onImageError: 'ignore' as 'skip' }), /onImageError/)
    assert.throws(() => createXlsxWriter(sink(), { tempDir: '' }), /tempDir/)
})

const dataUri = (bytes: Buffer, type = 'image/png') => `data:${type};base64,${bytes.toString('base64')}`

test('HTML img: a data URI becomes a picture, with width, height and alt', async () => {
    const png = colorPng(40, 20, 1)
    const { parts: files, result } = await build({}, async writer => {
        await writer.writeChunk(`<tr><td><img src="${dataUri(png)}" alt="inline"></td><td><img src="${dataUri(png)}" width="20px"></td><td><img src="${dataUri(png)}" height="5"></td><td><img src="${dataUri(png)}" width="7" height="9"></td></tr>`)
    })
    assert.equal(result.images, 4)
    const drawing = files['xl/drawings/drawing1.xml']
    assert.ok(drawing.includes('descr="inline"'))
    assert.ok(drawing.includes(`cx="${40 * 9525}" cy="${20 * 9525}"`))
    assert.ok(drawing.includes(`cx="${20 * 9525}" cy="${10 * 9525}"`))
    assert.ok(drawing.includes(`cx="${10 * 9525}" cy="${5 * 9525}"`))
    assert.ok(drawing.includes(`cx="${7 * 9525}" cy="${9 * 9525}"`))
    assert.equal(Object.keys(files).filter(name => name.startsWith('xl/media/')).length, 1)
})

test('HTML img: the MIME type of the data URI is ignored, the bytes decide', async () => {
    const { parts: files } = await build({}, async writer => {
        await writer.writeChunk(`<tr><td><img src="${dataUri(colorPng(4, 4, 1), 'image/jpeg')}"></td></tr>`)
    })
    assert.ok(files['xl/media/image1.png'])
})

test('HTML img: a src that is not a data URI is skipped without resolveImage, and the alt text stays', async () => {
    const { parts: files, result } = await build({}, async writer => {
        await writer.writeChunk('<tr><td><img src="https://example.invalid/a.png" alt="web"></td><td>text <img src="file:///etc/passwd"></td><td><img src="/etc/passwd" alt="local"></td></tr>')
    })
    assert.equal(result.images, 0)
    assert.equal(result.skippedImages, 3)
    const sheet = files['xl/worksheets/sheet1.xml']
    assert.ok(sheet.includes('>web<') && sheet.includes('>text<') && sheet.includes('>local<'))
})

test('HTML img: resolveImage gets the src of other images and never the data URI', async () => {
    const png = colorPng(6, 6, 1)
    const calls: string[] = []
    const { result } = await build({
        resolveImage: async src => {
            calls.push(src)
            if (src === 'a') return png
            if (src === 'b') return 'data:image/png;base64,' + png.toString('base64')
            if (src === 'c') throw new Error('nope')
            return undefined
        }
    }, async writer => {
        await writer.writeChunk(`<tr><td><img src="a"></td><td><img src="b"></td><td><img src="c"></td><td><img src="d"></td><td><img src="${dataUri(png)}"></td></tr>`)
    })
    assert.deepEqual(calls, ['a', 'b', 'c', 'd'])
    assert.equal(result.images, 3)
    assert.equal(result.skippedImages, 2)
})

test('HTML img: a resolveImage error stops the export with onImageError error', async () => {
    const writer = createXlsxWriter(new CollectingWritable(), { onImageError: 'error', resolveImage: () => { throw new Error('no access') } })
    await assert.rejects(writer.writeChunk('<tr><td><img src="x"></td></tr>'), { code: 'IMAGE_SOURCE', message: /no access/ })
    const strict = createXlsxWriter(new CollectingWritable(), { onImageError: 'error' })
    await assert.rejects(strict.writeChunk('<tr><td><img src="x"></td></tr>'), { code: 'IMAGE_SOURCE' })
})

test('HTML img: the encoded length is checked before the data URI is decoded', async () => {
    const original = Buffer.from
    let decodes = 0
    const patched = ((...args: unknown[]) => {
        if (args[1] === 'base64') decodes++
        return (original as (...values: unknown[]) => Buffer)(...args)
    }) as unknown as typeof Buffer.from
    const huge = 'data:image/png;base64,' + 'A'.repeat(4000)
    const { result } = await (async () => {
        Buffer.from = patched
        try {
            return await build({ maxImageBytes: 1000 }, async writer => {
                await writer.writeChunk(`<tr><td><img src="${huge}" alt="big"></td></tr>`)
            })
        } finally {
            Buffer.from = original
        }
    })()
    assert.equal(result.skippedImages, 1)
    assert.equal(decodes, 0)
})

test('HTML img: bad data URIs are skipped', async () => {
    const { result } = await build({}, async writer => {
        await writer.writeChunk('<tr><td><img src="data:image/png,abc"></td><td><img src="data:image/png;base64"></td><td><img src="data:image/png;base64,AAAA"></td></tr>')
    })
    assert.equal(result.skippedImages, 3)
})

test('HTML img: an image in a nested table or a second image in a cell does not count', async () => {
    const png = colorPng(5, 5, 1)
    const { result } = await build({}, async writer => {
        await writer.writeChunk(`<tr><td><img src="${dataUri(png)}"><img src="${dataUri(png)}"></td><td><table><tr><td><img src="${dataUri(png)}"></td></tr></table></td></tr>`)
    })
    assert.equal(result.images, 1)
})

test('HTML img: an image in a header cell works, and the header keeps its type rules', async () => {
    const { result } = await build({}, async writer => {
        await writer.writeHeader(`<tr><th><img src="${dataUri(colorPng(5, 5, 1))}" alt="icon"></th><th>Name</th></tr>`)
    })
    assert.equal(result.images, 1)
})

test('HTML img: invalid width and height attributes are ignored', async () => {
    const { parts: files } = await build({}, async writer => {
        await writer.writeChunk(`<tr><td><img src="${dataUri(colorPng(30, 30, 1))}" width="50%" height="abc"></td></tr>`)
    })
    assert.ok(files['xl/drawings/drawing1.xml'].includes(`cx="${30 * 9525}" cy="${30 * 9525}"`))
})

test('HTML never opens a file or the network by itself', async () => {
    const folder = tempFolder()
    const secret = path.join(folder, 'secret.png')
    fs.writeFileSync(secret, colorPng(3, 3, 1))
    const { result } = await build({}, async writer => {
        await writer.writeChunk(`<tr><td><img src="${secret}"></td><td><img src="file://${secret.replace(/\\/g, '/')}"></td></tr>`)
    })
    assert.equal(result.images, 0)
    assert.equal(result.skippedImages, 2)
})

test('the old convert functions keep HTML images out of the file', async () => {
    const { convertToBuffer } = await import('../index')
    const bytes = await convertToBuffer(`<table><tr><td>a<img src="${dataUri(colorPng(3, 3, 1))}"></td></tr></table>`)
    const files = Object.keys(unzipSync(bytes))
    assert.ok(!files.some(name => name.includes('media') || name.includes('drawing')))
})

function pictureExtents(bytes: Buffer): { cx: number, cy: number }[] {
    const drawing = strFromU8(unzipSync(bytes)['xl/drawings/drawing1.xml'])
    const result: { cx: number, cy: number }[] = []
    const pattern = /<a:ext cx="(\d+)" cy="(\d+)"\/>/g
    for (let match = pattern.exec(drawing); match !== null; match = pattern.exec(drawing)) result.push({ cx: Number(match[1]), cy: Number(match[2]) })
    return result
}

const MAX_EXTENT = 27273042316900

test('a picture extent stays inside the DrawingML maximum when one side comes from the aspect ratio', async () => {
    const tall = buildPng(1, 65535)
    const { bytes } = await build({}, async writer => {
        await writer.addSheet('Logo')
        await writer.addImage(tall, { cell: 'A1', width: 65535 })
        await writer.writeRows([cellImageRow(tall, { width: 65535 })])
    })
    const extents = pictureExtents(bytes)
    assert.ok(extents.length >= 2)
    for (const extent of extents) {
        assert.ok(extent.cx <= MAX_EXTENT && extent.cy <= MAX_EXTENT, `extent ${extent.cx} x ${extent.cy}`)
    }
    assert.equal(extents[0].cy, 65535 * 9525)
})

test('requestedSize clamps each side to 65,535 pixels without a ratio correction', () => {
    assert.deepEqual(requestedSize(1, 65535, 65535, undefined), { width: 65535, height: 65535 })
    assert.deepEqual(requestedSize(65535, 1, undefined, 65535), { width: 65535, height: 65535 })
    assert.deepEqual(requestedSize(10, 20, 65535, 65535), { width: 65535, height: 65535 })
    assert.deepEqual(requestedSize(10, 20, 30, undefined), { width: 30, height: 60 })
})

test('two writers with one shared Buffer, running at the same time, each place the right picture', async () => {
    const shared = colorPng(7, 5, 1)
    const other = colorPng(9, 9, 2)
    const run = async (first: boolean): Promise<Buffer> => {
        const sink = new CollectingWritable()
        const writer = createXlsxWriter(sink, { tempDir: tempFolder() })
        await writer.addSheet('S')
        if (first) await writer.addImage(shared, { cell: 'A1' })
        else await writer.addImage(other, { cell: 'A1' })
        await writer.addImage(shared, { cell: 'C1' })
        if (first) await writer.addImage(other, { cell: 'E1' })
        await writer.end()
        return sink.bytes
    }
    const [firstBytes, secondBytes] = await Promise.all([run(true), run(false)])
    for (const bytes of [firstBytes, secondBytes]) {
        const entries = unzipSync(bytes)
        const drawing = strFromU8(entries['xl/drawings/drawing1.xml'])
        const relationships = strFromU8(entries['xl/drawings/_rels/drawing1.xml.rels'])
        const embeds = [...drawing.matchAll(/r:embed="(rId\d+)"/g)].map(match => match[1])
        const sharedAnchor = drawing.indexOf('<xdr:col>2</xdr:col>')
        assert.ok(sharedAnchor > 0)
        const sharedEmbed = /r:embed="(rId\d+)"/.exec(drawing.slice(sharedAnchor))?.[1]
        const target = new RegExp(`Id="${sharedEmbed}"[^>]*Target="\\.\\./media/([^"]+)"|Target="\\.\\./media/([^"]+)"[^>]*Id="${sharedEmbed}"`).exec(relationships)
        const name = target?.[1] ?? target?.[2]
        assert.ok(name && embeds.length >= 2)
        assert.deepEqual(Buffer.from(entries[`xl/media/${name}`]), shared)
    }
})
