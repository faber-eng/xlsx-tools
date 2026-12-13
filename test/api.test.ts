import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { randomBytes } from 'crypto'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { PassThrough, Writable } from 'stream'
import XlsxTools, {
    TableToXlsx,
    SheetRowLimitError, convert, convertStream, convertToBuffer, convertToFile, createStreamProcessor, createXlsxWriter
} from '../index'
import { tableFixtures } from './fixtures/tables'
import { assertMatchesGolden } from './support/golden'
import { readXlsx } from './support/read-xlsx'

function temporaryPath(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-api-')), name)
}

function collect(stream: PassThrough): Promise<Buffer> {
    const chunks: Buffer[] = []
    stream.on('data', chunk => chunks.push(chunk))
    return new Promise((resolve, reject) => {
        stream.on('end', () => resolve(Buffer.concat(chunks)))
        stream.on('error', reject)
    })
}

function trList(html: string): string[] {
    return html.match(/<tr[\s\S]*?<\/tr>/g) ?? []
}

for (const fixture of tableFixtures) {
    test(`convertToBuffer matches the golden file: ${fixture.name}`, async () => {
        assertMatchesGolden(readXlsx(await convertToBuffer(fixture.html)), fixture.name)
    })

    test(`createStreamProcessor matches the golden file: ${fixture.name}`, async () => {
        const target = temporaryPath(`${fixture.name}.xlsx`)
        const rows = trList(fixture.html)
        const processor = createStreamProcessor(target)
        processor.writeHeader(rows[0])
        rows.slice(1).forEach(row => processor.writeRow(row))
        assert.equal(await processor.finalize(), target)
        assertMatchesGolden(readXlsx(fs.readFileSync(target)), fixture.name)
    })
}

test('all import styles give the same API', async () => {
    const html = '<table><tr><th>Name</th></tr><tr><td>John</td></tr></table>'
    for (const run of [() => XlsxTools.convert(html), () => convert(html), () => convertStream(html)]) {
        const result = await run()
        assert.ok(Buffer.isBuffer(result))
        assert.equal(readXlsx(result as Buffer).rows[1].cells[0].value, 'John')
    }
    const target = temporaryPath('named.xlsx')
    assert.equal(await convertToFile(html, target), target)
    assert.ok(fs.existsSync(target))
})

test('convert fails when the HTML has no table', async () => {
    await assert.rejects(convert('<p>no table</p>'), /Failed to convert HTML to Excel: Error: No table found in HTML/)
})

test('convertStream reports progress', async () => {
    const rows = Array.from({ length: 25 }, (_, index) => `<tr><td>${index}</td></tr>`).join('')
    const chunks: number[] = []
    let completedRows = 0
    await convertStream(`<table><tr><th>N</th></tr>${rows}</table>`, undefined, {
        chunkSize: 10,
        onChunk: (_, processed) => chunks.push(processed),
        onComplete: total => { completedRows = total }
    })
    assert.deepEqual(chunks, [10, 20])
    assert.equal(completedRows, 26)
})

test('the stream processor fixes the style of a merged header in a large table', async () => {
    const processor = createStreamProcessor()
    processor.writeHeader('<thead><tr><th style="background-color:#007bff" colspan="3">Users</th></tr></thead>')
    let chunk = ''
    for (let index = 0; index < 10001; index++) chunk += `<tr><td>${index}</td><td>b</td><td>c</td></tr>`
    processor.writeChunk(chunk)
    assert.equal(processor.getProcessedRows(), 10001)
    const sheet = readXlsx(await processor.finalize() as Buffer)
    assert.deepEqual(sheet.rows[0].cells.map(cell => cell.style?.fill), ['007BFF', '007BFF', '007BFF'])
    assert.deepEqual(sheet.merges, ['A1:C1'])
    assert.equal(sheet.rows.length, 10002)
})

test('the stream processor keeps the old error messages', async () => {
    const processor = createStreamProcessor()
    assert.throws(() => processor.writeRow('<tr><td>1</td></tr>'), /Header must be processed before writing rows/)
    await assert.rejects(processor.finalize(), /No header data processed/)
    processor.writeHeader('<tr><th>A</th></tr>')
    assert.throws(() => processor.writeHeader('<tr><th>A</th></tr>'), /Header already processed/)
})

test('createXlsxWriter writes header and structured rows to a file', async () => {
    const target = temporaryPath('writer.xlsx')
    const writer = createXlsxWriter(target)
    await writer.writeHeader([{ cells: [{ value: 'ID', style: { fontWeight: 'bold' } }, { value: 'Amount' }] }])
    await writer.writeRows([{ cells: [{ value: 1 }, { value: 10.5 }] }, { cells: [{ value: 2 }, { value: null }] }])
    await writer.writeChunk('<tr><td>3</td><td style="color:#ff0000">30</td></tr>')
    assert.deepEqual(await writer.end(), { rows: 4, sheets: [{ name: 'Sheet1', rows: 4 }] })

    const sheet = readXlsx(fs.readFileSync(target))
    assert.deepEqual(sheet.rows.map(row => row.cells.map(cell => cell.value)), [['ID', 'Amount'], ['1', '10.5'], ['2', ''], ['3', '30']])
    assert.equal(sheet.rows[0].cells[0].style?.font.bold, true)
    assert.equal(sheet.rows[3].cells[1].style?.font.color, 'FF0000')
})

test('createXlsxWriter writes to a Writable', async () => {
    const output = new PassThrough()
    const received = collect(output)
    const writer = createXlsxWriter(output)
    await writer.writeHeader('<tr><th>A</th></tr>')
    await writer.writeRows([{ cells: [{ value: 'x' }] }])
    await writer.end()
    assert.equal(readXlsx(await received).rows[1].cells[0].value, 'x')
})

test('expectedRows past the limit fails before the writer makes a file', async () => {
    const target = temporaryPath('too-big.xlsx')
    assert.throws(() => createXlsxWriter(target, { expectedRows: 2000000 }), SheetRowLimitError)
    assert.equal(fs.existsSync(target), false)

    const writer = createXlsxWriter(target, { expectedRows: 9, maxRows: 10 })
    await assert.rejects(writer.writeHeader('<tr><th>A</th></tr><tr><th>B</th></tr>'), SheetRowLimitError)
    assert.equal(fs.existsSync(target), false)
})

test('the row limit stops the export and deletes the partial file', async () => {
    const target = temporaryPath('limit.xlsx')
    const writer = createXlsxWriter(target, { maxRows: 5, widthSampleRows: 1 })
    await writer.writeHeader('<tr><th>A</th></tr>')
    await assert.rejects(writer.writeRows(Array.from({ length: 10 }, (_, index) => ({ cells: [{ value: index }] }))), SheetRowLimitError)
    assert.equal(fs.existsSync(target), false)
    await assert.rejects(writer.writeRows([{ cells: [{ value: 'late' }] }]), /closed/)
})

test('abort deletes the partial file', async () => {
    const target = temporaryPath('aborted.xlsx')
    const writer = createXlsxWriter(target, { widthSampleRows: 1 })
    await writer.writeRows([{ cells: [{ value: randomBytes(100000).toString('hex') }] }])
    await writer.abort(new Error('database failed'))
    assert.equal(fs.existsSync(target), false)
})

test('a failed output stream rejects the write and destroys the stream', async () => {
    const output = new Writable({ highWaterMark: 16, write(_chunk, _encoding, callback) { callback(new Error('client disconnected')) } })
    output.on('error', () => {})
    const writer = createXlsxWriter(output, { widthSampleRows: 1 })
    await assert.rejects(writer.writeRows([{ cells: [{ value: randomBytes(16000).toString('hex') }, { value: randomBytes(16000).toString('hex') }, { value: randomBytes(16000).toString('hex') }] }]), /client disconnected/)
    assert.equal(output.destroyed, true)
})

test('the header must come before the data rows', async () => {
    const writer = createXlsxWriter(new PassThrough())
    await writer.writeRows([{ cells: [{ value: 1 }] }])
    await assert.rejects(writer.writeHeader('<tr><th>late</th></tr>'), /before the data rows/)
    await writer.abort()
})

test('createXlsxWriter rejects a sheet name that Excel cannot open, before it opens the file', () => {
    const target = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-name-')), 'bad.xlsx')
    assert.throws(() => createXlsxWriter(target, { sheetName: 'Q1/Q2' }), /Sheet name "Q1\/Q2" is not valid/)
    assert.throws(() => createXlsxWriter(target, { sheetName: 'x'.repeat(32) }), /is not valid/)
    assert.equal(fs.existsSync(target), false)
})

test('convert keeps the original error as the cause', async () => {
    await assert.rejects(convert('<p>no table</p>'), (error: Error) => {
        assert.match(String((error as Error & { cause?: unknown }).cause), /No table found/)
        return true
    })
})

test('the old class name TableToXlsx is the same class as XlsxTools', () => {
    assert.equal(TableToXlsx, XlsxTools)
})
