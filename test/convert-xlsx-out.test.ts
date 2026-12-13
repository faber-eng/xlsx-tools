import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import { Writable } from 'stream'
import { ConvertError, CellValue, XlsxReadError, createXlsxWriter, xlsxToCsv, xlsxToJson } from '../index'
import { CsvFieldWriter } from '../src/value-text'
import { CollectingWritable, temporaryPath, xlsxFromRows } from './support/convert-helpers'

async function toCsv(rows: CellValue[][], options: Parameters<typeof xlsxToCsv>[2] = {}): Promise<string> {
    const sink = new CollectingWritable()
    await xlsxToCsv(await xlsxFromRows(rows, { dateTimeZone: options.dateTimeZone }), sink, options)
    return sink.text
}

async function toJson(rows: CellValue[][], options: Parameters<typeof xlsxToJson>[2] = {}): Promise<string> {
    const sink = new CollectingWritable()
    await xlsxToJson(await xlsxFromRows(rows), sink, options)
    return sink.text
}

test('xlsxToCsv: RFC 4180 quoting', async () => {
    const csv = await toCsv([['plain', 'a,b', 'say "hi"', 'two\nlines', 'cr\rhere', ' lead', 'trail ', 'in side', '']])
    assert.equal(csv, 'plain,"a,b","say ""hi""","two\nlines","cr\rhere"," lead","trail ",in side\r\n')
})

test('xlsxToCsv: a row with one empty text is not an empty line', () => {
    const fields = new CsvFieldWriter({ delimiter: ',', eol: '\r\n', escapeFormulas: false, timeZone: 'local' })
    assert.equal(fields.row(['']), '""\r\n')
    assert.equal(fields.row([]), '\r\n')
    assert.equal(fields.row(['', '']), ',\r\n')
})

test('xlsxToCsv: values', async () => {
    const csv = await toCsv([[1, 1.5, -0.25, 1e21, 1e-7, 123456789012345680000, true, false, null, 'text']])
    assert.equal(csv, '1,1.5,-0.25,1e+21,1e-7,123456789012345680000,TRUE,FALSE,,text\r\n')
})

test('xlsxToCsv: dates in local time and in UTC, with and without time and milliseconds', async () => {
    const rows: CellValue[][] = [[new Date(2024, 0, 5), new Date(2024, 0, 5, 10, 30), new Date(2024, 0, 5, 10, 30, 7), new Date(2024, 0, 5, 0, 0, 0, 250)]]
    assert.equal(await toCsv(rows), '2024-01-05,2024-01-05 10:30:00,2024-01-05 10:30:07,2024-01-05 00:00:00.250\r\n')
    const utc: CellValue[][] = [[new Date(Date.UTC(2024, 0, 5, 23, 59, 59)), new Date(Date.UTC(1999, 11, 31))]]
    assert.equal(await toCsv(utc, { dateTimeZone: 'utc' }), '2024-01-05 23:59:59,1999-12-31\r\n')
})

test('xlsxToCsv: dates false writes the serial number', async () => {
    const csv = await toCsv([[new Date(2024, 0, 5)]], { dates: false })
    assert.equal(csv, '45296\r\n')
})

test('xlsxToCsv: delimiter, eol and bom', async () => {
    const rows: CellValue[][] = [['a;b', 'c', 'd\te']]
    assert.equal(await toCsv(rows, { delimiter: ';', eol: '\n' }), '"a;b";c;d\te\n')
    assert.equal(await toCsv(rows, { delimiter: '\t' }), 'a;b\tc\t"d\te"\r\n')
    assert.equal(await toCsv(rows, { delimiter: '|' }), 'a;b|c|d\te\r\n')
    assert.equal(await toCsv(rows, { delimiter: '^' }), 'a;b^c^d\te\r\n')
    const bytes = new CollectingWritable()
    await xlsxToCsv(await xlsxFromRows([['é']]), bytes, { bom: true })
    assert.deepEqual([...bytes.bytes.subarray(0, 5)], [0xef, 0xbb, 0xbf, 0xc3, 0xa9])
})

test('xlsxToCsv: escapeFormulas is off by default and prefixes text only when on', async () => {
    const rows: CellValue[][] = [['=1+1', '+x', '-x', '@x', '\tx', '\rx', 'safe', -5]]
    assert.equal(await toCsv(rows), '=1+1,+x,-x,@x,\tx,"\rx",safe,-5\r\n')
    assert.equal(await toCsv(rows, { escapeFormulas: true }), "'=1+1,'+x,'-x,'@x,'\tx,\"'\rx\",safe,-5\r\n")
})

test('xlsxToCsv: rows keep their own width, and blankRows writes empty lines', async () => {
    const file = temporaryPath('gaps.xlsx')
    const writer = createXlsxWriter(file)
    await writer.writeRows([{ cells: [{ value: 'a' }, { value: 'b' }, { value: 'c' }] }, { cells: [{ value: 1 }] }, { cells: [{ value: 2 }, { value: null }, { value: 3 }] }])
    await writer.end()
    const sink = new CollectingWritable()
    await xlsxToCsv(file, sink)
    assert.equal(sink.text, 'a,b,c\r\n1\r\n2,,3\r\n')
})

test('xlsxToCsv: the sheet option and the result', async () => {
    const file = temporaryPath('two.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'First' })
    await writer.writeRows([{ cells: [{ value: 'one' }] }])
    await writer.addSheet('Second')
    await writer.writeRows([{ cells: [{ value: 'two' }] }, { cells: [{ value: 'three' }] }])
    await writer.end()
    const sink = new CollectingWritable()
    assert.deepEqual(await xlsxToCsv(file, sink, { sheet: 'Second' }), { rows: 2, sheet: 'Second' })
    assert.equal(sink.text, 'two\r\nthree\r\n')
    const byIndex = new CollectingWritable()
    assert.deepEqual(await xlsxToCsv(file, byIndex, { sheet: 0 }), { rows: 1, sheet: 'First' })
    assert.deepEqual(await xlsxToCsv(file, new CollectingWritable()), { rows: 1, sheet: 'First' })
    await assert.rejects(xlsxToCsv(file, new CollectingWritable(), { sheet: 'None' }), (error: XlsxReadError) => error.code === 'UNKNOWN_SHEET')
})

test('xlsxToCsv: bad options', async () => {
    const source = await xlsxFromRows([['a']])
    for (const delimiter of ['', ';;', '"', '\n', '\r']) {
        await assert.rejects(xlsxToCsv(source, new CollectingWritable(), { delimiter }), (error: ConvertError) => error.code === 'BAD_OPTION', JSON.stringify(delimiter))
    }
    await assert.rejects(xlsxToCsv(source, new CollectingWritable(), { eol: '\r' as '\n' }), (error: ConvertError) => error.code === 'BAD_OPTION')
    await assert.rejects(xlsxToCsv(source, 5 as unknown as string), TypeError)
})

test('xlsxToCsv: a bad input does not create or change the output file', async () => {
    const output = temporaryPath('out.csv')
    fs.writeFileSync(output, 'keep')
    await assert.rejects(xlsxToCsv(Buffer.from('not a zip file at all, only some text'), output), XlsxReadError)
    assert.equal(fs.readFileSync(output, 'utf8'), 'keep')
    const fresh = temporaryPath('fresh.csv')
    await assert.rejects(xlsxToCsv(Buffer.from('not a zip file at all, only some text'), fresh), XlsxReadError)
    assert.equal(fs.existsSync(fresh), false)
})

test('xlsxToCsv: an empty sheet writes an empty file', async () => {
    const output = temporaryPath('empty.csv')
    await xlsxToCsv(await xlsxFromRows([]), output)
    assert.equal(fs.readFileSync(output, 'utf8'), '')
})

test('xlsxToJson: an array of objects with the header keys in order', async () => {
    const json = await toJson([['id', 'name', 'when', 'ok'], [1, 'Ann "A"', new Date(2024, 0, 5), true], [2, 'Bo', new Date(2024, 0, 5, 9, 30), null]])
    assert.equal(json, '[\n{"id":1,"name":"Ann \\"A\\"","when":"2024-01-05","ok":true},\n{"id":2,"name":"Bo","when":"2024-01-05 09:30:00","ok":null}\n]\n')
    JSON.parse(json)
})

test('xlsxToJson: numeric-like keys keep the header order', async () => {
    const json = await toJson([['b', '2', 'a', '1'], ['x', 'y', 'z', 'w']], { format: 'ndjson' })
    assert.equal(json, '{"b":"x","2":"y","a":"z","1":"w"}\n')
})

test('xlsxToJson: ndjson, arrays, empty cells and short rows', async () => {
    const rows: CellValue[][] = [['a', 'b', 'c'], [1, null, 3], [4]]
    assert.equal(await toJson(rows, { format: 'ndjson' }), '{"a":1,"b":null,"c":3}\n{"a":4,"b":null,"c":null}\n')
    assert.equal(await toJson(rows, { rows: 'arrays' }), '[\n["a","b","c"],\n[1,null,3],\n[4]\n]\n')
    assert.equal(await toJson(rows, { rows: 'arrays', format: 'ndjson' }), '["a","b","c"]\n[1,null,3]\n[4]\n')
})

test('xlsxToJson: no data rows', async () => {
    assert.equal(await toJson([['a', 'b']]), '[]\n')
    assert.equal(await toJson([['a', 'b']], { format: 'ndjson' }), '')
    assert.equal(await toJson([]), '[]\n')
})

test('xlsxToJson: duplicate and empty header names get unique keys, as readObjects does', async () => {
    const json = await toJson([['a', 'a', null, 'b'], [1, 2, 3, 4]], { format: 'ndjson' })
    assert.equal(json, '{"a":1,"a_2":2,"C":3,"b":4}\n')
})

test('xlsxToJson: headerRow, the result, and special strings', async () => {
    const sink = new CollectingWritable()
    const result = await xlsxToJson(await xlsxFromRows([['title'], ['k', 'v'], ['  "\\ ', 'é☃😀']]), sink, { headerRow: 2, format: 'ndjson' })
    assert.deepEqual(result, { rows: 1, sheet: 'Sheet1' })
    assert.deepEqual(JSON.parse(sink.text), { k: '  "\\ ', v: 'é☃😀' })
})

test('xlsxToJson: bad options', async () => {
    const source = await xlsxFromRows([['a']])
    await assert.rejects(xlsxToJson(source, new CollectingWritable(), { format: 'xml' as 'json' }), (error: ConvertError) => error.code === 'BAD_OPTION')
    await assert.rejects(xlsxToJson(source, new CollectingWritable(), { rows: 'x' as 'arrays' }), (error: ConvertError) => error.code === 'BAD_OPTION')
    await assert.rejects(xlsxToJson(source, new CollectingWritable(), { headerRow: 0 }), TypeError)
})

class SlowWritable extends Writable {
    maxBuffered = 0
    writes = 0
    bytes = 0

    constructor(private readonly delayMs: number) {
        super({ highWaterMark: 16384 })
    }

    _write(chunk: Buffer, _encoding: BufferEncoding, callback: (error?: Error | null) => void): void {
        this.writes++
        this.bytes += chunk.length
        this.maxBuffered = Math.max(this.maxBuffered, this.writableLength)
        setTimeout(callback, this.delayMs)
    }
}

test('xlsxToCsv: a slow destination slows the conversion and nothing queues', async () => {
    const rows: CellValue[][] = []
    for (let index = 0; index < 20000; index++) rows.push([index, `Customer ${index}`, `customer${index}@example.com`])
    const source = await xlsxFromRows(rows)
    const sink = new SlowWritable(2)
    const started = Date.now()
    await xlsxToCsv(source, sink)
    const elapsed = Date.now() - started
    assert.ok(sink.writes > 10)
    assert.ok(elapsed >= sink.writes * 2 * 0.8, `${elapsed} ms for ${sink.writes} writes of 2 ms`)
    assert.ok(sink.maxBuffered <= 16384 + 65536 + 4096, `${sink.maxBuffered} bytes were buffered in the destination`)
})

test('xlsxToJson: a destination that fails stops the conversion with its error', async () => {
    const sink = new Writable({
        highWaterMark: 1,
        write(_chunk, _encoding, callback) { callback(new Error('the disk is full')) }
    })
    const rows: CellValue[][] = []
    for (let index = 0; index < 50000; index++) rows.push([index, 'x'.repeat(50)])
    await assert.rejects(xlsxToJson(await xlsxFromRows(rows), sink), /the disk is full/)
})

test('xlsxToCsv: a number, a boolean or a date that contains the delimiter gets quotes', () => {
    const dots = new CsvFieldWriter({ delimiter: '.', eol: '\n', escapeFormulas: false, timeZone: 'utc' })
    assert.equal(dots.row([1.5, 'a.b', 2]), '"1.5"."a.b".2\n')
    const dashes = new CsvFieldWriter({ delimiter: '-', eol: '\n', escapeFormulas: false, timeZone: 'utc' })
    assert.equal(dashes.row([new Date(Date.UTC(2026, 11, 14)), -1]), '"2026-12-14"-"-1"\n')
    const letters = new CsvFieldWriter({ delimiter: 'E', eol: '\n', escapeFormulas: false, timeZone: 'utc' })
    assert.equal(letters.row([true, 1e21]), '"TRUE"E1e+21\n')
})
