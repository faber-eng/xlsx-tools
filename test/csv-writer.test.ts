import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import { Writable } from 'stream'
import { ConvertError, CsvValue, createCsvWriter, csvToXlsx, xlsxToCsv } from '../index'
import { CollectingWritable, rowValues, temporaryPath, xlsxFromRows } from './support/convert-helpers'

async function written(rows: CsvValue[][], options: Parameters<typeof createCsvWriter>[1] = {}): Promise<string> {
    const sink = new CollectingWritable()
    const writer = createCsvWriter(sink, options)
    for (let index = 0; index < rows.length; index++) await writer.addRow(rows[index])
    await writer.end()
    return sink.text
}

const plain = { bom: false }

test('defaults: byte order mark, CRLF and comma', async () => {
    const sink = new CollectingWritable()
    const writer = createCsvWriter(sink)
    await writer.addRow(['a', 'b'])
    await writer.addRow([1, 2])
    const result = await writer.end()
    assert.deepEqual([...sink.bytes.subarray(0, 3)], [0xef, 0xbb, 0xbf])
    assert.equal(sink.text, '\uFEFFa,b\r\n1,2\r\n')
    assert.deepEqual(result, { rows: 2, bytes: sink.bytes.length })
})

test('an empty file has only the byte order mark, or no bytes without it', async () => {
    const first = new CollectingWritable()
    assert.deepEqual(await createCsvWriter(first).end(), { rows: 0, bytes: 3 })
    const second = new CollectingWritable()
    assert.deepEqual(await createCsvWriter(second, plain).end(), { rows: 0, bytes: 0 })
    assert.equal(second.text, '')
})

test('options: bom, delimiter and lineEnding', async () => {
    assert.equal(await written([['a', 'b'], [1, 2]], { bom: false, delimiter: ';', lineEnding: '\n' }), 'a;b\n1;2\n')
    assert.equal(await written([['a;b', 'c,d']], { bom: false, delimiter: ';' }), '"a;b";c,d\r\n')
    assert.equal(await written([['a', 'b']], { bom: false, delimiter: '\t' }), 'a\tb\r\n')
    assert.equal(await written([['a|b', 'c']], { bom: false, delimiter: '|' }), '"a|b"|c\r\n')
})

test('addRows writes a batch in order and the rowCount grows', async () => {
    const sink = new CollectingWritable()
    const writer = createCsvWriter(sink, plain)
    await writer.addRows([['a'], ['b'], ['c']])
    assert.equal(writer.rowCount, 3)
    await writer.end()
    assert.equal(sink.text, 'a\r\nb\r\nc\r\n')
})

test('quoting follows RFC 4180', async () => {
    const text = await written([
        ['plain', 'with,comma', 'with "quote"', 'line\nbreak', 'carriage\rreturn', ' lead', 'trail ', '', 'a b'],
        [''],
        []
    ], plain)
    assert.equal(text, 'plain,"with,comma","with ""quote""","line\nbreak","carriage\rreturn"," lead","trail ",,a b\r\n""\r\n\r\n')
})

test('escapeFormulas is on by default and changes text only', async () => {
    const text = await written([['=1+1', '+1', '-1', '@sum', '\tx', '\rx', 'ok', 'a=b', '', -5, 5n, -5n, true, null]], plain)
    assert.equal(text, "'=1+1,'+1,'-1,'@sum,'\tx,\"'\rx\",ok,a=b,,-5,5,-5,TRUE,\r\n")
})

test('escapeFormulas: false keeps the text as it is', async () => {
    assert.equal(await written([['=1+1', '-1']], { bom: false, escapeFormulas: false }), '=1+1,-1\r\n')
})

test('every value kind has the text that xlsxToCsv writes', async () => {
    const rows: CsvValue[][] = [
        ['text', 'a "quoted", text', 'line\nbreak', ' padded '],
        [0, -0.5, 12, 99999999999, 1.5e-7, 1e21, 123456789.123456],
        [true, false],
        [new Date(Date.UTC(2024, 0, 5)), new Date(Date.UTC(2024, 0, 5, 13, 4, 5)), new Date(Date.UTC(2024, 0, 5, 13, 4, 5, 120))],
        ['', null, undefined, 'end']
    ]
    const expected = new CollectingWritable()
    const source = await xlsxFromRows(rows.map(row => row.map(value => (value === undefined ? null : value))) as never, { dateTimeZone: 'utc' })
    await xlsxToCsv(source, expected, { dateTimeZone: 'utc' })
    const options = { bom: false, escapeFormulas: false, dateTimeZone: 'utc' } as const
    assert.equal(await written(rows, options), expected.text)
})

test('bigint, NaN, Infinity and an invalid date', async () => {
    const text = await written([[123456789012345678901n, NaN, Infinity, -Infinity, new Date(NaN)]], plain)
    assert.equal(text, '123456789012345678901,NaN,Infinity,-Infinity,\r\n')
})

test('Date uses the local time zone by default and UTC on request', async () => {
    const date = new Date(2024, 5, 7, 8, 9, 10)
    assert.equal(await written([[date]], plain), '2024-06-07 08:09:10\r\n')
    const utc = new Date(Date.UTC(2024, 5, 7, 8, 9, 10))
    assert.equal(await written([[utc]], { bom: false, dateTimeZone: 'utc' }), '2024-06-07 08:09:10\r\n')
})

test('a bad option throws ConvertError BAD_OPTION', () => {
    const sink = new CollectingWritable()
    const bad: Parameters<typeof createCsvWriter>[1][] = [
        { delimiter: '"' }, { delimiter: '\r' }, { delimiter: '\n' }, { delimiter: '' }, { delimiter: ';;' },
        { delimiter: 1 as never }, { lineEnding: '\r' as never }, { lineEnding: 'crlf' as never },
        { bom: 'yes' as never }, { escapeFormulas: 1 as never }, { dateTimeZone: 'Berlin' as never }
    ]
    for (let index = 0; index < bad.length; index++) {
        assert.throws(() => createCsvWriter(sink, bad[index]), (error: ConvertError) => error instanceof ConvertError && error.code === 'BAD_OPTION', JSON.stringify(bad[index]))
    }
    assert.throws(() => createCsvWriter(42 as never), TypeError)
})

test('a value of another type fails the writer with BAD_VALUE and the row number', async () => {
    const sink = new CollectingWritable()
    const writer = createCsvWriter(sink, plain)
    await writer.addRow(['a'])
    await assert.rejects(writer.addRow([{} as never]), (error: ConvertError) => error.code === 'BAD_VALUE' && error.record === 2 && /Row 2/.test(error.message))
    await assert.rejects(writer.addRow(['b']), /closed/)
})

test('calls after end reject', async () => {
    const writer = createCsvWriter(new CollectingWritable(), plain)
    await writer.addRow(['a'])
    await writer.end()
    await assert.rejects(writer.addRow(['b']), /The writer is closed/)
    await assert.rejects(writer.addRows([['b']]), /The writer is closed/)
    await assert.rejects(writer.end(), /The writer is closed/)
})

test('calls after abort reject, and abort destroys the stream with the error', async () => {
    const sink = new CollectingWritable()
    const writer = createCsvWriter(sink, plain)
    await writer.addRow(['a'])
    const reason = new Error('stop')
    sink.on('error', () => {})
    await writer.abort(reason)
    assert.equal(sink.destroyed, true)
    assert.equal(sink.errored, reason)
    await assert.rejects(writer.addRow(['b']), /The writer is closed/)
    await assert.rejects(writer.end(), /The writer is closed/)
})

test('abort removes the partial file, and so does a failed row', async () => {
    const aborted = temporaryPath('aborted.csv')
    const first = createCsvWriter(aborted, plain)
    for (let index = 0; index < 5000; index++) await first.addRow([index, 'x'.repeat(40)])
    await first.abort()
    assert.equal(fs.existsSync(aborted), false)

    const failed = temporaryPath('failed.csv')
    const second = createCsvWriter(failed, plain)
    await second.addRow(['a'])
    await assert.rejects(second.addRow([Symbol('x') as never]), (error: ConvertError) => error.code === 'BAD_VALUE')
    assert.equal(fs.existsSync(failed), false)
})

test('a file path gets the full file at end', async () => {
    const file = temporaryPath('out.csv')
    const writer = createCsvWriter(file)
    await writer.addRows([['id', 'name'], [1, 'Ann']])
    const result = await writer.end()
    const bytes = fs.readFileSync(file)
    assert.equal(bytes.toString('utf8'), '\uFEFFid,name\r\n1,Ann\r\n')
    assert.equal(result.bytes, bytes.length)
})

test('a Writable with a small buffer gets backpressure, and the queue stays small', async () => {
    let maxQueued = 0
    let writes = 0
    const slow = new Writable({
        highWaterMark: 1024,
        write(chunk, _encoding, callback) {
            writes++
            maxQueued = Math.max(maxQueued, slow.writableLength)
            setTimeout(callback, 1)
        }
    })
    const writer = createCsvWriter(slow, plain)
    const line = 'x'.repeat(100)
    for (let index = 0; index < 3000; index++) {
        await writer.addRow([index, line])
        assert.ok(slow.writableLength <= 1024 + 65536 + 4096, `${slow.writableLength} bytes queued`)
    }
    const result = await writer.end()
    assert.equal(result.rows, 3000)
    assert.ok(writes > 1)
    assert.ok(maxQueued <= 1024 + 65536 + 4096, `${maxQueued} bytes queued`)
})

test('an error of the output rejects the pending call', async () => {
    const broken = new Writable({ highWaterMark: 16, write(_chunk, _encoding, callback) { callback(new Error('disk full')) } })
    const writer = createCsvWriter(broken, plain)
    let failure: unknown
    try {
        for (let index = 0; index < 10000; index++) await writer.addRow([index, 'x'.repeat(100)])
        await writer.end()
    } catch (error) {
        failure = error
    }
    assert.match(String((failure as Error).message), /disk full/)
})

test('a row with 16,384 fields is allowed and one with 16,385 fields is not', async () => {
    const sink = new CollectingWritable()
    const writer = createCsvWriter(sink, plain)
    const full: CsvValue[] = []
    for (let index = 0; index < 16384; index++) full.push(index)
    await writer.addRow(full)
    const tooWide = full.concat([0])
    await assert.rejects(writer.addRow(tooWide), (error: ConvertError) => error.code === 'TOO_MANY_FIELDS' && error.record === 2 && /16384/.test(error.message))
    await assert.rejects(writer.addRow(['a']), /closed/)
    assert.equal(sink.destroyed, true)
})

test('a field with many characters is written without a limit', async () => {
    const long = 'a'.repeat(100000)
    assert.equal(await written([[long]], plain), long + '\r\n')
})

test('round trip: the writer, csvToXlsx and the reader give the same values', async () => {
    const rows: CsvValue[][] = [
        ['id', 'name', 'amount', 'paid', 'day', 'note'],
        [1, 'Ann, "A."', 12.5, true, new Date(Date.UTC(2024, 0, 5)), 'line\nbreak'],
        [2, 'Bob', -3, false, new Date(Date.UTC(2024, 11, 31)), ''],
        [3, ' padded ', 0, true, new Date(Date.UTC(2020, 1, 29)), null]
    ]
    const csv = new CollectingWritable()
    const writer = createCsvWriter(csv, { dateTimeZone: 'utc' })
    await writer.addRows(rows)
    await writer.end()
    const xlsx = new CollectingWritable()
    await csvToXlsx(csv.bytes, xlsx, { header: false })
    const read = await rowValues(xlsx.bytes, { dateTimeZone: 'utc' })
    assert.equal(read.length, 4)
    assert.deepEqual(read[0], rows[0])
    assert.deepEqual(read[1], [1, 'Ann, "A."', 12.5, true, new Date(Date.UTC(2024, 0, 5)), 'line\nbreak'])
    assert.deepEqual(read[2].slice(0, 5), [2, 'Bob', -3, false, new Date(Date.UTC(2024, 11, 31))])
    assert.deepEqual(read[3].slice(0, 5), [3, ' padded ', 0, true, new Date(Date.UTC(2020, 1, 29))])
})

test('abort after end keeps the complete file', async () => {
    const file = temporaryPath('done.csv')
    const writer = createCsvWriter(file, plain)
    await writer.addRow(['a', 1])
    await writer.end()
    await writer.abort(new Error('late'))
    await writer.abort()
    assert.equal(fs.readFileSync(file, 'utf8'), 'a,1\r\n')
    fs.rmSync(file)
})
