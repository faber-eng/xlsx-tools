import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import { Readable } from 'stream'
import { ConvertError, CellValue, SheetRowLimitError, jsonToXlsx, xlsxToCsv, xlsxToJson } from '../index'
import { JsonRecordScanner } from '../src/json-scanner'
import { CollectingWritable, chunked, oneByteAtATime, rowValues, temporaryPath, xlsxFromRows } from './support/convert-helpers'

function scanAll(bytes: Buffer, format: 'auto' | 'array' | 'ndjson' = 'auto', pieceSize = bytes.length || 1, maxRecordBytes = 1048576): { records: Record<string, unknown>[], keys: string[] | undefined } {
    const scanner = new JsonRecordScanner(format, maxRecordBytes)
    const records: Record<string, unknown>[] = []
    for (let offset = 0; offset < bytes.length; offset += pieceSize) {
        scanner.feed(bytes.subarray(offset, offset + pieceSize))
        for (let record = scanner.next(); record !== undefined; record = scanner.next()) records.push(record)
    }
    scanner.finish()
    return { records, keys: scanner.firstRecordKeys }
}

const scannerCases: [string, string, Record<string, unknown>[]][] = [
    ['array', '[{"a":1},{"b":2}]', [{ a: 1 }, { b: 2 }]],
    ['array with spaces and lines', ' \n[ \n {"a" : 1} ,\r\n\t{"b":[1,2,{"c":3}]}\n ] \n', [{ a: 1 }, { b: [1, 2, { c: 3 }] }]],
    ['empty array', '[ ]', []],
    ['NDJSON', '{"a":1}\n{"b":2}\n', [{ a: 1 }, { b: 2 }]],
    ['NDJSON without final line end and with CRLF', '{"a":1}\r\n\r\n{"b":2}', [{ a: 1 }, { b: 2 }]],
    ['escaped quotes, brackets and braces in strings', '[{"a":"q\\"}]{[","b":"\\\\"},{"c":"}"}]', [{ a: 'q"}]{[', b: '\\' }, { c: '}' }]],
    ['a string that ends with an escaped backslash', '[{"a":"x\\\\"},{"b":1}]', [{ a: 'x\\' }, { b: 1 }]],
    ['unicode text', '[{"a":"é☃😀","b":"\\u00e9"}]', [{ a: 'é☃😀', b: 'é' }]],
    ['empty input', '', []],
    ['BOM', '﻿[{"a":1}]', [{ a: 1 }]]
]

for (const [name, text, expected] of scannerCases) {
    test(`JSON scanner: ${name}`, () => {
        const bytes = Buffer.from(text)
        assert.deepEqual(scanAll(bytes).records, expected)
        assert.deepEqual(scanAll(bytes, 'auto', 1).records, expected, 'one byte at a time')
        assert.deepEqual(scanAll(bytes, 'auto', 3).records, expected, 'three bytes at a time')
    })
}

test('JSON scanner: the key order follows the text, also for integer-like keys', () => {
    const { records, keys } = scanAll(Buffer.from('[{"b":1,"2":2,"a":{"9":1},"1":3,"q\\"":4}]'))
    assert.deepEqual(Object.keys(records[0]), ['1', '2', 'b', 'a', 'q"'])
    assert.deepEqual(keys, ['b', '2', 'a', '1', 'q"'])
    assert.deepEqual(scanAll(Buffer.from('[{"b":1,"2":2}]'), 'auto', 1).keys, ['b', '2'])
})

function scanError(text: string, format: 'auto' | 'array' | 'ndjson' = 'auto', maxRecordBytes = 1048576): ConvertError {
    try {
        scanAll(Buffer.from(text), format, 1, maxRecordBytes)
    } catch (error) {
        assert.ok(error instanceof ConvertError, String(error))
        return error
    }
    throw new assert.AssertionError({ message: 'The scan did not fail' })
}

test('JSON scanner: bad JSON gives an error with the record number', () => {
    const bad = scanError('[{"a":1},{"b":}]')
    assert.equal(bad.code, 'BAD_JSON')
    assert.equal(bad.record, 2)
    assert.match(bad.message, /Record 2 is not valid JSON/)
    assert.equal(scanError('{"a":1}\n{"b":2}\n{oops}\n').record, 3)
    assert.match(scanError('[1,2]').message, /Record 1 does not start with \{/)
    assert.match(scanError('[{"a":1}').message, /does not end with \]/)
    assert.match(scanError('[{"a":1},{"b"').message, /ends inside record 2/)
    assert.match(scanError('[{"a":1}] x').message, /after the end of the array/)
    assert.match(scanError('[{"a":1},]').message, /does not start with \{/)
    assert.match(scanError('[{"a":1} {"b":1}]').message, /Expected , or \]/)
    assert.match(scanError('{"a":1}', 'array').message, /must start with \[/)
    assert.match(scanError('', 'array').message, /must start with \[/)
    assert.equal(scanError('ï»{}').code, 'BAD_JSON')
})

test('JSON scanner: the record size limit', () => {
    const record = '{"a":"' + 'x'.repeat(1000) + '"}'
    assert.equal(scanAll(Buffer.from(`[${record}]`), 'auto', 100, 2000).records.length, 1)
    const error = scanError(`[{"a":1},${record}]`, 'auto', 500)
    assert.equal(error.code, 'RECORD_TOO_LARGE')
    assert.equal(error.record, 2)
    assert.match(error.message, /maxRecordBytes/)
    assert.equal(scanError(`{"a":"${'x'.repeat(5000)}`, 'ndjson', 1000).code, 'RECORD_TOO_LARGE')
})

test('JSON scanner: the limit counts bytes, not characters', () => {
    const record = '{"a":"' + '☃'.repeat(100) + '"}'
    assert.equal(Buffer.byteLength(record), 6 + 300 + 2)
    assert.equal(scanError(record, 'ndjson', 250).code, 'RECORD_TOO_LARGE')
    assert.equal(scanAll(Buffer.from(record), 'ndjson', 7, 310).records.length, 1)
})

test('JSON scanner: nesting over 64 levels fails, 64 levels is fine', () => {
    const nested = (depth: number) => '{"a":' + '['.repeat(depth - 1) + ']'.repeat(depth - 1) + '}'
    assert.equal(scanAll(Buffer.from(nested(64))).records.length, 1)
    const error = scanError(nested(65))
    assert.equal(error.code, 'TOO_DEEP')
    assert.equal(error.record, 1)
    assert.equal(scanError('{"a":' + '['.repeat(100000), 'ndjson').code, 'TOO_DEEP')
})

async function convert(json: string | Buffer | Readable, options: Parameters<typeof jsonToXlsx>[2] = {}) {
    const sink = new CollectingWritable()
    const result = await jsonToXlsx(typeof json === 'string' ? Buffer.from(json) : json, sink, options)
    return { result, bytes: sink.bytes }
}

test('jsonToXlsx: an array of objects', async () => {
    const { result, bytes } = await convert('[{"id":1,"name":"Ann","ok":true,"n":null},{"id":2,"name":"Bo","ok":false}]')
    assert.equal(result.rows, 3)
    assert.deepEqual(await rowValues(bytes), [['id', 'name', 'ok', 'n'], [1, 'Ann', true], [2, 'Bo', false]])
})

test('jsonToXlsx: NDJSON and auto detection give the same rows', async () => {
    const expected = [['a', 'b'], [1, 'x'], [2, 'y']]
    const ndjson = '{"a":1,"b":"x"}\n{"a":2,"b":"y"}\n'
    assert.deepEqual(await rowValues((await convert(ndjson)).bytes), expected)
    assert.deepEqual(await rowValues((await convert(ndjson, { format: 'ndjson' })).bytes), expected)
    assert.deepEqual(await rowValues((await convert('[{"a":1,"b":"x"},{"a":2,"b":"y"}]', { format: 'array' })).bytes), expected)
})

test('jsonToXlsx: chunk boundaries one byte at a time', async () => {
    const json = '[{"t":"a\\"b[{","n":1.5,"u":"é☃😀"},\n{"t":"}]","n":-2,"u":""}]'
    const expected = await rowValues((await convert(json)).bytes)
    assert.deepEqual(await rowValues((await convert(oneByteAtATime(Buffer.from(json)))).bytes), expected)
    assert.deepEqual(expected[1], ['a"b[{', 1.5, 'é☃😀'])
})

test('jsonToXlsx: columns keep the order of the text, also for numeric-like keys', async () => {
    const { bytes } = await convert('[{"b":1,"2":"two","a":3,"1":"one"}]')
    assert.deepEqual(await rowValues(bytes), [['b', '2', 'a', '1'], [1, 'two', 3, 'one']])
})

test('jsonToXlsx: nested values become JSON text and = stays text', async () => {
    const { bytes } = await convert('[{"o":{"x":[1,2]},"l":[1,"a"],"f":"=1+1","s":"@A1"}]')
    const rows = await rowValues(bytes)
    assert.deepEqual(rows[1], ['{"x":[1,2]}', '[1,"a"]', '=1+1', '@A1'])
    const sheet = require('fflate').strFromU8(require('fflate').unzipSync(bytes)['xl/worksheets/sheet1.xml'])
    assert.ok(!sheet.includes('<f>'))
})

test('jsonToXlsx: strings stay text by default, and types true types them', async () => {
    const json = '[{"d":"2024-01-05","t":"2024-01-05 10:30:00","n":"12","z":"007","big":"123456789012","num":5}]'
    assert.deepEqual((await rowValues((await convert(json)).bytes))[1], ['2024-01-05', '2024-01-05 10:30:00', '12', '007', '123456789012', 5])
    const typed = (await rowValues((await convert(json, { types: true })).bytes))[1]
    assert.deepEqual(typed, [new Date(2024, 0, 5), new Date(2024, 0, 5, 10, 30), 12, '007', '123456789012', 5])
})

test('jsonToXlsx: the objectColumns option sets the columns', async () => {
    const { bytes } = await convert('[{"a":1,"b":2,"c":3},{"a":4,"b":5,"c":6,"d":7}]', { objectColumns: [{ key: 'c', header: 'C' }, { key: 'd' }] })
    assert.deepEqual(await rowValues(bytes), [['C', 'd'], [3], [6, 7]])
})

test('jsonToXlsx: empty input and an empty array give a valid workbook', async () => {
    assert.deepEqual(await rowValues((await convert('')).bytes), [])
    assert.deepEqual(await rowValues((await convert('[]')).bytes), [])
})

test('jsonToXlsx: errors name the record and remove the output file', async () => {
    const output = temporaryPath('bad.xlsx')
    await assert.rejects(jsonToXlsx(Buffer.from('[{"a":1},{"a":2},{"a":}]'), output), (error: ConvertError) =>
        error instanceof ConvertError && error.code === 'BAD_JSON' && error.record === 3)
    assert.equal(fs.existsSync(output), false)
    await assert.rejects(jsonToXlsx(Buffer.from('[{"a":"' + 'x'.repeat(5000) + '"}]'), output, { maxRecordBytes: 1000 }),
        (error: ConvertError) => error.code === 'RECORD_TOO_LARGE')
    await assert.rejects(jsonToXlsx(Buffer.from('[{}]'), output), (error: ConvertError) => error.code === 'BAD_VALUE')
    assert.equal(fs.existsSync(output), false)
})

test('jsonToXlsx: bad options are rejected', async () => {
    await assert.rejects(convert('[]', { format: 'xml' as 'auto' }), (error: ConvertError) => error.code === 'BAD_OPTION')
    await assert.rejects(convert('[]', { maxRecordBytes: 0 }), (error: ConvertError) => error.code === 'BAD_OPTION')
})

function numberedJson(count: number): string {
    const lines: string[] = []
    for (let index = 1; index <= count; index++) lines.push(`{"n":${index},"label":"row ${index}"}`)
    return lines.join('\n') + '\n'
}

test('jsonToXlsx: the sheet limit is an error by default and newSheet continues', async () => {
    await assert.rejects(convert(numberedJson(10), { maxRows: 5 }), SheetRowLimitError)
    const { result } = await convert(numberedJson(1000), { maxRows: 300, sheetOverflow: 'newSheet' })
    assert.deepEqual(result.sheets.map(sheet => sheet.rows), [300, 300, 300, 104])
    assert.deepEqual(result.sheets.map(sheet => sheet.name), ['Sheet1', 'Sheet1 (2)', 'Sheet1 (3)', 'Sheet1 (4)'])
})

test('round trip: xlsx to JSON to xlsx and xlsx to NDJSON to xlsx keep the rows', async () => {
    const rows: CellValue[][] = [
        ['id', 'text', 'amount', 'day', 'flag'],
        [1, 'a "quoted" text', 1.5, new Date(2024, 0, 1), true],
        [2, 'new\nline', -2, new Date(2024, 5, 30, 8, 15), false],
        [3, 'é☃', 0, null, true]
    ]
    const original = await xlsxFromRows(rows)
    const expected = await rowValues(original)
    for (const format of ['json', 'ndjson'] as const) {
        const json = new CollectingWritable()
        await xlsxToJson(original, json, { format })
        const again = await convert(json.bytes, { types: true })
        const actual = await rowValues(again.bytes)
        assert.equal(actual.length, expected.length)
        for (let index = 0; index < expected.length; index++) {
            assert.deepEqual(actual[index].slice(0, 3), expected[index].slice(0, 3), `${format} row ${index}`)
            assert.deepEqual(actual[index][4], expected[index][4])
        }
        assert.deepEqual(actual[1][3], expected[1][3])
        assert.deepEqual(actual[2][3], expected[2][3])
    }
    const csv = new CollectingWritable()
    await xlsxToCsv(original, csv)
    assert.ok(csv.text.length > 0)
})

test('jsonToXlsx: a key that the first object does not have fails, with the object number', async () => {
    const error = await assert.rejects(convert('{"a":1}\n{"a":2,"b":3}\n'), (error: unknown) => {
        assert.ok(error instanceof ConvertError)
        assert.equal(error.code, 'UNKNOWN_KEY')
        assert.equal(error.record, 2)
        assert.match(error.message, /Object 2 has the key "b"/)
        return true
    })
    void error
})

test('jsonToXlsx: extraKeys ignore and objectColumns do not write the other keys', async () => {
    const json = '{"a":1}\n{"a":2,"b":3}\n'
    assert.deepEqual(await rowValues((await convert(json, { extraKeys: 'ignore' })).bytes), [['a'], [1], [2]])
    assert.deepEqual(await rowValues((await convert(json, { objectColumns: [{ key: 'a' }] })).bytes), [['a'], [1], [2]])
})
