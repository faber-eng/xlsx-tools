import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import { Readable } from 'stream'
import { ConvertError, CellValue, SheetRowLimitError, csvToXlsx } from '../index'
import { CsvParser } from '../src/csv-parser'
import { CollectingWritable, chunked, oneByteAtATime, rowValues, temporaryPath } from './support/convert-helpers'

function parseAll(text: string, delimiter = ',', skipEmptyLines = true, pieceSize = text.length || 1): string[][] {
    const parser = new CsvParser(delimiter.charCodeAt(0), skipEmptyLines)
    const records: string[][] = []
    for (let offset = 0; offset < text.length; offset += pieceSize) {
        parser.feed(text.substring(offset, offset + pieceSize))
        for (let record = parser.next(); record !== undefined; record = parser.next()) records.push(record)
    }
    const last = parser.finish()
    if (last) records.push(last)
    return records
}

const parserCases: [string, string, string[][]][] = [
    ['plain', 'a,b,c\n1,2,3\n', [['a', 'b', 'c'], ['1', '2', '3']]],
    ['no final line end', 'a,b\n1,2', [['a', 'b'], ['1', '2']]],
    ['CRLF', 'a,b\r\n1,2\r\n', [['a', 'b'], ['1', '2']]],
    ['lone CR', 'a,b\r1,2\r', [['a', 'b'], ['1', '2']]],
    ['quotes and doubled quotes', '"a ""b"" c",d\n', [['a "b" c', 'd']]],
    ['CRLF and LF in quotes', '"line1\r\nline2\nline3",x\n', [['line1\r\nline2\nline3', 'x']]],
    ['delimiter in quotes', '"a,b",c\n', [['a,b', 'c']]],
    ['empty fields', ',,\n,a,\n', [['', '', ''], ['', 'a', '']]],
    ['ragged rows', 'a,b,c\n1\n1,2,3,4\n', [['a', 'b', 'c'], ['1'], ['1', '2', '3', '4']]],
    ['empty lines are skipped', 'a\n\n\r\n\nb\n', [['a'], ['b']]],
    ['a quoted empty field is not an empty line', '""\na\n', [[''], ['a']]],
    ['text after the closing quote stays text', '"ab"cd,e\n', [['abcd', 'e']]],
    ['a quote inside an unquoted field is text', 'ab"cd,e\n', [['ab"cd', 'e']]],
    ['trailing delimiter makes an empty last field', 'a,\n', [['a', '']]],
    ['only a quoted empty field at the end', 'a\n""', [['a'], ['']]]
]

for (const [name, text, expected] of parserCases) {
    test(`CSV parser: ${name}`, () => {
        assert.deepEqual(parseAll(text), expected)
        assert.deepEqual(parseAll(text, ',', true, 1), expected, 'one character at a time')
        assert.deepEqual(parseAll(text, ',', true, 2), expected, 'two characters at a time')
    })
}

test('CSV parser: the empty lines can be kept', () => {
    assert.deepEqual(parseAll('a\n\nb\n', ',', false), [['a'], [''], ['b']])
})

test('CSV parser: other delimiters', () => {
    assert.deepEqual(parseAll('a;b\n"c;d";e\n', ';'), [['a', 'b'], ['c;d', 'e']])
    assert.deepEqual(parseAll('a\tb\n', '\t'), [['a', 'b']])
})

test('CSV parser: an unclosed quote fails at the end and, with a long field, at the field limit', () => {
    assert.throws(() => parseAll('a,"unclosed'), (error: ConvertError) => error.code === 'BAD_CSV' && error.record === 1)
    const long = '"' + 'x'.repeat(40000)
    assert.throws(() => parseAll(`h\n${long}\n`), (error: ConvertError) =>
        error.code === 'FIELD_TOO_LONG' && error.record === 2 && /Check for a quote that does not close/.test(error.message))
})

test('CSV parser: the field limit is 32,767 characters', () => {
    assert.equal(parseAll('x'.repeat(32767))[0][0].length, 32767)
    assert.throws(() => parseAll('x'.repeat(32768)), (error: ConvertError) => error.code === 'FIELD_TOO_LONG')
    assert.throws(() => parseAll('x'.repeat(32768), ',', true, 1000), (error: ConvertError) => error.code === 'FIELD_TOO_LONG')
})

test('CSV parser: the field limit holds for a field that grows over many pieces', () => {
    assert.throws(() => parseAll('"' + 'y'.repeat(100000) + '"', ',', true, 7), (error: ConvertError) => error.code === 'FIELD_TOO_LONG')
})

test('CSV parser: a record has 16,384 fields at most', () => {
    assert.equal(parseAll(','.repeat(16383))[0].length, 16384)
    assert.throws(() => parseAll(','.repeat(16384)), (error: ConvertError) => error.code === 'TOO_MANY_FIELDS' && error.record === 1)
})

test('CSV parser: a record has 33,554,432 characters of text at most', () => {
    const field = 'z'.repeat(30000)
    const record = Array.from({ length: 1200 }, () => field).join(',')
    assert.throws(() => parseAll(record, ',', true, 65536), (error: ConvertError) => error.code === 'RECORD_TOO_LARGE')
})

async function convert(csv: string | Buffer | Readable, options: Parameters<typeof csvToXlsx>[2] = {}) {
    const sink = new CollectingWritable()
    const result = await csvToXlsx(typeof csv === 'string' ? Buffer.from(csv) : csv, sink, options)
    return { result, bytes: sink.bytes }
}

test('csvToXlsx: typed cells and the header row', async () => {
    const csv = 'id,name,amount,when,at,ok\n1,Ann,9.5,2024-01-05,2024-01-05 10:30:00,TRUE\n2,"B, ""Bo""",-3,2024-02-29,2024-02-29T08:00,FALSE\n'
    const { result, bytes } = await convert(csv)
    assert.equal(result.rows, 3)
    const rows = await rowValues(bytes)
    assert.deepEqual(rows[0], ['id', 'name', 'amount', 'when', 'at', 'ok'])
    assert.deepEqual(rows[1], [1, 'Ann', 9.5, new Date(2024, 0, 5), new Date(2024, 0, 5, 10, 30), true])
    assert.deepEqual(rows[2], [2, 'B, "Bo"', -3, new Date(2024, 1, 29), new Date(2024, 1, 29, 8, 0), false])
})

test('csvToXlsx: text that Excel would change stays text', async () => {
    const values = ['007', '12345678901234567', '123456789012', '+5', ' 12', '12 ', '1e5', '1,234', '2024-13-45', '1900-01-01', '2024-01-05T10:00:00Z', 'true', '0x1F', '1.', '.5', '--5']
    const csv = 'v\n' + values.map(value => `"${value}"`).join('\n') + '\n'
    const rows = await rowValues((await convert(csv)).bytes)
    for (let index = 0; index < values.length; index++) assert.equal(rows[index + 1][0], values[index], values[index])
})

test('csvToXlsx: small numbers and negative numbers become numbers', async () => {
    const rows = await rowValues((await convert('v\n0\n-0.5\n12\n99999999999\n')).bytes)
    assert.deepEqual(rows.slice(1).map(row => row[0]), [0, -0.5, 12, 99999999999])
})

test('csvToXlsx: text that starts with = is text, never a formula', async () => {
    const { bytes } = await convert('f\n=1+1\n"=HYPERLINK(""http://x"")"\n@SUM(A1)\n')
    const rows = await rowValues(bytes)
    assert.deepEqual(rows.slice(1).map(row => row[0]), ['=1+1', '=HYPERLINK("http://x")', '@SUM(A1)'])
    const sheet = require('fflate').strFromU8(require('fflate').unzipSync(bytes)['xl/worksheets/sheet1.xml'])
    assert.ok(!sheet.includes('<f>'))
})

test('csvToXlsx: types false writes all cells as text', async () => {
    const rows = await rowValues((await convert('a,b\n1,2024-01-05\nTRUE,x\n', { types: false })).bytes)
    assert.deepEqual(rows, [['a', 'b'], ['1', '2024-01-05'], ['TRUE', 'x']])
})

test('csvToXlsx: header false keeps the first record as data', async () => {
    const rows = await rowValues((await convert('1,2\n3,4\n', { header: false })).bytes)
    assert.deepEqual(rows, [[1, 2], [3, 4]])
})

test('csvToXlsx: the header is bold and frozen', async () => {
    const { bytes } = await convert('a,b\n1,2\n')
    const files = require('fflate').unzipSync(bytes)
    const sheet = require('fflate').strFromU8(files['xl/worksheets/sheet1.xml'])
    const styles = require('fflate').strFromU8(files['xl/styles.xml'])
    assert.match(sheet, /<pane /)
    assert.match(styles, /<b\/>/)
})

test('csvToXlsx: auto delimiter picks the most frequent candidate outside quotes', async () => {
    const cases: [string, CellValue[][]][] = [
        ['a;b;c\n1;2;3\n', [['a', 'b', 'c'], [1, 2, 3]]],
        ['a\tb\n1\t2\n', [['a', 'b'], [1, 2]]],
        ['a|b|c\n1|2|3\n', [['a', 'b', 'c'], [1, 2, 3]]],
        ['"a,b,c,d";e\n1;2\n', [['a,b,c,d', 'e'], [1, 2]]],
        ['single\n1\n', [['single'], [1]]]
    ]
    for (const [csv, expected] of cases) assert.deepEqual(await rowValues((await convert(csv)).bytes), expected, csv)
    assert.deepEqual(await rowValues((await convert('a;b\n1;2\n', { delimiter: ',' })).bytes), [['a;b'], ['1;2']])
})

test('csvToXlsx: auto delimiter works when the first line is longer than the detect limit', async () => {
    const first = Array.from({ length: 9000 }, (_, index) => `column${index}`).join(';')
    assert.ok(first.length > 65536)
    const rows = await rowValues((await convert(first + '\n1;2\n', { header: false })).bytes)
    assert.equal(rows[0].length, 9000)
    assert.deepEqual(rows[1], [1, 2])
})

test('csvToXlsx: BOM, CRLF and chunk boundaries give the same result for every chunk size', async () => {
    const csv = '﻿id,note\r\n1,"first\r\nsecond"\r\n2,"say ""hi"""\r\n\r\n3,é☃\r\n'
    const expected = [['id', 'note'], [1, 'first\r\nsecond'], [2, 'say "hi"'], [3, 'é☃']]
    assert.deepEqual(await rowValues((await convert(csv)).bytes), expected)
    for (const size of [1, 2, 3, 5, 64]) {
        assert.deepEqual(await rowValues((await convert(chunked(Buffer.from(csv), size))).bytes), expected, `chunks of ${size}`)
    }
    assert.deepEqual(await rowValues((await convert(oneByteAtATime(Buffer.from(csv)))).bytes), expected)
})

test('csvToXlsx: latin1 and utf16le input', async () => {
    const latin1 = Buffer.from('name;city\nJos\xe9;M\xfcnchen\n', 'latin1')
    assert.deepEqual(await rowValues((await convert(latin1, { encoding: 'latin1' })).bytes), [['name', 'city'], ['José', 'München']])
    const utf16 = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('a,b\n1,☃ 😀\n', 'utf16le')])
    const expected = [['a', 'b'], [1, '☃ 😀']]
    assert.deepEqual(await rowValues((await convert(utf16, { encoding: 'utf16le' })).bytes), expected)
    assert.deepEqual(await rowValues((await convert(oneByteAtATime(utf16), { encoding: 'utf16le' })).bytes), expected)
})

test('csvToXlsx: a UTF-8 character that splits across chunks is decoded', async () => {
    const csv = Buffer.from('a\n☃😀\n')
    for (let size = 1; size < 6; size++) {
        assert.deepEqual(await rowValues((await convert(chunked(csv, size))).bytes), [['a'], ['☃😀']])
    }
})

test('csvToXlsx: ragged rows, empty lines and skipEmptyLines false', async () => {
    assert.deepEqual(await rowValues((await convert('a,b,c\n1\n\n1,2,3,4\n')).bytes), [['a', 'b', 'c'], [1], [1, 2, 3, 4]])
    const rows = await rowValues((await convert('a,b\n1,2\n\n3,4\n', { skipEmptyLines: false })).bytes, { blankRows: true })
    assert.equal(rows.length, 4)
})

test('csvToXlsx: an empty file and a header-only file give a valid workbook', async () => {
    assert.deepEqual(await rowValues((await convert('')).bytes), [])
    assert.deepEqual(await rowValues((await convert('a,b\n')).bytes), [['a', 'b']])
})

test('csvToXlsx: dates follow dateTimeZone', async () => {
    const rows = await rowValues((await convert('d\n2024-03-01 12:00:00\n', { dateTimeZone: 'utc' })).bytes, { dateTimeZone: 'utc' })
    assert.deepEqual(rows[1][0], new Date(Date.UTC(2024, 2, 1, 12)))
})

test('csvToXlsx: limits fail with a ConvertError and remove the output file', async () => {
    const output = temporaryPath('limit.xlsx')
    await assert.rejects(csvToXlsx(Buffer.from('a,b\n1,"' + 'x'.repeat(33000) + '"\n'), output), (error: ConvertError) =>
        error instanceof ConvertError && error.code === 'FIELD_TOO_LONG' && error.record === 2)
    assert.equal(fs.existsSync(output), false)
    await assert.rejects(csvToXlsx(Buffer.from('a\n"never closed'), output), (error: ConvertError) => error.code === 'BAD_CSV')
    assert.equal(fs.existsSync(output), false)
    await assert.rejects(csvToXlsx(Buffer.from(','.repeat(20000)), output), (error: ConvertError) => error.code === 'TOO_MANY_FIELDS')
})

test('csvToXlsx: a missing input file does not touch an existing output file', async () => {
    const output = temporaryPath('keep.xlsx')
    fs.writeFileSync(output, 'keep me')
    await assert.rejects(csvToXlsx(temporaryPath('missing.csv'), output), /ENOENT/)
    assert.equal(fs.readFileSync(output, 'utf8'), 'keep me')
})

test('csvToXlsx: a failing input destroys a Writable destination with the error', async () => {
    const sink = new CollectingWritable()
    const failing = new Readable({ read() { this.destroy(new Error('the input failed')) } })
    await assert.rejects(csvToXlsx(failing, sink), /the input failed/)
    assert.equal(sink.destroyed, true)
})

test('csvToXlsx: bad options are rejected', async () => {
    const sink = () => new CollectingWritable()
    await assert.rejects(csvToXlsx(Buffer.from('a'), sink(), { delimiter: ';;' }), (error: ConvertError) => error.code === 'BAD_OPTION')
    await assert.rejects(csvToXlsx(Buffer.from('a'), sink(), { delimiter: '"' }), (error: ConvertError) => error.code === 'BAD_OPTION')
    await assert.rejects(csvToXlsx(Buffer.from('a'), sink(), { encoding: 'klingon' as 'utf8' }), (error: ConvertError) => error.code === 'BAD_OPTION')
    await assert.rejects(csvToXlsx(Buffer.from('a'), sink(), { sheetOverflow: 'x' as 'error' }), (error: ConvertError) => error.code === 'BAD_OPTION')
})

function numberedCsv(count: number): string {
    let csv = 'n,label\n'
    for (let index = 1; index <= count; index++) csv += `${index},row ${index}\n`
    return csv
}

test('csvToXlsx: the sheet limit is SheetRowLimitError by default', async () => {
    await assert.rejects(convert(numberedCsv(10), { maxRows: 5 }), SheetRowLimitError)
    const output = temporaryPath('overflow.xlsx')
    await assert.rejects(csvToXlsx(Buffer.from(numberedCsv(10)), output, { maxRows: 5 }), SheetRowLimitError)
    assert.equal(fs.existsSync(output), false)
})

test('csvToXlsx: sheetOverflow newSheet continues on a new sheet and repeats the header', async () => {
    const count = 1000
    const { result, bytes } = await convert(numberedCsv(count), { maxRows: 300, sheetOverflow: 'newSheet', sheetName: 'Data' })
    assert.deepEqual(result.sheets.map(sheet => sheet.name), ['Data', 'Data (2)', 'Data (3)', 'Data (4)'])
    assert.deepEqual(result.sheets.map(sheet => sheet.rows), [300, 300, 300, 104])
    const names: string[] = []
    let total = 0
    const { openWorkbook } = require('../index')
    const workbook = await openWorkbook(bytes)
    try {
        for (const sheet of workbook.sheets) {
            names.push(sheet.name)
            let first = true
            for await (const row of workbook.rows(sheet.index)) {
                if (first) assert.deepEqual(row.values, ['n', 'label'])
                else total++
                first = false
            }
        }
    } finally {
        await workbook.close()
    }
    assert.equal(total, count)
    assert.deepEqual(names, ['Data', 'Data (2)', 'Data (3)', 'Data (4)'])
})

test('csvToXlsx: newSheet with a long sheet name keeps the name within 31 characters', async () => {
    const name = 'A'.repeat(31)
    const { result } = await convert(numberedCsv(20), { maxRows: 8, sheetOverflow: 'newSheet', sheetName: name })
    for (const sheet of result.sheets) assert.ok(sheet.name.length <= 31, sheet.name)
    assert.ok(result.sheets.length > 1)
})

test('csvToXlsx: newSheet fails clearly when the header fills a whole sheet', async () => {
    await assert.rejects(convert(numberedCsv(5), { maxRows: 1, sheetOverflow: 'newSheet' }), (error: Error) => /maxRows/.test(error.message))
})

test('csvToXlsx: round trip xlsx to CSV to xlsx keeps the rows', async () => {
    const { xlsxToCsv } = require('../index')
    const { xlsxFromRows } = require('./support/convert-helpers')
    const rows: CellValue[][] = [
        ['id', 'text', 'amount', 'day', 'moment', 'flag'],
        [1, 'plain', 1.5, new Date(2024, 0, 1), new Date(2024, 0, 1, 13, 45, 10), true],
        [2, 'with, comma and "quotes"', -20.25, new Date(2024, 11, 31), new Date(2024, 11, 31, 0, 0, 1, 250), false],
        [3, 'two\nlines', 0, new Date(1999, 5, 6), new Date(1999, 5, 6, 23, 59, 59), true],
        [4, ' padded ', 1e21, new Date(2000, 1, 29), new Date(2000, 1, 29, 12), false]
    ]
    const original = await xlsxFromRows(rows)
    const csv = new CollectingWritable()
    await xlsxToCsv(original, csv)
    const again = await convert(csv.bytes)
    const expected = await rowValues(original)
    const actual = await rowValues(again.bytes)
    assert.equal(actual.length, expected.length)
    for (let index = 0; index < expected.length; index++) {
        const wanted = expected[index].map((value: CellValue) => typeof value === 'number' && value === 1e21 ? String(value) : value)
        assert.deepEqual(actual[index], wanted, `row ${index}`)
    }
})
