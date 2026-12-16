import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { buildEncoded, ENCODED_CASES, encodedFileName } from './support/encoded-samples'
import * as fs from 'fs'
import * as path from 'path'
import { failureOf, rowsOf, valuesOf } from './support/text-helpers'

const fixtures = path.join(__dirname, 'fixtures', 'read', 'text')

test('Excel Unicode Text (UTF-16LE)', async () => {
    const file = fs.readFileSync(path.join(fixtures, 'excel-unicode.txt'))
    assert.equal(file[0], 0xff)
    const rows = await valuesOf(file)
    assert.equal(rows[0][0], 'text')
    assert.equal(rows[0][1], 'CJK 日本語')
    assert.equal(rows[0][2], 'smile 😀')
    assert.equal(rows[0][5], 'line one\nline two')
})

test('Excel Text (windows-1252)', async () => {
    const file = fs.readFileSync(path.join(fixtures, 'excel-tab.txt'))
    const rows = await valuesOf(file)
    assert.equal(rows[0][4], 'café')
    assert.equal(rows[1][2], 123.45)
})

test('UTF-16BE', async () => {
    const bytes = Buffer.from('a\té\r\n1\t2\r\n', 'utf16le')
    bytes.swap16()
    assert.deepEqual(await valuesOf(Buffer.concat([Buffer.from([0xfe, 0xff]), bytes])), [['a', 'é'], [1, 2]])
})

test('quoted field with tab and line break', async () => {
    const file = fs.readFileSync(path.join(fixtures, 'sap-export.xls'))
    assert.deepEqual(await valuesOf(file), [['Material', 'Description', 'Qty'], [100, 'two\tcolumns\r\nand two lines', 5], [200, 'plain', '007']])
})

test('empty line is an empty row', async () => {
    assert.deepEqual(await rowsOf(Buffer.from('a\tb\n\n\t\nc\td\n')), [
        { number: 1, values: ['a', 'b'] }, { number: 2, values: [] }, { number: 3, values: [] }, { number: 4, values: ['c', 'd'] }
    ])
})

test('types false gives text', async () => {
    assert.deepEqual(await valuesOf(Buffer.from('1\tTRUE\t2021-03-15\n'), undefined, { types: false }), [['1', 'TRUE', '2021-03-15']])
})

test('typed cells by default', async () => {
    assert.deepEqual(await valuesOf(Buffer.from('1\tTRUE\t007\t2021-03-15\n'), undefined, { dateTimeZone: 'utc' }), [[1, true, '007', new Date(Date.UTC(2021, 2, 15))]])
})

test('parser limit gives LIMIT', async () => {
    const error = await failureOf(Buffer.from(`a\t${'x'.repeat(40000)}\n`))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /32767 characters/)
})

test('a quote that does not close gives BAD_VALUE', async () => {
    const error = await failureOf(Buffer.from('a\t"never closed\n'))
    assert.equal(error.code, 'BAD_VALUE')
    assert.match(error.message, /quote that does not close/)
})

test('NUL past the sniffed bytes becomes U+FFFD in a field', async () => {
    const padding = 'x\ty\n'.repeat(20000)
    const rows = await valuesOf(Buffer.from(`a\tb\n${padding}c\u0000d\te\n`))
    assert.deepEqual(rows[rows.length - 1], ['c\ufffdd', 'e'])
})

test('NUL in the sniffed bytes is not tsv', async () => {
    assert.equal((await failureOf(Buffer.from('a\tb\u0000c\n1\t2\n'))).code, 'NOT_ZIP')
})


for (const caseData of ENCODED_CASES) {
    const built = buildEncoded(caseData, 'tsv')
    const file = path.join(fixtures, 'encodings', encodedFileName(caseData, 'tsv'))

    test(`${caseData.name}: the option decodes the text, with a character across the 64 KiB block and a lone lead byte at the end`, async () => {
        assert.deepEqual(fs.readFileSync(file), built.bytes)
        const options = { types: false, encoding: caseData.label }
        assert.deepEqual(await valuesOf(file, 0, options), built.rows)
        assert.deepEqual(await valuesOf(built.bytes, 0, options), built.rows)
        assert.deepEqual(await valuesOf(fs.createReadStream(file), 0, options), built.rows)
    })
}

test('tab-separated text without the option and with a Shift_JIS byte reads as windows-1252', async () => {
    assert.deepEqual(await valuesOf(Buffer.from([0x61, 0x09, 0x93, 0xfa, 0x0a, 0x62, 0x09, 0x63])), [['a', '“ú'], ['b', 'c']])
})

test('tab-separated text: a Shift_JIS lead byte before a tab or a line end gives U+FFFD and keeps the separator', async () => {
    const file = Buffer.from([0x61, 0x81, 0x09, 0x62, 0x81, 0x0d, 0x0a, 0x63, 0x09, 0x64])
    assert.deepEqual(await valuesOf(file, 0, { encoding: 'shift_jis' }), [['a�', 'b�'], ['c', 'd']])
})

test('tab-separated text: the option wins over the sniff, and a UTF-8 BOM wins over the option', async () => {
    const text = Buffer.from('a\t日本\nb\tc\n')
    assert.deepEqual(await valuesOf(text), [['a', '日本'], ['b', 'c']])
    assert.deepEqual(await valuesOf(text, 0, { encoding: 'windows-1252' }), [['a', 'æ—¥æœ¬'], ['b', 'c']])
    assert.deepEqual(await valuesOf(Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), text]), 0, { encoding: 'windows-1252' }), [['a', '日本'], ['b', 'c']])
})
