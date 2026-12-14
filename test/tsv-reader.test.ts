import { test } from 'node:test'
import * as assert from 'node:assert/strict'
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
