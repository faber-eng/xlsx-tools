import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { Writable } from 'node:stream'
import { createXlsxWriter, readRows } from '../index'
import { cellTags, cellXml, prefixedCellXml } from '../src/workbook-writer'

const SPACES = [
    0x09, 0x0a, 0x0d, 0x20, 0x85, 0xa0, 0x1680, 0x2000, 0x2001, 0x2002, 0x2003, 0x2004, 0x2005, 0x2006, 0x2007, 0x2008, 0x2009, 0x200a,
    0x2028, 0x2029, 0x202f, 0x205f, 0x3000, 0xfeff
].map(code => String.fromCharCode(code))

const NOT_SPACES = [0x21, 0x84, 0x86, 0x9f, 0xa1, 0x167f, 0x1681, 0x180e, 0x1fff, 0x200b, 0x2027, 0x202a, 0x2030, 0x2060, 0x2fff, 0x3001, 0xfefe].map(code => String.fromCharCode(code))

const LONG = 32767

/** Each text, and the text that the cell must hold. */
const KEPT: [string, string][] = [
    ['\u0001 abc', ' abc'], ['abc \u0001', 'abc '], ['\ud800 abc', ' abc'], ['abc \udc00', 'abc '], ['\u000b abc', ' abc'],
    [' ', ' '], ['\u00a0', '\u00a0'],
    [' _x0041_', ' _x0041_'], [' <b>', ' <b>'],
    ['a'.repeat(LONG - 1) + ' tail', 'a'.repeat(LONG - 1) + ' '],
    ['a'.repeat(LONG - 2) + ' \ud83d\ude00', 'a'.repeat(LONG - 2) + ' ']
]
const SHORT: [string, string][] = [
    ['a\tb', 'a\tb'], ['a\nb', 'a\nb'], ['one\r\ntwo & three', 'one\r\ntwo & three'],
    ['abc', 'abc'], ['a  b', 'a  b'], ['a\u00a0b', 'a\u00a0b'], ['a b & c', 'a b & c'], ['<b>', '<b>'], ['"', '"'], ['_x0041_', '_x0041_'], ['_x0020_a', '_x0020_a'],
    ['\ud83d\ude00', '\ud83d\ude00'], ['\ud83d\ude00 text \ud83d\ude00', '\ud83d\ude00 text \ud83d\ude00'], ['\u65e5\u672c \u8a9e', '\u65e5\u672c \u8a9e'],
    ['\u0001abc\u0002', 'abc'], ['a'.repeat(LONG) + ' ', 'a'.repeat(LONG)], ['a'.repeat(LONG - 1) + '\ud83d\ude00', 'a'.repeat(LONG - 1)]
]
for (const space of SPACES) {
    KEPT.push([`${space}abc`, `${space}abc`], [`abc${space}`, `abc${space}`], [space, space])
}
for (const character of NOT_SPACES) SHORT.push([`${character}abc${character}`, `${character}abc${character}`])

function assertAttribute(text: string, kept: boolean): void {
    const tag = kept ? 't xml:space="preserve">' : 't>'
    const label = JSON.stringify(text.length > 60 ? `${text.slice(0, 5)}...${text.slice(-5)}` : text)
    assert.ok(cellXml('A1', 0, { value: text }).startsWith(`<c r="A1" s="0" t="inlineStr"><is><${tag}`), label)
    assert.ok(prefixedCellXml('A1', 0, { value: text }, cellTags('x')).startsWith(`<x:c r="A1" s="0" t="inlineStr"><x:is><x:${tag}`), label)
}

test('a cell text has xml:space only when it has white space at an edge', () => {
    for (const [text] of KEPT) assertAttribute(text, true)
    for (const [text] of SHORT) assertAttribute(text, false)
    assertAttribute('\u0001', true)
})

test('the reader gives each text back with its white space', async () => {
    const cases = [...KEPT, ...SHORT]
    const chunks: Buffer[] = []
    const output = new Writable({ write(chunk, _encoding, done) { chunks.push(chunk); done() } })
    const writer = createXlsxWriter(output)
    for (const [text] of cases) await writer.writeRows([{ cells: [{ value: text }] }])
    await writer.end()
    let index = 0
    for await (const row of readRows(Buffer.concat(chunks))) {
        const expected = cases[index][1]
        assert.equal(row.values[0] === expected, true, `row ${index + 1}: ${JSON.stringify(cases[index][0].slice(0, 20))} gives ${JSON.stringify(String(row.values[0]).slice(0, 20))}`)
        index++
    }
    assert.equal(index, cases.length)
})
