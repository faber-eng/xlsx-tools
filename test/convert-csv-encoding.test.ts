import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { ConvertError, CellValue, csvToXlsx } from '../index'
import { CollectingWritable, chunked, oneByteAtATime, rowValues } from './support/convert-helpers'

async function convert(source: Buffer | AsyncIterable<Buffer>, encoding?: string): Promise<CellValue[][]> {
    const sink = new CollectingWritable()
    await csvToXlsx(source as Buffer, sink, { encoding: encoding as 'utf8' })
    return rowValues(sink.bytes)
}

function bytes(hex: string): Buffer {
    return Buffer.from(hex.replace(/\s+/g, ''), 'hex')
}

const ASCII_HEAD = Buffer.from('k,v\n1,')
const ASCII_TAIL = Buffer.from('\n')

const cases: { label: string, encoded: string, text: string }[] = [
    { label: 'shift_jis', encoded: '93fa 967b 8cea', text: '日本語' },
    { label: 'sjis', encoded: '93fa 967b 8cea', text: '日本語' },
    { label: 'cp932', encoded: '93fa 967b 8cea', text: '日本語' },
    { label: 'euc-jp', encoded: 'c6fc cbdc b8ec', text: '日本語' },
    { label: 'gbk', encoded: 'd6d0 cec4', text: '中文' },
    { label: 'gb2312', encoded: 'd6d0 cec4', text: '中文' },
    { label: 'cp936', encoded: 'd6d0 cec4', text: '中文' },
    { label: 'gb18030', encoded: 'd6d0 cec4 81308130 90308130', text: '中文\u0080\u{10000}' },
    { label: 'big5', encoded: 'a4a4 a4e5', text: '中文' },
    { label: 'cp950', encoded: 'a4a4 a4e5', text: '中文' },
    { label: 'euc-kr', encoded: 'c7d1 b1b9 beee', text: '한국어' },
    { label: 'cp949', encoded: 'c7d1 b1b9 beee', text: '한국어' },
    { label: 'windows-1250', encoded: '5a61 bf f3 b3 e6 20 80', text: 'Zażółć €' },
    { label: 'windows-1251', encoded: 'cff0 e8e2 e5f2 20 88', text: 'Привет €' },
    { label: 'windows-1252', encoded: '4a6f73 e9 20 80', text: 'José €' }
]

for (const { label, encoded, text } of cases) {
    test(`csvToXlsx: ${label} input, whole and in every chunk size`, async () => {
        const csv = Buffer.concat([ASCII_HEAD, bytes(encoded), ASCII_TAIL])
        const expected = [['k', 'v'], [1, text]]
        assert.deepEqual(await convert(csv, label), expected)
        assert.deepEqual(await convert(csv, label.toUpperCase()), expected)
        for (let size = 1; size <= 4; size++) assert.deepEqual(await convert(chunked(csv, size), label), expected, `chunks of ${size}`)
        assert.deepEqual(await convert(oneByteAtATime(csv), label), expected)
    })
}

test('csvToXlsx: a multi-byte character split at the 64 KiB block end', async () => {
    const filler = Buffer.from('k,v\nzz\n' + 'z\n'.repeat(32763) + '2,')
    assert.equal(filler.length, 65535)
    const csv = Buffer.concat([filler, bytes('93fa 967b'), ASCII_TAIL])
    const rows = await convert(csv, 'shift_jis')
    assert.deepEqual(rows[rows.length - 1], [2, '日本'])
})

test('csvToXlsx: an invalid multi-byte sequence gives U+FFFD, not an error', async () => {
    const csv = Buffer.concat([ASCII_HEAD, bytes('93 ff 8c'), ASCII_TAIL])
    const rows = await convert(csv, 'shift_jis')
    assert.equal(typeof rows[1][1], 'string')
    assert.equal((rows[1][1] as string).includes('�'), true)
})

test('csvToXlsx: latin1 is windows-1252, so 0x80 is the euro sign', async () => {
    const csv = Buffer.concat([ASCII_HEAD, bytes('80 9f e9'), ASCII_TAIL])
    assert.deepEqual((await convert(csv, 'latin1'))[1], [1, '€Ÿé'])
    assert.deepEqual((await convert(csv, 'iso-8859-1'))[1], [1, '€Ÿé'])
})

function utf16BigEndian(text: string): Buffer {
    const little = Buffer.from(text, 'utf16le')
    for (let index = 0; index + 1 < little.length; index += 2) {
        const first = little[index]
        little[index] = little[index + 1]
        little[index + 1] = first
    }
    return little
}

const bomCases: { name: string, bom: number[], encode: (text: string) => Buffer }[] = [
    { name: 'UTF-8', bom: [0xef, 0xbb, 0xbf], encode: text => Buffer.from(text, 'utf8') },
    { name: 'UTF-16LE', bom: [0xff, 0xfe], encode: text => Buffer.from(text, 'utf16le') },
    { name: 'UTF-16BE', bom: [0xfe, 0xff], encode: utf16BigEndian }
]

for (const { name, bom, encode } of bomCases) {
    test(`csvToXlsx: a ${name} byte order mark wins over the encoding option`, async () => {
        const csv = Buffer.concat([Buffer.from(bom), encode('a,b\n1,☃ é\n')])
        const expected = [['a', 'b'], [1, '☃ é']]
        for (const option of [undefined, 'utf8', 'utf-16le', 'utf-16be', 'latin1', 'shift_jis', 'gb18030']) {
            assert.deepEqual(await convert(csv, option), expected, `option ${option}`)
            assert.deepEqual(await convert(oneByteAtATime(csv), option), expected, `one byte at a time, option ${option}`)
        }
    })
}

test('csvToXlsx: UTF-16BE input without a byte order mark', async () => {
    assert.deepEqual(await convert(utf16BigEndian('a,b\n1,é\n'), 'utf-16be'), [['a', 'b'], [1, 'é']])
})

test('csvToXlsx: a file with fewer than three bytes', async () => {
    assert.deepEqual(await convert(Buffer.from('a'), 'utf8'), [['a']])
    assert.deepEqual(await convert(Buffer.from([0xff, 0xfe]), 'utf8'), [])
    assert.deepEqual(await convert(Buffer.alloc(0), 'shift_jis'), [])
    assert.deepEqual(await convert(oneByteAtATime(Buffer.from('é,b\n', 'utf8')), 'utf8'), [['é', 'b']])
})

test('csvToXlsx: a bad encoding label lists the canonical names', async () => {
    for (const label of ['ascii2', 'iso-2022-jp', 'utf-32', 'replacement', '', 5]) {
        await assert.rejects(
            convert(Buffer.from('a'), label as string),
            (error: ConvertError) => error.code === 'BAD_OPTION' && /must be one of: utf-8, utf-16le, utf-16be, windows-1252, .*euc-kr, ibm866, .*x-mac-cyrillic$/.test(error.message),
            String(label)
        )
    }
})
