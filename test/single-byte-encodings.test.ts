import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { Readable } from 'stream'
import { csvToXlsx, openWorkbook, readRows } from '../index'
import { createLegacyDecoder, decodeLegacy, maxDecodedBytes, SingleByteEncoding, singleByteTable, Utf8Sink } from '../src/legacy-decoders'
import { isSingleByteEncoding, labelEncoding, TEXT_ENCODING_LABELS, TEXT_ENCODING_NAMES } from '../src/text-encoding'
import { detectSource } from '../src/workbook-source'
import { CollectingWritable, rowValues } from './support/convert-helpers'
import { valuesOf } from './support/text-helpers'

const SINGLE_BYTE: SingleByteEncoding[] = [
    'ibm866', 'iso-8859-2', 'iso-8859-3', 'iso-8859-4', 'iso-8859-5', 'iso-8859-6', 'iso-8859-7', 'iso-8859-8', 'iso-8859-8-i',
    'iso-8859-10', 'iso-8859-13', 'iso-8859-14', 'iso-8859-15', 'iso-8859-16', 'koi8-r', 'koi8-u', 'macintosh', 'windows-874',
    'windows-1250', 'windows-1251', 'windows-1252', 'windows-1253', 'windows-1254', 'windows-1255', 'windows-1256', 'windows-1257',
    'windows-1258', 'x-mac-cyrillic'
]

test('the library lists 28 single-byte encodings and 25 of them are new', () => {
    assert.equal(SINGLE_BYTE.length, 28)
    for (const name of SINGLE_BYTE) {
        assert.ok(TEXT_ENCODING_NAMES.includes(name), name)
        assert.ok(isSingleByteEncoding(name), name)
    }
    assert.equal(TEXT_ENCODING_NAMES.length, 12 + 25)
})

function standardDecoder(name: string): InstanceType<typeof TextDecoder> | undefined {
    let decoder: InstanceType<typeof TextDecoder>
    try {
        decoder = new TextDecoder(name)
    } catch {
        return undefined
    }
    const ascii = new Uint8Array(128)
    for (let byte = 0; byte < 128; byte++) ascii[byte] = byte
    return decoder.decode(ascii) === String.fromCharCode(...ascii) ? decoder : undefined
}

const NODE_MAJOR = Number(process.versions.node.split('.')[0])

test('all 256 bytes of each encoding give the text of the Node.js TextDecoder', { skip: NODE_MAJOR < 24 && 'the ICU of Node.js 22 does not follow the WHATWG tables' }, () => {
    const all = new Uint8Array(256)
    for (let byte = 0; byte < 256; byte++) all[byte] = byte
    for (const name of SINGLE_BYTE) {
        const reference = standardDecoder(name)
        if (reference === undefined) continue
        assert.equal(decodeLegacy(name, all), reference.decode(all), name)
        for (let byte = 0; byte < 256; byte++) {
            const one = Uint8Array.of(byte)
            assert.equal(decodeLegacy(name, one), reference.decode(one), `${name} 0x${byte.toString(16)}`)
        }
    }
})

test('a byte that the standard leaves unmapped gives U+FFFD', () => {
    const unmapped: Array<[SingleByteEncoding, number]> = [
        ['windows-1253', 0xaa], ['windows-1255', 0xd9], ['windows-1257', 0xa1], ['windows-874', 0xdb], ['iso-8859-3', 0xa5], ['iso-8859-6', 0xa1], ['iso-8859-7', 0xae], ['iso-8859-8', 0xa1]
    ]
    for (const [name, byte] of unmapped) {
        assert.equal(decodeLegacy(name, Uint8Array.of(byte)), '�', `${name} 0x${byte.toString(16)}`)
    }
})

test('the tables have 128 code points, all of them in the Basic Multilingual Plane', () => {
    for (const name of SINGLE_BYTE) {
        const table = singleByteTable(name)
        assert.equal(table.length, 128, name)
        for (let index = 0; index < 128; index++) {
            assert.ok(table[index] > 0 && table[index] <= 0xffff, `${name} ${index}`)
            assert.ok(table[index] < 0xd800 || table[index] > 0xdfff, `${name} ${index}`)
        }
    }
    assert.equal(singleByteTable('iso-8859-8-i'), singleByteTable('iso-8859-8'))
})

test('the output is at most 3 times the input plus 3 bytes, for any split', () => {
    for (const name of SINGLE_BYTE) {
        const bytes = new Uint8Array(2048)
        for (let index = 0; index < bytes.length; index++) bytes[index] = 0x80 + (index % 128)
        const whole = decodeLegacy(name, bytes)
        for (const cut of [0, 1, 1000, 2047, 2048]) {
            const decoder = createLegacyDecoder(name)
            const out = new Utf8Sink(16)
            decoder.decode(bytes.subarray(0, cut), out)
            decoder.decode(bytes.subarray(cut), out)
            decoder.finish(out)
            assert.ok(out.length <= bytes.length * 3 + 3, name)
            assert.ok(out.length <= maxDecodedBytes(bytes.length), name)
            assert.equal(Buffer.from(out.bytes.subarray(0, out.length)).toString('utf8'), whole, `${name} cut ${cut}`)
        }
    }
})

test('each label of a single-byte encoding maps to the encoding of the Node.js TextDecoder', () => {
    let count = 0
    for (const [label, encoding] of TEXT_ENCODING_LABELS) {
        if (!isSingleByteEncoding(encoding)) continue
        count++
        const reference = standardDecoder(label)
        if (reference !== undefined) assert.equal(reference.encoding, encoding, label)
        assert.equal(labelEncoding(label), encoding, label)
        assert.equal(labelEncoding(`  ${label.toUpperCase()}\t`), encoding, label)
    }
    assert.equal(count, 168)
})

test('labels of the new encodings', () => {
    const labels: Array<[string, string]> = [
        ['latin2', 'iso-8859-2'], ['l9', 'iso-8859-15'], ['csisolatin9', 'iso-8859-15'], ['iso885915', 'iso-8859-15'], ['866', 'ibm866'], ['koi', 'koi8-r'],
        ['koi8-ru', 'koi8-u'], ['mac', 'macintosh'], ['x-mac-roman', 'macintosh'], ['x-mac-ukrainian', 'x-mac-cyrillic'], ['tis-620', 'windows-874'],
        ['iso-8859-11', 'windows-874'], ['iso-8859-9', 'windows-1254'], ['latin5', 'windows-1254'], ['greek', 'iso-8859-7'], ['hebrew', 'iso-8859-8'],
        ['visual', 'iso-8859-8'], ['logical', 'iso-8859-8-i'], ['iso-8859-8-i', 'iso-8859-8-i'], ['iso-8859-6-e', 'iso-8859-6'], ['arabic', 'iso-8859-6'],
        ['cp1253', 'windows-1253'], ['x-cp1258', 'windows-1258'], ['iso-8859-16', 'iso-8859-16'], ['latin6', 'iso-8859-10'], ['cyrillic', 'iso-8859-5']
    ]
    for (const [label, encoding] of labels) assert.equal(labelEncoding(label), encoding, label)
    for (const label of ['iso-2022-jp', 'utf-32', 'x-user-defined', 'replacement', 'hz-gb-2312', 'iso-8859-12', 'iso-8859-1x', '']) {
        assert.equal(labelEncoding(label), undefined, label)
    }
})

function encodeWith(encoding: SingleByteEncoding, text: string): Buffer {
    const table = singleByteTable(encoding)
    const bytes: number[] = []
    for (let index = 0; index < text.length; index++) {
        const code = text.charCodeAt(index)
        if (code < 0x80) {
            bytes.push(code)
            continue
        }
        const at = table.indexOf(code)
        assert.ok(at !== -1, `${encoding} has no byte for U+${code.toString(16)}`)
        bytes.push(0x80 + at)
    }
    return Buffer.from(bytes)
}

const HUNGARIAN = 'Árvíztűrő tükörfúrógép, Łódź, Żółć'
const FRENCH = 'Œuvre, Ÿ, €, Š, ž, œ'

function html(charset: string, head: Buffer, body: Buffer): Buffer {
    return Buffer.concat([
        Buffer.from(`<html><head><meta charset="${charset}"></head><body><table><tr><td>`), head, Buffer.from('</td><td>'), body,
        Buffer.from('</td></tr></table></body></html>')
    ])
}

function spreadsheetMl(declared: string, text: Buffer): Buffer {
    return Buffer.concat([
        Buffer.from(`<?xml version="1.0" encoding="${declared}"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="a"><Table><Row><Cell><Data ss:Type="String">`),
        text,
        Buffer.from('</Data></Cell><Cell><Data ss:Type="Number">7</Data></Cell></Row></Table></Worksheet></Workbook>')
    ])
}

test('an HTML file in ISO-8859-2 with a meta charset, with the option, and from a stream', async () => {
    const file = html('ISO-8859-2', encodeWith('iso-8859-2', HUNGARIAN), encodeWith('iso-8859-2', 'ĄĘŁŃ'))
    assert.equal(detectSource(file).encoding, 'iso-8859-2')
    assert.deepEqual(await valuesOf(file), [[HUNGARIAN, 'ĄĘŁŃ']])
    assert.deepEqual(await valuesOf(file, undefined, { encoding: 'latin2' }), [[HUNGARIAN, 'ĄĘŁŃ']])
    const plain = Buffer.concat([Buffer.from('<table><tr><td>'), encodeWith('iso-8859-2', HUNGARIAN), Buffer.from('</td></tr></table>')])
    assert.deepEqual(await valuesOf(plain, undefined, { encoding: 'iso-8859-2' }), [[HUNGARIAN]])
    const rows: unknown[][] = []
    for await (const row of readRows(Readable.from([file.subarray(0, 77), file.subarray(77)]))) rows.push(row.values)
    assert.deepEqual(rows, [[HUNGARIAN, 'ĄĘŁŃ']])
})

test('a SpreadsheetML file in ISO-8859-15 with the XML declaration', async () => {
    const file = spreadsheetMl('ISO-8859-15', encodeWith('iso-8859-15', FRENCH))
    assert.equal(detectSource(file).encoding, 'iso-8859-15')
    assert.deepEqual(await valuesOf(file), [[FRENCH, 7]])
    assert.deepEqual(await valuesOf(file, undefined, { encoding: 'l9' }), [[FRENCH, 7]])
})

test('the single-byte files use no temporary file and the budget counts the source bytes', async () => {
    const file = html('iso-8859-2', encodeWith('iso-8859-2', HUNGARIAN), encodeWith('iso-8859-2', 'a'))
    const workbook = await openWorkbook(file, { maxUncompressedBytes: file.length * 2 })
    try {
        for await (const _row of workbook.rows()) {}
    } finally {
        await workbook.close()
    }
    await assert.rejects(valuesOf(file, undefined, { maxUncompressedBytes: file.length - 1 }), { code: 'LIMIT' })
})

test('tab-separated text in KOI8-R', async () => {
    const file = Buffer.concat([encodeWith('koi8-r', 'Привет'), Buffer.from('\t1\n')])
    assert.deepEqual(await valuesOf(file, undefined, { encoding: 'koi8-r' }), [['Привет', 1]])
})

test('csvToXlsx reads each single-byte encoding that has a sample text', async () => {
    const samples: Array<[SingleByteEncoding, string]> = [
        ['iso-8859-2', HUNGARIAN], ['iso-8859-15', FRENCH], ['koi8-r', 'Привет'], ['koi8-u', 'Їжак'], ['ibm866', 'Привет'], ['windows-1253', 'Γειά σου'],
        ['windows-1254', 'Şğİı'], ['windows-1255', 'שלום'], ['windows-1256', 'سلام'], ['windows-1257', 'Ąžuolas'], ['windows-1258', 'Vi\u00ea\u0323t'], ['windows-874', 'สวัสดี'],
        ['macintosh', 'Äöü€'], ['x-mac-cyrillic', 'Привет'], ['iso-8859-7', 'Γειά'], ['iso-8859-5', 'Привет']
    ]
    for (const [encoding, text] of samples) {
        const csv = Buffer.concat([Buffer.from('k,v\n1,"'), encodeWith(encoding, text), Buffer.from('"\n')])
        const sink = new CollectingWritable()
        await csvToXlsx(csv, sink, { encoding })
        assert.deepEqual(await rowValues(sink.bytes), [['k', 'v'], [1, text]], encoding)
        const upper = new CollectingWritable()
        await csvToXlsx(csv, upper, { encoding: encoding.toUpperCase() as 'utf8' })
        assert.deepEqual(await rowValues(upper.bytes), [['k', 'v'], [1, text]], encoding)
    }
})

test('csvToXlsx and the reader refuse a label that is not a text encoding', async () => {
    const sink = new CollectingWritable()
    await assert.rejects(csvToXlsx(Buffer.from('a\n'), sink, { encoding: 'iso-2022-jp' as 'utf8' }), { code: 'BAD_OPTION' })
    await assert.rejects(valuesOf(Buffer.from('<table><tr><td>a</table>'), undefined, { encoding: 'x-user-defined' }), TypeError)
})
