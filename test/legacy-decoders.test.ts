import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { createLegacyDecoder, decodeLegacy, LegacyEncoding, Utf8Sink } from '../src/legacy-decoders'
import { isBun } from './support/runtime'

interface Vector {
    encoding: string
    hex: string
    codePoints: number[]
    note?: string
}

const vectors: Vector[] = JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures', 'encodings', 'vectors.json'), 'utf8'))
const ENCODINGS: LegacyEncoding[] = ['shift_jis', 'euc-jp', 'gb18030', 'big5', 'euc-kr', 'windows-1250', 'windows-1251', 'windows-1252']

function decoderName(encoding: string): LegacyEncoding {
    return (encoding === 'gbk' ? 'gb18030' : encoding) as LegacyEncoding
}

function codePointsOf(text: string): number[] {
    const result: number[] = []
    for (const character of text) result.push(character.codePointAt(0) as number)
    return result
}

function decodeBytes(encoding: LegacyEncoding, bytes: Uint8Array, cuts: number[]): Uint8Array {
    const decoder = createLegacyDecoder(encoding)
    const out = new Utf8Sink(16)
    let start = 0
    for (let index = 0; index < cuts.length; index++) {
        decoder.decode(bytes.subarray(start, cuts[index]), out)
        start = cuts[index]
    }
    decoder.decode(bytes.subarray(start), out)
    decoder.finish(out)
    return out.bytes.slice(0, out.length)
}

function seeded(seed: number): () => number {
    let state = seed >>> 0
    return () => {
        state = (state + 0x6d2b79f5) >>> 0
        let t = state
        t = Math.imul(t ^ (t >>> 15), t | 1)
        t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
        return ((t ^ (t >>> 14)) >>> 0) / 4294967296
    }
}

test('the vector file has about 2,000 vectors', () => {
    assert.ok(vectors.length >= 2000)
})

test('vectors from the WHATWG rules and from Bun', () => {
    for (let index = 0; index < vectors.length; index++) {
        const vector = vectors[index]
        const bytes = Uint8Array.from(Buffer.from(vector.hex, 'hex'))
        const actual = codePointsOf(decodeLegacy(decoderName(vector.encoding), bytes))
        assert.deepEqual(actual, vector.codePoints, `${vector.encoding} ${vector.hex} ${vector.note ?? ''}`)
    }
})

test('a lone lead byte at the end gives exactly one replacement character', () => {
    const cases: [LegacyEncoding, string][] = [
        ['shift_jis', '4181'], ['euc-jp', '418f'], ['euc-kr', '4181'], ['big5', '4181'], ['gb18030', '4181'], ['gb18030', '418130'], ['gb18030', '41813081']
    ]
    for (let index = 0; index < cases.length; index++) {
        const bytes = Uint8Array.from(Buffer.from(cases[index][1], 'hex'))
        assert.equal(decodeLegacy(cases[index][0], bytes), 'A�', cases[index][0] + ' ' + cases[index][1])
    }
})

test('an index read outside the table gives U+FFFD', () => {
    assert.equal(decodeLegacy('shift_jis', Uint8Array.from([0xfc, 0xfc])), '�')
    assert.equal(decodeLegacy('euc-kr', Uint8Array.from([0xfe, 0xfe])), '�')
    assert.equal(decodeLegacy('euc-jp', Uint8Array.from([0xfe, 0xfe])), '�')
})

test('GB18030 pointers outside the ranges give U+FFFD', () => {
    assert.equal(decodeLegacy('gb18030', Uint8Array.from([0x84, 0x31, 0xa5, 0x30])), '�')
    assert.equal(decodeLegacy('gb18030', Uint8Array.from([0xfe, 0x39, 0xfe, 0x39])), '�')
    assert.equal(decodeLegacy('gb18030', Uint8Array.from([0xe3, 0x32, 0x9a, 0x35])), '\u{10ffff}')
})

test('split invariance: random splits give the whole decode', () => {
    const next = seeded(7)
    for (let encodingIndex = 0; encodingIndex < ENCODINGS.length; encodingIndex++) {
        const encoding = ENCODINGS[encodingIndex]
        const parts: Buffer[] = []
        for (let index = 0; index < vectors.length; index++) {
            if (decoderName(vectors[index].encoding) === encoding) parts.push(Buffer.from(vectors[index].hex, 'hex'))
        }
        const corpus = new Uint8Array(Buffer.concat(parts))
        const whole = decodeBytes(encoding, corpus, [])
        for (let round = 0; round < 60; round++) {
            const cuts: number[] = []
            let at = 0
            while (at < corpus.length) {
                at += Math.floor(next() * (round < 20 ? 3 : 40))
                if (at < corpus.length) cuts.push(at)
            }
            assert.deepEqual(decodeBytes(encoding, corpus, cuts), whole, `${encoding} round ${round}`)
        }
        const everyByte: number[] = []
        for (let at = 1; at < corpus.length; at++) everyByte.push(at)
        assert.deepEqual(decodeBytes(encoding, corpus, everyByte), whole, `${encoding} one byte at a time`)
    }
})

test('the output is at most 3 times the input plus 3 bytes', () => {
    const next = seeded(11)
    for (let encodingIndex = 0; encodingIndex < ENCODINGS.length; encodingIndex++) {
        for (let round = 0; round < 200; round++) {
            const bytes = new Uint8Array(1 + Math.floor(next() * 300))
            for (let index = 0; index < bytes.length; index++) bytes[index] = next() < 0.5 ? 0x80 + Math.floor(next() * 0x80) : Math.floor(next() * 256)
            const output = decodeBytes(ENCODINGS[encodingIndex], bytes, [Math.floor(bytes.length / 2)])
            assert.ok(output.length <= bytes.length * 3 + 3, `${ENCODINGS[encodingIndex]} ${output.length} for ${bytes.length}`)
        }
        const invalid = new Uint8Array(1000).fill(0xff)
        assert.ok(decodeBytes(ENCODINGS[encodingIndex], invalid, []).length <= 3003)
    }
})

test('the output is valid UTF-8', () => {
    const next = seeded(13)
    for (let encodingIndex = 0; encodingIndex < ENCODINGS.length; encodingIndex++) {
        const bytes = new Uint8Array(20000)
        for (let index = 0; index < bytes.length; index++) bytes[index] = next() < 0.3 ? 0x30 + Math.floor(next() * 10) : Math.floor(next() * 256)
        const output = decodeBytes(ENCODINGS[encodingIndex], bytes, [])
        const text = new TextDecoder('utf-8', { fatal: true }).decode(output)
        assert.deepEqual(new Uint8Array(Buffer.from(text, 'utf8')), output)
    }
})

const oracleReason = 'Node ICU decoders are not WHATWG for shift_jis, euc-jp, euc-kr, big5'

test('oracle: all one-byte and two-byte inputs equal the Bun TextDecoder', { skip: !isBun && oracleReason }, () => {
    const labels = ['shift_jis', 'euc-jp', 'gbk', 'gb18030', 'big5', 'euc-kr', 'windows-1250', 'windows-1251', 'windows-1252']
    for (let labelIndex = 0; labelIndex < labels.length; labelIndex++) {
        const label = labels[labelIndex]
        const reference = new TextDecoder(label)
        const encoding = decoderName(label)
        const check = (bytes: number[]) => {
            const input = Uint8Array.from(bytes)
            assert.equal(decodeLegacy(encoding, input), reference.decode(input), `${label} ${Buffer.from(input).toString('hex')}`)
        }
        for (let first = 0; first < 256; first++) check([first])
        for (let first = 0x80; first < 256; first++) for (let second = 0; second < 256; second++) check([first, second])
        if (label === 'euc-jp') {
            for (let second = 0xa0; second < 256; second++) for (let third = 0xa0; third < 256; third++) check([0x8f, second, third])
        }
        if (label === 'gbk' || label === 'gb18030') {
            const leads = [0x81, 0x82, 0x83, 0x84, 0x85, 0x8f, 0x90, 0x91, 0xe3, 0xe4, 0xfd, 0xfe]
            for (let index = 0; index < leads.length; index++) {
                for (let second = 0x30; second < 0x3a; second++) {
                    for (let third = 0x80; third < 256; third++) for (let fourth = 0x2f; fourth < 0x3b; fourth++) check([leads[index], second, third, fourth])
                }
            }
        }
    }
})

test('a write past the end of the output buffer fails and does not cut the text', () => {
    const sink = new Utf8Sink(4)
    sink.put(0x3042)
    sink.assertWithinBounds()
    sink.put(0x3042)
    assert.throws(() => sink.assertWithinBounds(), /larger than its reserve/)
    assert.throws(() => sink.toString(), /larger than its reserve/)
})
