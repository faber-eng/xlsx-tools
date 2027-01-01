import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { ImageHeaderError, ImageHeaderParser, readImageHeader } from '../src/image-header'
import { buildGif, buildJpeg, buildPng, jpegSegment } from './support/build-image'
import { assertWithin, startClock } from './support/cpu-time'

const ITERATIONS = Number(process.env.IMAGE_FUZZ_ITERATIONS ?? 50000)
const SEED = Number(process.env.IMAGE_FUZZ_SEED ?? 0x1ace)

class Prng {
    constructor(private state: number) {}

    next(): number {
        this.state = (this.state + 0x6d2b79f5) >>> 0
        let t = this.state
        t = Math.imul(t ^ (t >>> 15), t | 1)
        t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
        return ((t ^ (t >>> 14)) >>> 0) / 4294967296
    }

    below(limit: number): number {
        return limit <= 0 ? 0 : Math.floor(this.next() * limit)
    }
}

type Verdict = string

function verdict(run: () => unknown): Verdict {
    try {
        return JSON.stringify(run())
    } catch (error) {
        if (!(error instanceof ImageHeaderError)) throw error
        return `${error.code}:${error.message}`
    }
}

function chunked(bytes: Uint8Array, random: Prng): Verdict {
    return verdict(() => {
        const parser = new ImageHeaderParser()
        let offset = 0
        while (offset < bytes.length) {
            const size = random.below(4) === 0 ? 1 : 1 + random.below(40)
            parser.push(bytes.subarray(offset, offset + size))
            offset += size
        }
        return parser.finish()
    })
}

const SPECIAL = [0x00, 0x01, 0x02, 0xff, 0xfe, 0x80, 0x7f, 0xc0, 0xc2, 0xc3, 0xda, 0xd9, 0xd8, 0x0d, 0x0a]

function mutate(seed: Uint8Array, random: Prng): Uint8Array {
    let bytes = Uint8Array.from(seed)
    const edits = 1 + random.below(4)
    for (let edit = 0; edit < edits; edit++) {
        const kind = random.below(6)
        const position = random.below(bytes.length)
        if (kind === 0) bytes[position] ^= 1 << random.below(8)
        else if (kind === 1) bytes[position] = SPECIAL[random.below(SPECIAL.length)]
        else if (kind === 2) bytes[position] = random.below(256)
        else if (kind === 3) bytes = bytes.subarray(0, position)
        else if (kind === 4) {
            const insert = Uint8Array.from({ length: 1 + random.below(8) }, () => random.below(256))
            const next = new Uint8Array(bytes.length + insert.length)
            next.set(bytes.subarray(0, position))
            next.set(insert, position)
            next.set(bytes.subarray(position), position + insert.length)
            bytes = next
        } else {
            const next = new Uint8Array(bytes.length - 1)
            next.set(bytes.subarray(0, position))
            next.set(bytes.subarray(position + 1), position)
            bytes = next
        }
        if (bytes.length === 0) return bytes
    }
    return bytes
}

test(`image header fuzz: ${ITERATIONS} mutants (seed ${SEED}) give one verdict for every chunk split`, () => {
    const seeds = [buildPng(5, 4), buildPng(300, 200), buildJpeg(640, 480), buildJpeg(8, 8, 0xc2), buildGif(10, 20), buildGif(3, 3, '87a')]
    const random = new Prng(SEED)
    const counts = new Map<string, number>()
    const started = Date.now()
    for (let iteration = 0; iteration < ITERATIONS; iteration++) {
        const mutant = mutate(seeds[iteration % seeds.length], random)
        const expected = verdict(() => readImageHeader(mutant))
        assert.equal(chunked(mutant, random), expected, `mutant ${iteration}`)
        assert.equal(chunked(mutant, random), expected, `mutant ${iteration} second split`)
        const key = expected.startsWith('{') ? 'info' : expected.split(':')[0]
        counts.set(key, (counts.get(key) ?? 0) + 1)
    }
    assert.ok((counts.get('info') ?? 0) > 0)
    assert.ok((counts.get('BAD_IMAGE') ?? 0) > 0)
    console.log(`image fuzz: ${ITERATIONS} mutants in ${Date.now() - started} ms`, Object.fromEntries(counts))
})

test('image header: 16 MiB of JPEG APPn segments parse in linear time', () => {
    const segment = jpegSegment(0xe1, new Array(65533).fill(0x41))
    const frame = buildJpeg(20, 10).subarray(2)
    const total = 16 * 1024 * 1024
    const bytes = new Uint8Array(total + frame.length + 2)
    bytes[0] = 0xff
    bytes[1] = 0xd8
    let offset = 2
    while (offset + segment.length <= total) {
        bytes.set(segment, offset)
        offset += segment.length
    }
    bytes.set(frame, offset)
    const filled = bytes.subarray(0, offset + frame.length)
    const clock = startClock()
    assert.deepEqual(readImageHeader(filled), { type: 'jpeg', width: 20, height: 10 })
    const parser = new ImageHeaderParser()
    for (let position = 0; position < filled.length; position += 4096) parser.push(filled.subarray(position, position + 4096))
    assert.equal(parser.finish().width, 20)
    assertWithin(clock(), 1000)
})
