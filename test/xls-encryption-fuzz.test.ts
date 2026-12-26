import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { openWorkbook } from '../index'
import { XlsxReadError } from '../src/xlsx-read-error'
import { biffRecord, buildCfb, cell, sstRecords, XlsSpec } from './support/build-xls'
import { buildEncryptedXls, EncryptedXls, encryptStream } from './support/build-encrypted-xls'
import { collectGarbage } from './support/runtime'

const ITERATIONS = Number(process.env.XLS_ENCRYPTION_FUZZ_ITERATIONS ?? 2000)
const SEED = Number(process.env.XLS_ENCRYPTION_FUZZ_SEED ?? 0x0f11e)
const MUTANT_PROCESSOR_LIMIT_MS = 2000
const HEAP_GROWTH_LIMIT = 64 * 1024 * 1024
const SHOWN_FAILURES = 5
const IDS = [6, 10, 47, 60, 133, 225, 252, 312, 404, 405, 406, 515, 516, 519, 2057]
const LENGTHS = [0, 1, 3, 4, 5, 6, 8, 1023, 1024, 1025, 8224, 8225, 0xffff]
const WORDS = [0, 1, 2, 3, 4, 16, 17, 20, 40, 128, 136, 1024, 1025, 0x6801, 0x8004, 0x660e, 0x7fffffff, 0xffffffff]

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

    pick<T>(items: readonly T[]): T {
        return items[this.below(items.length)]
    }
}

function seedSpec(rows: number): XlsSpec {
    const records: Buffer[] = []
    for (let row = 0; row < rows; row++) records.push(cell.number(row, 0, row * 1.5), cell.labelSst(row, 1, row % 4), cell.label(row, 2, `text ${row}`))
    records.push(...cell.stringResult('computed', [3]), biffRecord(404, Buffer.alloc(9)))
    return {
        sheets: [{ name: 'One', records }, { name: 'Two', records: [cell.label(0, 0, 'two'), cell.number(1, 1, 2)] }],
        sst: sstRecords(['alpha', 'beta \u00fc', 'gamma '.repeat(40), 'delta'], { maxRecordBytes: 64 }),
        extraGlobals: [biffRecord(225, Buffer.alloc(2))]
    }
}

function splitRecords(stream: Buffer): Buffer[] {
    const pieces: Buffer[] = []
    let position = 0
    while (position + 4 <= stream.length) {
        const end = Math.min(stream.length, position + 4 + stream.readUInt16LE(position + 2))
        pieces.push(Buffer.from(stream.subarray(position, end)))
        position = end
    }
    return pieces
}

function mutateBytes(data: Buffer, rng: Prng): Buffer {
    let result = Buffer.from(data)
    for (let change = 1 + rng.below(6); change > 0 && result.length > 4; change--) {
        const at = rng.below(result.length)
        switch (rng.below(5)) {
            case 0: result[at] ^= 1 << rng.below(8); break
            case 1: result[at] = rng.below(256); break
            case 2: result.writeUInt32LE(rng.pick(WORDS), Math.min(at, result.length - 4)); break
            case 3: result = result.subarray(0, at); break
            default: result = Buffer.concat([result.subarray(0, at), result.subarray(rng.below(result.length)), result.subarray(at)]).subarray(0, 100000)
        }
    }
    return result
}

function mutateRecords(stream: Buffer, rng: Prng): Buffer {
    const pieces = splitRecords(stream)
    for (let step = 1 + rng.below(4); step > 0 && pieces.length > 1; step--) {
        const index = rng.below(rng.below(2) === 0 ? Math.min(12, pieces.length) : pieces.length)
        const piece = pieces[index]
        switch (rng.below(6)) {
            case 0: piece.writeUInt16LE(rng.pick(IDS), 0); break
            case 1: piece.writeUInt16LE(rng.pick(LENGTHS), 2); break
            case 2: pieces.splice(index, 0, Buffer.from(piece)); break
            case 3: pieces.splice(index, 1); break
            case 4: pieces.splice(index, 0, ...pieces.splice(rng.below(pieces.length), 1)); break
            default: if (piece.length > 4) piece[4 + rng.below(piece.length - 4)] = rng.below(256)
        }
    }
    return Buffer.concat(pieces)
}

function withFilePass(stream: Buffer, body: Buffer): Buffer {
    const pieces = splitRecords(stream)
    pieces[1] = biffRecord(47, body.subarray(0, 8224))
    return Buffer.concat(pieces)
}

function mutate(seed: EncryptedXls, rng: Prng): { kind: string, bytes: Buffer } {
    const roll = rng.below(10)
    const wrap = (stream: Buffer): Buffer => buildCfb([{ name: 'Workbook', data: stream }])
    if (roll < 3) return { kind: 'filepass', bytes: wrap(withFilePass(seed.stream, mutateBytes(seed.filePass, rng))) }
    if (roll < 5) return { kind: 'stream bytes', bytes: wrap(mutateBytes(seed.stream, rng)) }
    if (roll < 7) return { kind: 'stream records', bytes: wrap(mutateRecords(seed.stream, rng)) }
    if (roll < 9) return { kind: 'plain records', bytes: wrap(encryptStream(mutateRecords(seed.plain, rng), seed.blockKey, seed.encryptedFrom)) }
    return { kind: 'file bytes', bytes: mutateBytes(seed.file, rng) }
}

const codes = new Map<string, number>()

function count(error: unknown): void {
    if (!(error instanceof XlsxReadError)) throw error
    codes.set(error.code, (codes.get(error.code) ?? 0) + 1)
}

async function exercise(bytes: Buffer, password: string | undefined): Promise<void> {
    try {
        const workbook = await openWorkbook(bytes, { password })
        try {
            for (let sheet = 0; sheet < workbook.sheets.length; sheet++) {
                try {
                    for await (const _row of workbook.rows(sheet)) {}
                } catch (error) {
                    count(error)
                }
            }
            codes.set('OK', (codes.get('OK') ?? 0) + 1)
        } finally {
            await workbook.close()
        }
    } catch (error) {
        count(error)
    }
}

function dump(iteration: number, bytes: Buffer): void {
    const directory = process.env.XLS_ENCRYPTION_FUZZ_DUMP
    if (!directory) return
    fs.mkdirSync(directory, { recursive: true })
    fs.writeFileSync(path.join(directory, `mutant-${SEED}-${iteration}.xls`), bytes)
}

test(`mutated .xls files with a password end in XlsxReadError or a read (${ITERATIONS} mutants, seed ${SEED})`, { timeout: 7200000 }, async () => {
    const seeds = [
        buildEncryptedXls(seedSpec(80), 'secret', { kind: 'rc4' }),
        buildEncryptedXls(seedSpec(80), 'secret', { kind: 'cryptoapi', keyBits: 128 }),
        buildEncryptedXls(seedSpec(30), 'secret', { kind: 'cryptoapi', keyBits: 40 }),
        buildEncryptedXls(seedSpec(30), 'VelvetSweatshop', { kind: 'rc4' })
    ]
    for (const seed of seeds) await exercise(seed.file, 'secret')
    assert.deepEqual([...codes], [['OK', seeds.length]])
    collectGarbage()
    const baseline = process.memoryUsage().heapUsed
    const rng = new Prng(SEED)
    const failures: string[] = []
    let failed = 0
    let slowest = 0
    let largest = 0
    for (let iteration = 0; iteration < ITERATIONS; iteration++) {
        const seed = rng.pick(seeds)
        const mutant = mutate(seed, rng)
        const password = rng.pick(['secret', 'secret', 'secret', 'secret', 'wrong', undefined])
        const started = process.cpuUsage()
        try {
            await exercise(mutant.bytes, password)
            const used = process.cpuUsage(started)
            const milliseconds = Math.round((used.user + used.system) / 1000)
            slowest = Math.max(slowest, milliseconds)
            assert.ok(milliseconds < MUTANT_PROCESSOR_LIMIT_MS, `${milliseconds} ms of processor time`)
            if (iteration % 100 === 99) collectGarbage()
            let growth = process.memoryUsage().heapUsed - baseline
            if (growth >= HEAP_GROWTH_LIMIT) {
                collectGarbage()
                growth = process.memoryUsage().heapUsed - baseline
            }
            largest = Math.max(largest, growth)
            assert.ok(growth < HEAP_GROWTH_LIMIT, `${growth} bytes of heap growth`)
        } catch (error) {
            failed++
            dump(iteration, mutant.bytes)
            if (failures.length < SHOWN_FAILURES) failures.push(`mutant ${iteration} (${mutant.kind}): ${(error as Error).stack?.substring(0, 1200)}`)
        }
    }
    if (process.env.XLS_ENCRYPTION_FUZZ_REPORT) console.log(JSON.stringify({ seed: SEED, mutants: ITERATIONS, failures: failed, slowest, largest, codes: Object.fromEntries(codes) }))
    assert.equal(failed, 0, `${failed} of ${ITERATIONS} mutants failed\n${failures.join('\n')}`)
    for (const code of ['OK', 'BAD_XLS', 'UNSUPPORTED', 'WRONG_PASSWORD', 'ENCRYPTED']) assert.ok(codes.has(code), `no mutant ended with ${code}`)
})
