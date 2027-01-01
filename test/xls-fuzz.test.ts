import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { Writable } from 'stream'
import { openWorkbook, xlsToXlsx, XlsxReadError } from '../index'
import { buildCfb, buildXls, cell, cfbLayout, encodeRk, sstRecords } from './support/build-xls'
import type { CfbOptions, XlsSpec } from './support/build-xls'
import { collectGarbage } from './support/runtime'
import { assertWithin, startClock, type Elapsed } from './support/cpu-time'

const fixtures = path.join(__dirname, 'fixtures', 'read')
const ITERATIONS = Number(process.env.XLS_FUZZ_ITERATIONS ?? 2000)
const SEED = Number(process.env.XLS_FUZZ_SEED ?? 0x5eed1234)
const MUTANT_TIME_LIMIT_MS = 2000
const HEAP_GROWTH_LIMIT = 64 * 1024 * 1024
const SPECIAL_VALUES = [0, 1, 0xffffffff, 0xfffffffe, 0xfffffffd, 0xfffffffc, 0x7fffffff, 0x80000000, 0x00010000, 0x10000000, 0xffff, 0x1fff, 0x2020]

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

interface Seed {
    name: string
    file: Buffer
    stream?: Buffer
    cfbOptions: CfbOptions
}

function readWorkbookStream(file: Buffer): Buffer | undefined {
    const layout = cfbLayout(file)
    const fat: number[] = []
    for (const fatSector of layout.fatSectors) {
        for (let index = 0; index < layout.sectorSize / 4; index++) fat.push(file.readUInt32LE((fatSector + 1) * layout.sectorSize + index * 4))
    }
    const chain = (start: number): Buffer => {
        const parts: Buffer[] = []
        for (let sector = start; sector < 0xfffffff0 && parts.length < 100000; sector = fat[sector]) {
            parts.push(file.subarray((sector + 1) * layout.sectorSize, (sector + 2) * layout.sectorSize))
        }
        return Buffer.concat(parts)
    }
    const directory = chain(layout.directoryStart)
    for (let offset = 0; offset + 128 <= directory.length; offset += 128) {
        const nameLength = directory.readUInt16LE(offset + 64)
        const name = directory.subarray(offset, offset + Math.max(0, nameLength - 2)).toString('utf16le')
        if (name !== 'Workbook' && name !== 'Book') continue
        const size = directory.readUInt32LE(offset + 120)
        if (size < 4096) return undefined
        return chain(directory.readUInt32LE(offset + 116)).subarray(0, size)
    }
    return undefined
}

function fromSpec(name: string, spec: XlsSpec, cfbOptions: CfbOptions = {}): Seed {
    const file = buildXls(spec, cfbOptions)
    return { name, file, stream: readWorkbookStream(file), cfbOptions }
}

function numberRows(count: number): Buffer[] {
    const records: Buffer[] = []
    for (let row = 0; row < count; row++) records.push(cell.number(row, 0, row * 1.5), cell.labelSst(row, 1, row % 6))
    return records
}

/** The sort window drops its closed rows only after 1,024 of them, so a sheet with some hundred rows does not reach that code. */
function movingWindow(count: number): Buffer[] {
    const records: Buffer[] = []
    for (let row = 0; row < count; row++) {
        records.push(cell.number(row, 0, row))
        if (row % 100 === 99) records.push(cell.label(row - Math.min(row, 1000), 1, 'late'))
    }
    return records
}

function buildSeeds(): Seed[] {
    const seeds: Seed[] = []
    for (const name of ['excel.xls', 'excel-1904.xls', 'excel-password.xls', 'sheetjs.xls']) {
        const file = fs.readFileSync(path.join(fixtures, name))
        seeds.push({ name, file, stream: readWorkbookStream(file), cfbOptions: {} })
    }
    const strings = ['alpha', 'beta gamma delta epsilon', 'zeta', 'eta theta iota kappa lambda mu', { text: 'unicode üïö text', high: true }, { text: 'rich', runs: 2, ext: 6 }]
    seeds.push(fromSpec('sst-continue', {
        sheets: [{ name: 'Data', records: numberRows(40) }],
        sst: sstRecords(strings, { maxRecordBytes: 24, splitInHeader: 2 })
    }))
    seeds.push(fromSpec('mulrk', {
        sheets: [{ name: 'Data', records: [
            cell.mulRk(0, 0, [{ rk: encodeRk(1) as number }, { rk: encodeRk(2.5) as number, xf: 1 }, { rk: encodeRk(-7) as number }]),
            cell.mulBlank(1, 0, 3), cell.number(1, 4, 3.25, 1), cell.boolErr(2, 0, 1, false), cell.boolErr(2, 1, 15, true), cell.label(2, 2, 'lbl')
        ] }],
        xfFormats: [0, 14]
    }))
    seeds.push(fromSpec('formula-string', {
        sheets: [{ name: 'Data', records: [
            cell.formulaNumber(0, 0, 4.5), cell.formulaSpecial(0, 1, 0), ...cell.stringResult('computed text', [4, 9]),
            cell.formulaSpecial(1, 0, 1, 1), cell.formulaSpecial(1, 1, 2, 7), cell.formulaSpecial(1, 2, 3), cell.row(1), cell.dbcell()
        ] }]
    }))
    seeds.push(fromSpec('multi-sheet', {
        sheets: [
            { name: 'One', records: numberRows(30) },
            { name: 'Hidden', state: 1, records: [cell.label(0, 0, 'h')] },
            { name: 'Chart', dt: 1, records: [] },
            { name: 'Two', records: [cell.label(0, 0, 'two'), cell.number(5, 3, 9)] }
        ],
        sst: sstRecords(strings)
    }))
    seeds.push(fromSpec('minifat', {
        sheets: [{ name: 'Data', records: [cell.label(0, 0, 'small'), cell.number(1, 0, 2), cell.number(2, 0, 3)] }]
    }, { minimumStreamSize: 0 }))
    seeds.push(fromSpec('v4-sectors', {
        sheets: [{ name: 'Data', records: numberRows(300) }],
        sst: sstRecords(strings)
    }, { version: 4 }))
    seeds.push(fromSpec('moving-window', { sheets: [{ name: 'Data', records: movingWindow(2500) }] }))
    return seeds
}

function truncate(file: Buffer, rng: Prng): Buffer {
    return file.subarray(0, rng.below(file.length + 1))
}

function flipBytes(file: Buffer, rng: Prng): Buffer {
    const copy = Buffer.from(file)
    const count = 1 + rng.below(16)
    for (let index = 0; index < count; index++) copy[rng.below(copy.length)] = rng.below(256)
    return copy
}

function randomField(rng: Prng): number {
    const roll = rng.below(4)
    if (roll === 0) return rng.pick(SPECIAL_VALUES)
    if (roll === 1) return rng.below(64)
    if (roll === 2) return rng.below(0x100000)
    return ((rng.below(0x10000) << 16) | rng.below(0x10000)) >>> 0
}

function writeField(file: Buffer, offset: number, value: number): void {
    if (offset >= 0 && offset + 4 <= file.length) file.writeUInt32LE(value >>> 0, offset)
}

function mutateCfbFields(file: Buffer, rng: Prng): Buffer {
    const copy = Buffer.from(file)
    if (copy.length < 512) return copy
    const sectorSize = 1 << Math.min(Math.max(copy.readUInt16LE(30), 7), 16)
    const layout = cfbLayout(file)
    const count = 1 + rng.below(4)
    for (let index = 0; index < count; index++) {
        const target = rng.below(5)
        if (target === 0) {
            writeField(copy, rng.below(128) * 4, randomField(rng))
        } else if (target === 1 && layout.fatSectors.length > 0) {
            const fatSector = rng.pick(layout.fatSectors)
            const entry = rng.below(sectorSize / 4)
            const value = rng.below(3) === 0 ? entry : rng.below(3) === 0 ? entry + 1 : randomField(rng)
            writeField(copy, (fatSector + 1) * sectorSize + entry * 4, value)
        } else if (target === 2) {
            const entryOffset = (layout.directoryStart + 1) * sectorSize + rng.below(Math.max(1, sectorSize / 128)) * 128
            const field = rng.pick([64, 66, 68, 72, 76, 116, 120, 124, 80, 96])
            const value = rng.below(4) === 0 ? rng.below(8) : randomField(rng)
            writeField(copy, entryOffset + field, value)
        } else if (target === 3) {
            writeField(copy, 76 + rng.below(109) * 4, randomField(rng))
        } else {
            const fields = [28, 30, 32, 44, 48, 56, 60, 64, 68, 72]
            writeField(copy, rng.pick(fields), rng.below(2) === 0 ? rng.pick(SPECIAL_VALUES) : rng.below(16))
        }
    }
    return copy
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

function mutateRecords(stream: Buffer, rng: Prng): Buffer {
    const pieces = splitRecords(stream)
    if (pieces.length === 0) return stream
    const count = 1 + rng.below(4)
    for (let step = 0; step < count; step++) {
        const index = rng.below(pieces.length)
        const piece = pieces[index]
        const operation = rng.below(7)
        if (operation === 0) {
            piece.writeUInt16LE(rng.pick([0, 1, 2, 3, 0xffff, 0x2020, 0x2021, 0x1fff, rng.below(0x10000)]), 2)
        } else if (operation === 1) {
            pieces.splice(index, 0, Buffer.from(piece))
        } else if (operation === 2) {
            const other = rng.below(pieces.length)
            pieces[index] = pieces[other]
            pieces[other] = piece
        } else if (operation === 3) {
            pieces.splice(index, 1)
        } else if (operation === 4) {
            if (piece.length > 4) piece[4 + rng.below(Math.min(piece.length - 4, 12))] = rng.pick([0, 1, 8, 4, 0xff, 0x0c, rng.below(256)])
        } else if (operation === 5) {
            if (piece.length >= 6) piece.writeUInt16LE(rng.pick([0, 1, 0xffff, 0x7fff, 0x8000, rng.below(0x10000)]), 4)
        } else if (piece.length >= 8) {
            piece.writeUInt32LE(rng.pick(SPECIAL_VALUES) >>> 0, 4 + rng.below(piece.length - 7))
        }
    }
    return Buffer.concat(pieces)
}

function mutate(seed: Seed, rng: Prng): { kind: string, bytes: Buffer } {
    const roll = rng.below(10)
    if (roll < 2) return { kind: 'truncate', bytes: truncate(seed.file, rng) }
    if (roll < 4) return { kind: 'flip', bytes: flipBytes(seed.file, rng) }
    if (roll < 7 || seed.stream === undefined) return { kind: 'cfb-fields', bytes: mutateCfbFields(seed.file, rng) }
    const rebuilt = buildCfb([{ name: 'Workbook', data: mutateRecords(seed.stream, rng) }], seed.cfbOptions)
    return roll === 9 ? { kind: 'records+cfb', bytes: mutateCfbFields(rebuilt, rng) } : { kind: 'records', bytes: rebuilt }
}

class DiscardingWritable extends Writable {
    _write(_chunk: Buffer, _encoding: BufferEncoding, callback: (error?: Error | null) => void): void {
        callback()
    }
}

function expectOnlyReadError(error: unknown, label: string): void {
    assert.ok(error instanceof XlsxReadError, `${label}: expected XlsxReadError, got ${(error as Error)?.stack ?? error}`)
}

interface ExerciseTimes {
    read: Elapsed
    conversion: Elapsed
}

async function exercise(bytes: Buffer, label: string): Promise<ExerciseTimes> {
    const clock = startClock()
    try {
        const workbook = await openWorkbook(bytes)
        try {
            for (let sheet = 0; sheet < workbook.sheets.length; sheet++) {
                try {
                    for await (const _row of workbook.rows(sheet)) {}
                } catch (error) {
                    expectOnlyReadError(error, label)
                }
            }
        } finally {
            await workbook.close()
        }
    } catch (error) {
        expectOnlyReadError(error, label)
    }
    const read = clock()
    const converting = startClock()
    try {
        await xlsToXlsx(bytes, new DiscardingWritable(), { sheet: 0 })
    } catch (error) {
        expectOnlyReadError(error, label)
    }
    return { read, conversion: converting() }
}

function dumpMutant(iteration: number, bytes: Buffer): void {
    const directory = process.env.XLS_FUZZ_DUMP
    if (!directory) return
    fs.mkdirSync(directory, { recursive: true })
    fs.writeFileSync(path.join(directory, `mutant-${SEED}-${iteration}.xls`), bytes)
}

test(`mutated .xls files end in XlsxReadError or a clean read (${ITERATIONS} mutants, seed ${SEED})`, { timeout: 900000 }, async () => {
    const seeds = buildSeeds()
    for (const seed of seeds) await exercise(seed.file, `seed ${seed.name}`)
    collectGarbage()
    const baseline = process.memoryUsage().heapUsed
    const rng = new Prng(SEED)
    let peak = 0
    for (let iteration = 0; iteration < ITERATIONS; iteration++) {
        const seed = rng.pick(seeds)
        const mutant = mutate(seed, rng)
        const label = `mutant ${iteration} (${seed.name}, ${mutant.kind})`
        let times: ExerciseTimes
        try {
            times = await exercise(mutant.bytes, label)
        } catch (error) {
            dumpMutant(iteration, mutant.bytes)
            throw error
        }
        if (times.read.milliseconds >= MUTANT_TIME_LIMIT_MS || times.conversion.milliseconds >= MUTANT_TIME_LIMIT_MS) dumpMutant(iteration, mutant.bytes)
        assertWithin(times.read, MUTANT_TIME_LIMIT_MS, `${label}: the read`)
        assertWithin(times.conversion, MUTANT_TIME_LIMIT_MS, `${label}: the conversion`)
        if (iteration % 100 === 99) collectGarbage()
        let growth = process.memoryUsage().heapUsed - baseline
        if (growth >= HEAP_GROWTH_LIMIT) {
            collectGarbage()
            growth = process.memoryUsage().heapUsed - baseline
        }
        peak = Math.max(peak, growth)
        if (growth >= HEAP_GROWTH_LIMIT) dumpMutant(iteration, mutant.bytes)
        assert.ok(growth < HEAP_GROWTH_LIMIT, `${label}: heap grew by ${Math.round(growth / 1048576)} MB`)
    }
    if (process.env.XLS_FUZZ_REPORT) console.log(`peak heap growth ${(peak / 1048576).toFixed(1)} MB`)
})

const regressionDirectory = path.join(fixtures, '..', 'xls-fuzz')

test('saved fuzz mutants end in XlsxReadError or a clean read', async () => {
    for (const name of fs.readdirSync(regressionDirectory)) {
        await exercise(fs.readFileSync(path.join(regressionDirectory, name)), name)
    }
})

test('xlsToXlsx rejects a sheet name that .xlsx cannot hold with BAD_XLS', async () => {
    const bytes = fs.readFileSync(path.join(regressionDirectory, 'empty-sheet-name.xls'))
    await assert.rejects(xlsToXlsx(bytes, new DiscardingWritable()), { name: 'XlsxReadError', code: 'BAD_XLS' })
    await xlsToXlsx(bytes, new DiscardingWritable(), { sheetName: 'Renamed' })
})
