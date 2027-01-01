import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { Writable } from 'stream'
import { openWorkbook, xlsToXlsx, XlsxReadError } from '../index'
import { collectGarbage } from './support/runtime'
import { assertWithin, startClock, type Elapsed } from './support/cpu-time'

const fixtures = path.join(__dirname, 'fixtures', 'read', 'text')
const ITERATIONS = Number(process.env.TEXT_FUZZ_ITERATIONS ?? 1500)
const SEED = Number(process.env.TEXT_FUZZ_SEED ?? 0x7e57f022)
const MUTANT_TIME_LIMIT_MS = 2000
const HEAP_GROWTH_LIMIT = 64 * 1024 * 1024

const INSERTIONS = [
    '<table>', '</table>', '<td colspan=999999 rowspan=999999>', '<tr>', '<!--', '<script>', '<style>', '<![CDATA[', '&#xD800;', '&#0;', '&amp',
    '<Row ss:Index="1048576">', '<Cell ss:Index="16384">', '<Worksheet ss:Name="x">', '<!DOCTYPE x [<!ENTITY a "b">]>', '\u0000',
    '<Table>', '</Table>', '<Data ss:Type="Number">', '<Row ss:Span="99999">', '<Cell ss:MergeAcross="99999">', '<td x:num="1e999" class=t>', '</td>',
    '<textarea>', '<![if x]>', '<?php ', '"', "'", '\t', '\r\n', '<br>', '<th colspan=0 rowspan=-1>', '<Style ss:ID="a" ss:Parent="a">',
    '<NumberFormat ss:Format="[h]:mm">', '<Visible>SheetHidden</Visible>',
    '<Cell ss:Formula="=R[-9999999]C+RC[20000]+R[', '<Cell ss:Formula="=SUM(R[1]C:R[2]C)" ss:ArrayRange="R[0]C:R[2]C">', ' ss:ArrayRange="R[-1]C"', ' ss:Formula="="',
    ' ss:Formula="=R[-1]C[-1]&quot;R1C1&apos;!RC:"', ' ss:Formula="=R[R[R[C[C[[[[$$$$"'
]
const CHARSET_LABELS = ['utf-8', 'windows-1252', 'latin1', 'utf-16', 'utf-16be', 'shift_jis', 'gbk', 'x-unknown', 'iso-8859-2', '']
const BYTE_ORDER_MARKS = [Buffer.from([0xff, 0xfe]), Buffer.from([0xfe, 0xff]), Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from([0xff, 0xfe, 0, 0]), Buffer.from([0, 0, 0xfe, 0xff])]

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
    bytes: Buffer
}

const FORMULA_SPREADSHEETML = '<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="F"><Table>'
    + '<Row><Cell><Data ss:Type="Number">1</Data></Cell><Cell ss:Formula="=RC[-1]*2"><Data ss:Type="Number">2</Data></Cell><Cell ss:Index="5" ss:Formula="=SUM(R[-1]C[-4]:R[1]C[-2])+R2C3+R[1]+C[-1]"><Data ss:Type="Number">3</Data></Cell></Row>'
    + '<Row><Cell ss:Formula="=&quot;R1C1&quot;&amp;&apos;My Sheet&apos;!R[-1]C&amp;LOG10(RC)"><Data ss:Type="String">R1C1x</Data></Cell><Cell ss:Formula="=R[-1]C" ss:ArrayRange="RC:R[1]C"/><Cell ss:MergeAcross="2" ss:Formula="=Sheet2!R[1]C[1]"/></Row>'
    + '</Table></Worksheet></Workbook>'

function buildSeeds(): Seed[] {
    const seeds: Seed[] = []
    const skip = ['.xlsx']
    const collect = (directory: string, prefix: string): void => {
        for (const name of fs.readdirSync(directory)) {
            const full = path.join(directory, name)
            if (fs.statSync(full).isDirectory()) {
                collect(full, `${prefix}${name}/`)
            } else if (!skip.includes(path.extname(name)) && !name.endsWith('.css') && fs.statSync(full).size < 100000) {
                seeds.push({ name: `${prefix}${name}`, bytes: fs.readFileSync(full) })
            }
        }
    }
    collect(fixtures, '')
    const big = fs.readFileSync(path.join(fixtures, 'excel-2003.xml'), 'utf8')
    const start = big.indexOf('<Worksheet ss:Name="Many">')
    const end = big.indexOf('</Worksheet>', start) + '</Worksheet>'.length
    seeds.push({ name: 'excel-2003-small.xml', bytes: Buffer.from(big.substring(0, start) + big.substring(end)) })
    seeds.push({ name: 'small-html', bytes: Buffer.from('<html><head><meta charset="utf-8"><style>.t{mso-number-format:"\\@"}</style></head><body><table><tr><td class=t>007<td x:num="5">5<tr><td colspan=2 rowspan=2>a<br>b</table><table><tr><td>&amp;&#65;&bogus;</td></tr></table></body></html>') })
    seeds.push({ name: 'formulas-spreadsheetml', bytes: Buffer.from(FORMULA_SPREADSHEETML) })
    seeds.push({ name: 'small-tsv', bytes: Buffer.from('a\tb\tc\n1\t"x\ty"\t2021-03-15\n\n007\tTRUE\t1.5\n') })
    return seeds
}

function truncate(file: Buffer, rng: Prng): Buffer {
    return file.subarray(0, rng.below(file.length + 1))
}

function flipBytes(file: Buffer, rng: Prng): Buffer {
    const copy = Buffer.from(file)
    if (copy.length === 0) return copy
    const count = 1 + rng.below(16)
    for (let index = 0; index < count; index++) copy[rng.below(copy.length)] = rng.below(256)
    return copy
}

function insertText(file: Buffer, rng: Prng): Buffer {
    const count = 1 + rng.below(4)
    let result = file
    for (let index = 0; index < count; index++) {
        const at = rng.below(result.length + 1)
        result = Buffer.concat([result.subarray(0, at), Buffer.from(rng.pick(INSERTIONS), 'utf8'), result.subarray(at)])
    }
    return result
}

function duplicateRange(file: Buffer, rng: Prng): Buffer {
    if (file.length === 0) return file
    const start = rng.below(file.length)
    const length = Math.min(file.length - start, 1 + rng.below(2000))
    const times = 1 + rng.below(20)
    const parts: Buffer[] = [file.subarray(0, start + length)]
    for (let index = 0; index < times; index++) parts.push(file.subarray(start, start + length))
    parts.push(file.subarray(start + length))
    return Buffer.concat(parts)
}

function insertHeaders(file: Buffer, rng: Prng): Buffer {
    if (rng.below(2) === 0) return Buffer.concat([rng.pick(BYTE_ORDER_MARKS), file])
    const meta = Buffer.from(`<meta charset="${rng.pick(CHARSET_LABELS)}">`)
    const at = rng.below(Math.min(file.length, 200) + 1)
    return Buffer.concat([file.subarray(0, at), meta, file.subarray(at)])
}

function mutate(seed: Seed, rng: Prng): { kind: string, bytes: Buffer } {
    const roll = rng.below(10)
    if (roll < 2) return { kind: 'truncate', bytes: truncate(seed.bytes, rng) }
    if (roll < 4) return { kind: 'flip', bytes: flipBytes(seed.bytes, rng) }
    if (roll < 7) return { kind: 'insert', bytes: insertText(seed.bytes, rng) }
    if (roll < 8) return { kind: 'duplicate', bytes: duplicateRange(seed.bytes, rng) }
    if (roll < 9) return { kind: 'headers', bytes: insertHeaders(seed.bytes, rng) }
    return { kind: 'insert+flip', bytes: flipBytes(insertText(seed.bytes, rng), rng) }
}

class DiscardingWritable extends Writable {
    _write(_chunk: Buffer, _encoding: BufferEncoding, callback: (error?: Error | null) => void): void {
        callback()
    }
}

const outcomes = new Map<string, number>()

function expectOnlyReadError(error: unknown, label: string): void {
    assert.ok(error instanceof XlsxReadError, `${label}: expected XlsxReadError, got ${(error as Error)?.stack ?? error}`)
    outcomes.set(error.code, (outcomes.get(error.code) ?? 0) + 1)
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
            for (let sheet = 0; sheet < workbook.sheets.length && sheet < 64; sheet++) {
                try {
                    for await (const _row of workbook.rows(sheet)) outcomes.set('row', (outcomes.get('row') ?? 0) + 1)
                } catch (error) {
                    expectOnlyReadError(error, label)
                }
                try {
                    for await (const _object of workbook.objects(sheet)) {}
                } catch (error) {
                    expectOnlyReadError(error, label)
                }
                try {
                    for await (const _row of workbook.rows(sheet, { formulas: true })) outcomes.set('formula-row', (outcomes.get('formula-row') ?? 0) + 1)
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
    const directory = process.env.TEXT_FUZZ_DUMP
    if (!directory) return
    fs.mkdirSync(directory, { recursive: true })
    fs.writeFileSync(path.join(directory, `mutant-${SEED}-${iteration}.bin`), bytes)
}

test(`mutated HTML, SpreadsheetML and tab-separated files end in XlsxReadError or a clean read (${ITERATIONS} mutants, seed ${SEED})`, { timeout: 7200000 }, async () => {
    const seeds = buildSeeds()
    assert.ok(seeds.length >= 14)
    for (const seed of seeds) await exercise(seed.bytes, `seed ${seed.name}`)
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
    if (process.env.TEXT_FUZZ_REPORT) console.log(`peak heap growth ${(peak / 1048576).toFixed(1)} MB over ${ITERATIONS} mutants and ${seeds.length} seeds; outcomes ${JSON.stringify(Object.fromEntries(outcomes))}`)
})
