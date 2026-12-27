import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { openWorkbook } from '../index'
import './support/late-code'
import { CompoundFile } from '../src/cfb-reader'
import { BufferRandomAccess, FileRandomAccess, RandomAccess } from '../src/random-access'
import { StreamRegistry } from '../src/zip-reader'
import { buildCfb, buildXls, cell } from './support/build-xls'

const TIME_LIMIT_MS = 1000

class CountingAccess implements RandomAccess {
    reads = 0
    constructor(private readonly inner: RandomAccess) {}
    get size(): number { return this.inner.size }
    async readInto(target: Buffer, length: number, position: number): Promise<void> {
        this.reads++
        return this.inner.readInto(target, length, position)
    }
    view(_position: number, _length: number): Buffer | undefined { return undefined }
    close(): Promise<void> { return this.inner.close() }
}

function registry(): StreamRegistry {
    return { streams: new Set(), closed: false }
}

function sectorsOf(image: Buffer): number {
    return image.length / 512 - 1
}

function patternOf(length: number): Buffer {
    const data = Buffer.alloc(length)
    for (let index = 0; index < length; index++) data[index] = (index * 7 + (index >> 9)) & 0xff
    return data
}

function miniAttack(paddingStreams: number): Buffer {
    const streams = []
    for (let index = 0; index < paddingStreams; index++) streams.push({ name: `Pad${index}`, data: patternOf(4000) })
    streams.push({ name: 'Workbook', data: patternOf(4000) })
    return buildCfb(streams, { interleaveSectors: true, minimumStreamSize: 0 })
}

async function readAll(file: CompoundFile, offset = 0): Promise<number> {
    let bytes = 0
    for await (const chunk of file.chunks(file.workbook, offset, registry(), undefined)) bytes += chunk.length
    return bytes
}

for (const residentFatBytes of [undefined, 0]) {
    const label = residentFatBytes === undefined ? 'the FAT in memory' : 'one FAT sector in memory'

    test(`a mini stream at the end of a long, jumping root chain reads in linear time (${label})`, { timeout: 60000 }, async () => {
        const image = miniAttack(1000)
        const access = new CountingAccess(new BufferRandomAccess(image))
        const started = Date.now()
        const file = await CompoundFile.open(access, residentFatBytes)
        assert.equal(file.workbook.mini, true)
        for (let pass = 0; pass < 5; pass++) assert.equal(await readAll(file), 4000)
        const elapsed = Date.now() - started
        assert.ok(elapsed < TIME_LIMIT_MS, `took ${elapsed} ms`)
        const limit = sectorsOf(image) * 3
        assert.ok(access.reads < limit, `${access.reads} reads for ${sectorsOf(image)} sectors (limit ${limit})`)
    })

    test(`many reads at the end of a long, jumping stream chain read in linear time (${label})`, { timeout: 20000 }, async () => {
        const data = patternOf(2 * 1024 * 1024)
        const image = buildCfb([{ name: 'Workbook', data }], { interleaveSectors: true })
        const access = new CountingAccess(new BufferRandomAccess(image))
        const started = Date.now()
        const file = await CompoundFile.open(access, residentFatBytes)
        const calls = 3000
        for (let call = 0; call < calls; call++) {
            const offset = data.length - (1 + (call % 16)) * 512
            assert.equal(await readAll(file, offset), data.length - offset)
        }
        const elapsed = Date.now() - started
        assert.ok(elapsed < TIME_LIMIT_MS * 3, `took ${elapsed} ms`)
        const limit = sectorsOf(image) * 4 + calls * 16
        assert.ok(access.reads < limit, `${access.reads} reads for ${sectorsOf(image)} sectors (limit ${limit})`)
    })
}

test('4,096 sheets at the end of a workbook stream open and read in linear time', { timeout: 60000 }, async () => {
    const sheets = []
    for (let index = 0; index < 4096; index++) sheets.push({ name: `S${index}`, records: [cell.number(0, 0, index)] })
    const image = buildXls({ sheets }, { interleaveSectors: true })
    const original = BufferRandomAccess.prototype.readInto
    let reads = 0
    BufferRandomAccess.prototype.readInto = function (this: BufferRandomAccess, ...args: Parameters<typeof original>) {
        reads++
        return original.apply(this, args)
    }
    try {
        const started = Date.now()
        const workbook = await openWorkbook(image)
        try {
            assert.equal(workbook.sheets.length, 4096)
            for (let index = 0; index < 4096; index += 1) {
                let value: unknown
                for await (const row of workbook.rows(index)) value = row.values[0]
                assert.equal(value, index)
            }
        } finally {
            await workbook.close()
        }
        const elapsed = Date.now() - started
        assert.ok(elapsed < TIME_LIMIT_MS * 3, `took ${elapsed} ms`)
        assert.ok(reads < sectorsOf(image) * 2, `${reads} reads for ${sectorsOf(image)} sectors`)
    } finally {
        BufferRandomAccess.prototype.readInto = original
    }
})

test('a file source reads each chain of a hostile file in linear time', async () => {
    const image = miniAttack(1000)
    const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-chain-'))
    const target = path.join(directory, 'attack.xls')
    fs.writeFileSync(target, image)
    try {
        const access = new CountingAccess(await FileRandomAccess.open(target, image.length))
        const started = Date.now()
        const file = await CompoundFile.open(access)
        await readAll(file)
        await access.close()
        const elapsed = Date.now() - started
        assert.ok(elapsed < TIME_LIMIT_MS, `took ${elapsed} ms`)
        assert.ok(access.reads < sectorsOf(image) * 3, `${access.reads} reads`)
    } finally {
        fs.rmSync(directory, { recursive: true, force: true })
    }
})

test('a long chain walk with the FAT in memory gives the event loop a turn', async () => {
    const image = buildCfb([{ name: 'Workbook', data: Buffer.alloc(70000 * 512) }])
    const walks: [string, (file: CompoundFile) => Promise<unknown>][] = [
        ['chunks', file => file.chunks(file.workbook, 0, { streams: new Set(), closed: false }, undefined).next()],
        ['streamBytes', file => file.streamBytes(file.workbook)]
    ]
    for (const [name, walk] of walks) {
        const file = await CompoundFile.open(new BufferRandomAccess(image))
        let turned = false
        setImmediate(() => { turned = true })
        await walk(file)
        assert.ok(turned, name)
    }
})
