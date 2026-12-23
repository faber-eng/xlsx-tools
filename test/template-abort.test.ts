import { after, test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Writable } from 'stream'
import { openTemplate, openWorkbook, TemplateWriter, XlsxTemplate } from '../index'
import { collect, simpleTemplate } from './support/build-template'
import { writeHostileTemplate } from './support/hostile-templates'
import { FileByteSource, RawReader } from '../src/zip-reader'

const workFolder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-template-abort-'))
const temporaryFolder = path.join(workFolder, 'tmp')
const rawCopyParts = 3000
const savedTemporary = { TMPDIR: process.env.TMPDIR, TEMP: process.env.TEMP, TMP: process.env.TMP }

fs.mkdirSync(temporaryFolder)
process.env.TMPDIR = process.env.TEMP = process.env.TMP = temporaryFolder

after(() => {
    for (const [name, value] of Object.entries(savedTemporary)) {
        if (value === undefined) delete process.env[name]
        else process.env[name] = value
    }
    fs.rmSync(workFolder, { recursive: true, force: true })
})

class TriggerOutput extends Writable {
    writes = 0

    constructor(private readonly shouldFire: (chunk: Buffer, writes: number) => boolean, private readonly fire: () => void) {
        super({ highWaterMark: 1024 })
    }

    _write(chunk: Buffer, _encoding: BufferEncoding, callback: (error?: Error | null) => void): void {
        this.writes++
        if (this.shouldFire(chunk, this.writes)) this.fire()
        setImmediate(callback)
    }
}

function openStreams(template: XlsxTemplate): number {
    return (template as unknown as { registry: { streams: Set<unknown> } }).registry.streams.size
}

async function settled(template: XlsxTemplate): Promise<void> {
    for (let attempt = 0; attempt < 100 && openStreams(template) > 0; attempt++) await new Promise(resolve => setTimeout(resolve, 10))
}

async function assertUsable(template: XlsxTemplate, rows: Record<string, unknown>[]): Promise<void> {
    const sink = collect()
    const writer = template.createWriter(sink.stream)
    await writer.writeObjects(rows)
    const result = await writer.end()
    assert.equal(result.rows, rows.length)
    const workbook = await openWorkbook(sink.buffer())
    let count = 0
    for await (const row of workbook.rows(0)) if (row.values.length > 0) count++
    assert.ok(count >= rows.length, `${count} rows`)
}

function hostileFile(kind: 'parts', size: number): string {
    const file = path.join(workFolder, `${kind}-${size}-${Math.random().toString(36).substring(2)}.xlsx`)
    writeHostileTemplate(kind, file, size)
    return file
}

const ROWS = [{ item: 'a', qty: 1 }, { item: 'b', qty: 2 }]

test('an abort during the raw copy of the parts destroys the output, closes the template streams and leaves the template usable', async () => {
    const template = await openTemplate(hostileFile('parts', rawCopyParts))
    let writer: TemplateWriter | undefined
    const output = new TriggerOutput((_chunk, writes) => writes === 60, () => { void writer?.abort(new Error('stop in the copy')) })
    writer = template.createWriter(output)
    await assert.rejects(writer.writeObjects(ROWS), (error: Error) => /stop in the copy|closed/.test(error.message))
    assert.ok(output.destroyed, 'the output is not destroyed')
    assert.ok(output.writes < rawCopyParts, `${output.writes} writes: the copy was over`)
    await settled(template)
    assert.equal(openStreams(template), 0)
    await assertUsable(template, ROWS)
    await template.close()
    assert.deepEqual(fs.readdirSync(temporaryFolder), [])
})

test('an abort during the raw copy with a template from a stream and an output file keeps the old file and removes every temporary file', async () => {
    const source = hostileFile('parts', rawCopyParts)
    const template = await openTemplate(fs.createReadStream(source))
    const folder = path.join(workFolder, 'copy-abort')
    fs.mkdirSync(folder)
    const target = path.join(folder, 'report.xlsx')
    fs.writeFileSync(target, 'old')
    const copiedBytes = () => fs.readdirSync(folder).filter(name => name.endsWith('.tmp')).reduce((total, name) => total + fs.statSync(path.join(folder, name)).size, 0)
    const writer = template.createWriter(target)
    const pending = writer.writeObjects(ROWS).then(() => 'finished', error => error as Error)
    const deadline = Date.now() + 20000
    while (Date.now() < deadline && copiedBytes() <= 20000) await new Promise(resolve => setImmediate(resolve))
    assert.ok(copiedBytes() > 20000, 'the copy did not start')
    await writer.abort(new Error('stop the file'))
    const outcome = await pending
    assert.ok(outcome instanceof Error, 'the write finished before the abort')
    assert.deepEqual(fs.readdirSync(folder), ['report.xlsx'])
    assert.equal(fs.readFileSync(target, 'utf8'), 'old')
    await settled(template)
    assert.equal(openStreams(template), 0)
    await assertUsable(template, ROWS)
    await template.close()
    assert.deepEqual(fs.readdirSync(temporaryFolder), [])
})

test('an abort during the tail of end() destroys the output, closes the template streams and leaves the template usable', async () => {
    const template = await openTemplate(await simpleTemplate())
    let writer: TemplateWriter | undefined
    const output = new TriggerOutput(chunk => chunk.includes('xl/workbook.xml'), () => { void writer?.abort(new Error('stop in the tail')) })
    writer = template.createWriter(output)
    await writer.writeObjects([{ date: 1, item: 'a', qty: 1 }])
    await assert.rejects(writer.end(), (error: Error) => /stop in the tail|closed/.test(error.message))
    assert.ok(output.destroyed, 'the output is not destroyed')
    await assert.rejects(writer.writeObjects([{ date: 2 }]), (error: { code?: string }) => error.code === 'CLOSED')
    await settled(template)
    assert.equal(openStreams(template), 0)
    await assertUsable(template, [{ date: 1, item: 'a', qty: 1 }])
    await template.close()
    assert.deepEqual(fs.readdirSync(temporaryFolder), [])
})

async function countRawReaders(run: (counts: { opened: number, closed: number }) => Promise<void>): Promise<{ opened: number, closed: number }> {
    const prototype = FileByteSource.prototype
    const original = prototype.openReader
    const counts = { opened: 0, closed: 0 }
    prototype.openReader = async function (this: FileByteSource): Promise<RawReader> {
        const reader = await original.call(this)
        counts.opened++
        const close = reader.close.bind(reader)
        reader.close = async () => { await close(); counts.closed++ }
        return reader
    }
    try {
        await run(counts)
    } finally {
        prototype.openReader = original
    }
    return counts
}

test('the raw copy keeps one file handle for a fill and closes it after end() and after an abort', async () => {
    const template = await openTemplate(hostileFile('parts', rawCopyParts))
    const finished = await countRawReaders(async () => {
        const writer = template.createWriter(collect().stream)
        await writer.writeObjects(ROWS)
        await writer.end()
    })
    assert.deepEqual(finished, { opened: 1, closed: 1 })
    const aborted = await countRawReaders(async counts => {
        let writer: TemplateWriter | undefined
        const output = new TriggerOutput((_chunk, writes) => writes === 60, () => { void writer?.abort(new Error('stop in the copy')) })
        writer = template.createWriter(output)
        await assert.rejects(writer.writeObjects(ROWS))
        await writer.abort().catch(() => {})
        for (let attempt = 0; attempt < 100 && counts.closed === 0; attempt++) await new Promise(resolve => setTimeout(resolve, 10))
    })
    assert.deepEqual(aborted, { opened: 1, closed: 1 })
    await template.close()
})
