import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { PassThrough, Writable } from 'stream'
import { createCsvWriter, createXlsxWriter, openTemplate, RowInput, XlsxWriter } from '../index'
import { LeftoverFileError } from '../src/file-output'
import { ImageStore } from '../src/image-store'
import { simpleTemplate } from './support/build-template'

const row: RowInput = { cells: [{ value: 'a' }] }
const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')

function drained(): PassThrough {
    const output = new PassThrough()
    output.resume()
    return output
}

function folder(): string {
    return fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-lifecycle-'))
}

function pause(milliseconds: number): Promise<void> {
    return new Promise(resolve => setTimeout(resolve, milliseconds))
}

async function errorOf(call: Promise<unknown>): Promise<Error> {
    let timer: NodeJS.Timeout | undefined
    const late = new Promise<never>((_, reject) => { timer = setTimeout(() => reject(new Error('the call waits for ever')), 5000) })
    try {
        await Promise.race([call, late])
    } catch (error) {
        if ((error as Error).message === 'the call waits for ever') throw error
        return error as Error
    } finally {
        clearTimeout(timer)
    }
    throw new Error('the call gave no error')
}

test('an empty write after the end gives an error in each writer', async () => {
    const xlsx = createXlsxWriter(drained())
    await xlsx.writeRows([row])
    await xlsx.end()
    for (const call of [() => xlsx.writeRows([]), () => xlsx.writeObjects([]), () => xlsx.writeChunk(''), () => xlsx.end()]) {
        assert.equal((await errorOf(call())).message, 'The writer is closed')
    }
    for (const stop of ['end', 'abort'] as const) {
        const csv = createCsvWriter(drained())
        await csv.addRow(['a'])
        await csv[stop]()
        assert.equal((await errorOf(csv.addRows([]))).message, 'The writer is closed')
    }
    const template = await openTemplate(await simpleTemplate())
    const fill = template.createWriter(drained())
    await fill.writeObjects([{ item: 'a', qty: 1 }])
    await fill.end()
    assert.equal((await errorOf(fill.writeObjects([])) as Error & { code: string }).code, 'CLOSED')
    await template.close()
})

test('an error that a destroyed stream sends after abort does not stop the process', async () => {
    for (const make of [createXlsxWriter, createCsvWriter]) {
        const output = new Writable({
            write(_chunk, _encoding, done) { done() },
            destroy(error, done) { setTimeout(() => done(error), 100) }
        })
        const writer = make(output)
        output.destroy(new Error('connection lost'))
        await writer.abort()
        assert.equal(output.listenerCount('error'), 1)
        await pause(200)
        assert.equal(output.listenerCount('error'), 0)
        assert.equal(output.listenerCount('close'), 0)
    }
})

test('an output that fails before the first write of a template does not stop the process', async () => {
    const template = await openTemplate(await simpleTemplate())
    const output = drained()
    const writer = template.createWriter(output)
    output.destroy(new Error('connection lost'))
    await pause(20)
    assert.match((await errorOf(writer.writeObjects([{ item: 'a', qty: 1 }]))).message, /connection lost/)
    await template.close()
})

test('abort ends a write that waits on a stream that closed without an event', async () => {
    const output = new Writable({ emitClose: false, highWaterMark: 1, write() {} })
    const writer = createCsvWriter(output)
    const waiting = errorOf(writer.addRows(Array.from({ length: 5000 }, () => ['x'.repeat(100)])))
    const next = errorOf(writer.addRow(['b']))
    await pause(20)
    output.destroy()
    await writer.abort(new Error('stop'))
    assert.equal((await waiting).message, 'stop')
    assert.equal((await next).message, 'The writer is closed')
})

/** The writer has nothing more to do: it ended the stream, or it waits until the stream takes more data. */
async function untilHeld(output: Writable): Promise<void> {
    for (let turn = 0; turn < 3000 && !output.writableEnded && !output.writableNeedDrain; turn++) await pause(10)
    assert.ok(output.writableEnded || output.writableNeedDrain, 'the writer did not get to the end of its work')
}

test('abort ends an end call that waits on a stream that closed without an event', async () => {
    const template = await openTemplate(await simpleTemplate())
    for (const make of [createXlsxWriter, createCsvWriter, (output: Writable) => template.createWriter(output)]) {
        for (const highWaterMark of [1, 1 << 20]) {
            const output = new Writable({ emitClose: false, highWaterMark, write() {} })
            const writer = make(output)
            let settled = false
            const waiting = errorOf(writer.end().finally(() => { settled = true }))
            await untilHeld(output)
            output.destroy()
            await pause(20)
            assert.equal(settled, false)
            await writer.abort(new Error('stop'))
            assert.equal((await waiting).message, 'stop')
        }
    }
    await template.close()
})

test('a second abort waits until the temporary file is gone', async () => {
    const template = await openTemplate(await simpleTemplate())
    const place = folder()
    const xlsx = createXlsxWriter(path.join(place, 'a'))
    const csv = createCsvWriter(path.join(place, 'b'))
    const fill = template.createWriter(path.join(place, 'c'))
    await xlsx.writeRows([row])
    await csv.addRow(['a'])
    await fill.writeObjects([{ item: 'a', qty: 1 }])
    assert.equal(fs.readdirSync(place).length, 3)
    for (const writer of [xlsx, csv, fill]) {
        const before = fs.readdirSync(place).length
        const first = writer.abort(new Error('stop'))
        await writer.abort()
        assert.equal(fs.readdirSync(place).length, before - 1)
        await first
    }
    await template.close()
})

test('a stream that waits for abort in its own destroy does not wait for ever', async () => {
    const template = await openTemplate(await simpleTemplate())
    for (const make of [createXlsxWriter, createCsvWriter, (output: Writable) => template.createWriter(output)]) {
        let destroyed = false
        const output: Writable = new Writable({
            write(_chunk, _encoding, done) { done() },
            destroy(error, done) { void writer.abort().then(() => { destroyed = true; done(error) }) }
        })
        const writer = make(output)
        let timer: NodeJS.Timeout | undefined
        await Promise.race([writer.abort(new Error('stop')), new Promise((_, reject) => { timer = setTimeout(() => reject(new Error('abort waits for ever')), 3000) })])
        clearTimeout(timer)
        assert.equal(destroyed, true)
    }
    await template.close()
})

test('abort ends a write that waits for a picture', async () => {
    const image = '<table><tr><td><img src="a.png"></td></tr></table>'
    const never = new Promise<never>(() => {})
    const stream = new PassThrough()
    const nested = createXlsxWriter(drained(), { resolveImage: async () => { await nested.addImage(png, { cell: 'B2' }); return png } })
    const hung = createXlsxWriter(drained(), { resolveImage: () => never })
    const read = createXlsxWriter(drained())
    for (const [writer, call] of [[nested, nested.writeChunk(image)], [hung, hung.writeChunk(image)], [read, read.addImage(stream, { cell: 'A1' })]] as const) {
        const waiting = errorOf(call)
        const next = errorOf(writer.writeRows([row]))
        await pause(20)
        await writer.abort()
        assert.equal((await waiting).message, 'The writer is closed')
        assert.equal((await next).message, 'The writer is closed')
    }
    assert.equal(stream.destroyed, true)
})

test('a callback that stops the writer and then fails does not stop the process', async () => {
    const image = '<table><tr><td><img src="a.png"></td></tr></table>'
    const place = folder()
    const unhandled: unknown[] = []
    const listener = (error: unknown): void => { unhandled.push(error) }
    process.on('unhandledRejection', listener)
    try {
        for (const waits of [false, true]) {
            const stopThenFail = async (writer: XlsxWriter): Promise<never> => {
                const stopped = writer.abort(new Error('stop'))
                if (waits) await stopped
                throw new Error('from the callback')
            }
            const resolver = createXlsxWriter(path.join(place, 'a.xlsx'), { resolveImage: () => stopThenFail(resolver) })
            assert.equal((await errorOf(resolver.writeChunk(image))).message, 'The writer is closed')

            const iterator = createXlsxWriter(path.join(place, 'b.xlsx'))
            const source = { [Symbol.asyncIterator]: () => ({ next: () => stopThenFail(iterator) }) }
            assert.equal((await errorOf(iterator.addImage(source, { cell: 'A1' }))).message, 'The writer is closed')

            const generated = createXlsxWriter(path.join(place, 'c.xlsx'))
            async function* bytes(): AsyncGenerator<Uint8Array> {
                yield png.subarray(0, 20)
                await stopThenFail(generated)
            }
            assert.equal((await errorOf(generated.addImage(bytes(), { cell: 'A1' }))).message, 'The writer is closed')
        }
        await pause(20)
    } finally {
        process.off('unhandledRejection', listener)
    }
    assert.deepEqual(unhandled, [])
    assert.deepEqual(fs.readdirSync(place), [])
})

test('an abort after a failed call does not hide the error of the call', async () => {
    const place = folder()
    const dispose = ImageStore.prototype.dispose
    ImageStore.prototype.dispose = function (this: ImageStore): void {
        dispose.call(this)
        throw new LeftoverFileError('pictures', new Error('busy'))
    }
    try {
        const writer = createXlsxWriter(path.join(place, 'a.xlsx'), { onImageError: 'error' })
        await writer.addImage(png, { cell: 'A1' })
        const failed = await errorOf((async () => {
            try {
                await writer.addImage(Buffer.from('not a picture'), { cell: 'B2' })
            } catch (error) {
                await writer.abort(error as Error)
                throw error
            }
        })())
        assert.notEqual(failed.name, 'LeftoverFileError')
        assert.match(failed.message, /could not remove the temporary file pictures: busy/)

        const first = createXlsxWriter(path.join(place, 'b.xlsx'))
        await first.addImage(png, { cell: 'A1' })
        const stopped = errorOf(first.abort())
        await first.abort()
        assert.equal((await stopped).name, 'LeftoverFileError')
    } finally {
        ImageStore.prototype.dispose = dispose
    }
    assert.deepEqual(fs.readdirSync(place), [])
})

test('an error of the logger does not stop the cleanup and does not change the result', async () => {
    const place = folder()
    const logger = (): void => { throw new Error('logger') }
    const file = path.join(place, 'a.xlsx')
    const complete = createXlsxWriter(file, { logger })
    await complete.writeRows([row])
    assert.equal((await complete.end()).rows, 1)
    assert.deepEqual(fs.readdirSync(place), ['a.xlsx'])

    const stopped = createXlsxWriter(path.join(place, 'b.xlsx'), { logger })
    await stopped.writeRows([row])
    await stopped.abort(new Error('stop'))
    const failed = createXlsxWriter(path.join(place, 'c.xlsx'), { logger })
    await failed.writeRows([row])
    assert.equal((await errorOf(failed.addSheet('second'))).message, 'logger')

    const template = await openTemplate(await simpleTemplate())
    const fill = template.createWriter(path.join(place, 'd.xlsx'), { logger })
    await fill.writeObjects([{ item: 'a', qty: 1 }])
    await fill.abort(new Error('stop'))
    const filled = template.createWriter(path.join(place, 'e.xlsx'), { logger })
    await filled.writeObjects([{ item: 'a', qty: 1 }])
    assert.equal((await filled.end()).rows, 1)
    await template.close()
    assert.deepEqual(fs.readdirSync(place).sort(), ['a.xlsx', 'e.xlsx'])
})

test('after the end, abort does not say that the export stopped', async () => {
    const messages: string[] = []
    const writer = createXlsxWriter(drained(), { logger: message => { messages.push(message) } })
    await writer.writeRows([row])
    await writer.end()
    await writer.abort(new Error('late'))
    assert.equal(messages.length, 1)
})

test('pictures that the writer cannot remove do not stop the cleanup, and the old file stays', async () => {
    const place = folder()
    const file = path.join(place, 'a.xlsx')
    fs.writeFileSync(file, 'old')
    const dispose = ImageStore.prototype.dispose
    ImageStore.prototype.dispose = function (this: ImageStore): void {
        dispose.call(this)
        throw new LeftoverFileError('pictures', new Error('busy'))
    }
    try {
        const ended = createXlsxWriter(file)
        await ended.addImage(png, { cell: 'A1' })
        assert.match((await errorOf(ended.end())).message, /could not remove the temporary file pictures: busy/)
        assert.equal(fs.readFileSync(file, 'utf8'), 'old')
        assert.deepEqual(fs.readdirSync(place), ['a.xlsx'])

        const output = drained()
        let reason: Error | undefined
        output.on('error', error => { reason = error })
        const stopped = createXlsxWriter(output)
        await stopped.addImage(png, { cell: 'A1' })
        assert.match((await errorOf(stopped.abort(new Error('stop')))).message, /could not remove the temporary file pictures: busy/)
        assert.equal(output.destroyed, true)
        assert.equal(reason?.message, 'stop')
    } finally {
        ImageStore.prototype.dispose = dispose
    }
})
