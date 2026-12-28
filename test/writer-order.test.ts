import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fc from 'fast-check'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Writable } from 'stream'
import { createCsvWriter, createXlsxWriter, openTemplate, XlsxTemplate } from '../index'
import { simpleTemplate } from './support/build-template'
import { runs } from './support/properties'

type Action = 'write' | 'empty' | 'end' | 'abort' | 'abort with an error' | 'pause' | 'destroy' | 'destroy with an error'
type Kind = 'xlsx' | 'csv' | 'template'

interface AnyWriter {
    write(): Promise<unknown>
    empty(): Promise<unknown>
    end(): Promise<unknown>
    abort(error?: Error): Promise<void>
}

interface Outcome {
    action: Action
    /** The writer was already closed when the call started, because an earlier call that closes it had its result. */
    late: boolean
    result: 'ok' | 'error' | 'waits'
}

const text = 'x'.repeat(2000)

function openWriter(kind: Kind, output: string | Writable, template: XlsxTemplate): AnyWriter {
    if (kind === 'csv') {
        const writer = createCsvWriter(output)
        return { write: () => writer.addRows(Array.from({ length: 60 }, () => [text])), empty: () => writer.addRows([]), end: () => writer.end(), abort: error => writer.abort(error) }
    }
    if (kind === 'template') {
        const writer = template.createWriter(output)
        return { write: () => writer.writeObjects([{ item: 'a', qty: 1 }]), empty: () => writer.writeObjects([]), end: () => writer.end(), abort: error => writer.abort(error) }
    }
    const writer = createXlsxWriter(output)
    return { write: () => writer.writeObjects([{ item: text }]), empty: () => writer.writeObjects([]), end: () => writer.end(), abort: error => writer.abort(error) }
}

const pause = (milliseconds: number): Promise<void> => new Promise(resolve => setTimeout(resolve, milliseconds))
const actions = fc.array(fc.constantFrom<Action>('write', 'write', 'empty', 'end', 'abort', 'abort with an error', 'pause'), { minLength: 1, maxLength: 7 })
const streamActions = fc.array(fc.constantFrom<Action>('write', 'write', 'empty', 'end', 'abort', 'abort with an error', 'pause', 'destroy', 'destroy with an error'), { minLength: 1, maxLength: 7 })
const kinds = fc.constantFrom<Kind>('xlsx', 'csv', 'template')

/** Runs the actions, waits for each call or for none, and always stops the writer at the end. */
async function perform(writer: AnyWriter, list: readonly Action[], waits: boolean, output?: Writable): Promise<Outcome[]> {
    const outcomes: Outcome[] = []
    const calls: Promise<void>[] = []
    let closed = false
    for (const action of list) {
        if (action === 'pause') {
            await pause(1)
            continue
        }
        if (action === 'destroy' || action === 'destroy with an error') {
            // After a good end, the stream belongs to the user again, and so do its errors.
            if (output?.writableFinished === false) output.destroy(action === 'destroy' ? undefined : new Error('the output failed'))
            continue
        }
        const outcome: Outcome = { action, late: closed, result: 'waits' }
        outcomes.push(outcome)
        const call = action === 'write' ? writer.write() : action === 'empty' ? writer.empty() : action === 'end' ? writer.end() : writer.abort(action === 'abort' ? undefined : new Error('stop'))
        const settled = call.then(() => {
            outcome.result = 'ok'
            if (action !== 'write' && action !== 'empty') closed = true
        }, () => {
            outcome.result = 'error'
            closed = true
        })
        calls.push(settled)
        if (waits) await settled
    }
    await writer.abort()
    let timer: NodeJS.Timeout | undefined
    await Promise.race([Promise.all(calls), new Promise(resolve => { timer = setTimeout(resolve, 5000) })])
    clearTimeout(timer)
    return outcomes
}

function checkCalls(outcomes: readonly Outcome[]): void {
    for (const { action, late, result } of outcomes) {
        assert.notEqual(result, 'waits', `${action} waits for ever`)
        if (late && !action.startsWith('abort')) assert.equal(result, 'error', `${action} after the end gave no error`)
    }
}

test('property: calls in any order end, keep the old file after a stop, and leave no temporary file', async () => {
    const root = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-order-'))
    const template = await openTemplate(await simpleTemplate())
    let number = 0
    try {
        await fc.assert(fc.asyncProperty(kinds, actions, fc.boolean(), async (kind, list, waits) => {
            const folder = path.join(root, `${++number}`)
            fs.mkdirSync(folder)
            const file = path.join(folder, 'a.out')
            fs.writeFileSync(file, 'old')
            const outcomes = await perform(openWriter(kind, file, template), list, waits)
            checkCalls(outcomes)
            const complete = outcomes.some(({ action, result }) => action === 'end' && result === 'ok')
            assert.equal(fs.readFileSync(file, 'utf8') !== 'old', complete, complete ? 'the end was good and the old file stays' : 'the file changed without a good end')
            assert.deepEqual(fs.readdirSync(folder), ['a.out'])
        }), runs(120))
    } finally {
        await template.close()
        fs.rmSync(root, { recursive: true, force: true })
    }
})

test('property: calls in any order end with an output that is slow, blocked, late or gone', async () => {
    const template = await openTemplate(await simpleTemplate())
    const shape = fc.record({ speed: fc.constantFrom('fast', 'slow', 'blocked'), emitClose: fc.boolean(), lateError: fc.boolean() })
    try {
        await fc.assert(fc.asyncProperty(kinds, streamActions, fc.boolean(), shape, async (kind, list, waits, { speed, emitClose, lateError }) => {
            const output = new Writable({
                emitClose,
                highWaterMark: 1000,
                write(_chunk, _encoding, done) {
                    if (speed === 'fast') done()
                    else if (speed === 'slow') setTimeout(done, 1)
                },
                destroy(error, done) {
                    if (lateError) setTimeout(() => done(error), 3)
                    else done(error)
                }
            })
            // A blocked output never takes its bytes, so a test that waits for a call would never come to the abort.
            const outcomes = await perform(openWriter(kind, output, template), list, waits && speed !== 'blocked', output)
            checkCalls(outcomes)
            assert.ok(output.destroyed || output.writableFinished, 'the output is not told')
            await pause(5)
        }), runs(150))
    } finally {
        await template.close()
    }
})
