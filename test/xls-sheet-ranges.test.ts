import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { openWorkbook, XlsxReadError } from '../index'
import { CompoundFile } from '../src/cfb-reader'
import { biffRecord, bofRecord, buildCfb, buildWorkbookStream, cell, EOF_RECORD } from './support/build-xls'

function boundSheetOffsets(stream: Buffer): number[] {
    const positions: number[] = []
    for (let position = 0; position + 4 <= stream.length; position += 4 + stream.readUInt16LE(position + 2)) {
        if (stream.readUInt16LE(position) === 0x0085) positions.push(position + 4)
        if (stream.readUInt16LE(position) === 0x000a) break
    }
    return positions
}

function globalsLength(stream: Buffer): number {
    for (let position = 0; position + 4 <= stream.length; position += 4 + stream.readUInt16LE(position + 2)) {
        if (stream.readUInt16LE(position) === 0x000a) return position + 4
    }
    throw new Error('no EOF record')
}

function withOffsets(stream: Buffer, offsets: number[]): Buffer {
    const copy = Buffer.from(stream)
    const positions = boundSheetOffsets(copy)
    for (let index = 0; index < offsets.length; index++) copy.writeUInt32LE(offsets[index], positions[index])
    return buildCfb([{ name: 'Workbook', data: copy }], { minimumStreamSize: 0 })
}

function names(count: number): { name: string, records: Buffer[] }[] {
    const sheets = []
    for (let index = 0; index < count; index++) sheets.push({ name: `S${index}`, records: [cell.number(0, 0, index)] })
    return sheets
}

async function readError(image: Buffer, sheet?: number): Promise<XlsxReadError> {
    try {
        const workbook = await openWorkbook(image)
        try {
            for await (const _row of workbook.rows(sheet ?? 0)) {}
        } finally {
            await workbook.close()
        }
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, `expected XlsxReadError, got ${(error as Error)?.stack}`)
        return error
    }
    throw new assert.AssertionError({ message: 'The read did not fail' })
}

test('two sheets with the same offset fail at open with BAD_XLS and name both sheets', async () => {
    const stream = buildWorkbookStream({ sheets: names(3) })
    const offsets = boundSheetOffsets(stream).map(position => stream.readUInt32LE(position))
    const error = await readError(withOffsets(stream, [offsets[0], offsets[1], offsets[1]]))
    assert.equal(error.code, 'BAD_XLS')
    assert.match(error.message, new RegExp(`The sheets "S1" and "S2" start at the same byte ${offsets[1]} of the Workbook stream`))
})

test('a sheet that runs into the next sheet fails with BAD_XLS', async () => {
    const stream = buildWorkbookStream({ sheets: names(2) })
    const first = stream.readUInt32LE(boundSheetOffsets(stream)[0])
    const image = withOffsets(stream, [first, first + 4])
    const error = await readError(image, 0)
    assert.equal(error.code, 'BAD_XLS')
    assert.match(error.message, /The sheet "S0" runs past byte \d+, where the next sheet starts/)
})

test('a sheet offset inside the workbook globals fails at open with BAD_XLS', async () => {
    const stream = buildWorkbookStream({ sheets: names(2) })
    const offsets = boundSheetOffsets(stream).map(position => stream.readUInt32LE(position))
    const error = await readError(withOffsets(stream, [offsets[0], 8]))
    assert.equal(error.code, 'BAD_XLS')
    assert.match(error.message, new RegExp(`The sheet "S1" starts at byte 8, inside the workbook globals \\(they end at byte ${globalsLength(stream)}\\)`))
})

test('sheets in a different order than the tabs read the same rows', async () => {
    const stream = buildWorkbookStream({ sheets: names(3) })
    const offsets = boundSheetOffsets(stream).map(position => stream.readUInt32LE(position))
    const workbook = await openWorkbook(withOffsets(stream, [offsets[2], offsets[0], offsets[1]]))
    try {
        const values: unknown[] = []
        for (let index = 0; index < 3; index++) {
            for await (const row of workbook.rows(index)) values.push(row.values[0])
        }
        assert.deepEqual(values, [2, 0, 1])
    } finally {
        await workbook.close()
    }
})

test('reading all 4,096 sheets of a hostile file reads at most the stream size', { timeout: 60000 }, async () => {
    const sheetCount = 4096
    const stream = buildWorkbookStream({ sheets: names(sheetCount) })
    const start = globalsLength(stream)
    const filler = []
    for (let index = 0; index < 500; index++) filler.push(biffRecord(0x00ab, Buffer.alloc(0)))
    const unit = Buffer.concat([bofRecord(0x0010), ...filler])
    const offsets: number[] = []
    const parts: Buffer[] = []
    for (let index = 0; index < sheetCount; index++) {
        offsets.push(start + index * unit.length)
        parts.push(unit)
    }
    parts.push(EOF_RECORD)
    const head = Buffer.from(stream.subarray(0, start))
    const hostile = Buffer.concat([head, ...parts])
    const image = withOffsets(hostile, offsets)

    const original = CompoundFile.prototype.chunks
    let bytes = 0
    CompoundFile.prototype.chunks = async function* (this: CompoundFile, ...args: Parameters<typeof original>) {
        for await (const chunk of original.apply(this, args)) {
            if (args[1] >= start) bytes += chunk.length
            yield chunk
        }
    }
    try {
        const workbook = await openWorkbook(image)
        try {
            bytes = 0
            let failures = 0
            for (let index = 0; index < sheetCount; index++) {
                try {
                    for await (const _row of workbook.rows(index)) {}
                } catch (error) {
                    assert.ok(error instanceof XlsxReadError)
                    assert.equal(error.code, 'BAD_XLS')
                    failures++
                }
            }
            assert.ok(failures >= sheetCount - 1)
            assert.ok(bytes <= hostile.length, `${bytes} bytes read for a stream of ${hostile.length} bytes`)
        } finally {
            await workbook.close()
        }
    } finally {
        CompoundFile.prototype.chunks = original
    }
})
