import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { convert, convertStream, convertToBuffer, convertToFile, createStreamProcessor } from '../index'
import { readXlsx } from './support/read-xlsx'

const html = `<table><tr><th>Name</th><th>Note</th></tr><tr><td>${'x'.repeat(30)}</td><td>${'y'.repeat(80)}</td></tr></table>`

function widthOfCharacters(characters: number): number {
    return Math.floor((characters * 6 + 5) / 6 * 256) / 256
}

function temporaryPath(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-html-width-')), name)
}

test('without options the widths are calculated, with 50 characters at most', async () => {
    const buffer = await convertToBuffer(html)
    assert.deepEqual(readXlsx(buffer).columnWidths, [widthOfCharacters(32), widthOfCharacters(50)])
})

test('convertToBuffer takes maxColumnWidth', async () => {
    const buffer = await convertToBuffer(html, { maxColumnWidth: 20 })
    assert.deepEqual(readXlsx(buffer).columnWidths, [widthOfCharacters(20), widthOfCharacters(20)])
})

test('convertToBuffer takes autoWidth false and writes no calculated width', async () => {
    assert.deepEqual(readXlsx(await convertToBuffer(html, { autoWidth: false })).columnWidths, [])
    assert.deepEqual(readXlsx(await convertToBuffer(html, { autoWidth: true, maxColumnWidth: 255 })).columnWidths, [widthOfCharacters(32), widthOfCharacters(82)])
})

test('convert and convertToFile take the width options', async () => {
    const file = temporaryPath('convert.xlsx')
    await convertToFile(html, file, { autoWidth: false })
    assert.deepEqual(readXlsx(fs.readFileSync(file)).columnWidths, [])
    const second = temporaryPath('second.xlsx')
    await convert(html, second, { maxColumnWidth: 40 })
    assert.deepEqual(readXlsx(fs.readFileSync(second)).columnWidths, [widthOfCharacters(32), widthOfCharacters(40)])
    const buffer = await convert(html, undefined, { maxColumnWidth: 10 }) as Buffer
    assert.deepEqual(readXlsx(buffer).columnWidths, [widthOfCharacters(10), widthOfCharacters(10)])
})

test('convertStream takes the width options', async () => {
    const file = temporaryPath('stream.xlsx')
    await convertStream(html, file, { autoWidth: false })
    assert.deepEqual(readXlsx(fs.readFileSync(file)).columnWidths, [])
    const buffer = await convertStream(html, undefined, { maxColumnWidth: 25 }) as Buffer
    assert.deepEqual(readXlsx(buffer).columnWidths, [widthOfCharacters(25), widthOfCharacters(25)])
})

test('createStreamProcessor takes the width options', async () => {
    const file = temporaryPath('processor.xlsx')
    const processor = createStreamProcessor(file, { autoWidth: false })
    processor.writeHeader('<tr><th>Name</th></tr>')
    processor.writeRow(`<tr><td>${'x'.repeat(60)}</td></tr>`)
    await processor.finalize()
    assert.deepEqual(readXlsx(fs.readFileSync(file)).columnWidths, [])

    const limited = createStreamProcessor(undefined, { maxColumnWidth: 12 })
    limited.writeHeader('<tr><th>Name</th></tr>')
    limited.writeRow(`<tr><td>${'x'.repeat(60)}</td></tr>`)
    assert.deepEqual(readXlsx(await limited.finalize() as Buffer).columnWidths, [widthOfCharacters(12)])
})

test('a bad autoWidth or maxColumnWidth is an error', async () => {
    await assert.rejects(convertToBuffer(html, { maxColumnWidth: 0 }), /maxColumnWidth must be a number from 1 to 255/)
    await assert.rejects(convertToBuffer(html, { maxColumnWidth: 256 }), /maxColumnWidth must be a number from 1 to 255/)
    await assert.rejects(convertToBuffer(html, { autoWidth: 'no' as unknown as boolean }), /autoWidth must be true or false/)
    assert.throws(() => createStreamProcessor(undefined, { maxColumnWidth: NaN }).writeHeader('<tr><th>A</th></tr>'), /maxColumnWidth must be a number from 1 to 255/)
})
