import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fc from 'fast-check'
import { strFromU8, unzipSync } from 'fflate'
import { PassThrough, Readable } from 'stream'
import { createXlsxWriter, csvToXlsx, openTemplate, SheetRowLimitError, xlsxToCsv } from '../index'
import { fullTemplate, simpleTemplate } from './support/build-template'
import { readAll, runs, written, xmlText } from './support/properties'
import { collectGarbage } from './support/runtime'
import { assertPackageStrict } from './support/strict-xml'

function sink(): { output: PassThrough, bytes: () => Buffer } {
    const output = new PassThrough()
    const parts: Buffer[] = []
    output.on('data', (part: Buffer) => parts.push(part))
    return { output, bytes: () => Buffer.concat(parts) }
}

const texts = fc.array(fc.array(xmlText, { minLength: 1, maxLength: 5 }).filter(row => row[row.length - 1] !== ''), { minLength: 1, maxLength: 10 })

// U+FEFF at the start of a CSV file is a byte order mark, so the reader removes it. In each other position it stays.
const csvTexts = texts.filter(rows => !rows[0][0].startsWith('\ufeff'))

test('property: texts go from .xlsx to CSV and back', async () => {
    await fc.assert(fc.asyncProperty(csvTexts, fc.constantFrom(',', ';', '\t', '|'), async (rows, delimiter) => {
        const file = await written({}, writer => writer.writeRows(rows.map(row => ({ cells: row.map(value => ({ value, type: 'text' as const })) }))))
        const csv = sink()
        await xlsxToCsv(file, csv.output, { delimiter })
        const back = sink()
        await csvToXlsx(Readable.from([csv.bytes()]), back.output, { delimiter, types: false, header: false })
        assert.deepEqual(await readAll(back.bytes()), { rows: rows.map((row, index) => [index + 1, ...row.map(text => text === '' ? null : text)]) })
    }), runs(150))
})

test('property: a read opens at the limit and fails one below it', async () => {
    await fc.assert(fc.asyncProperty(fc.array(fc.array(xmlText.filter(text => text !== ''), { minLength: 1, maxLength: 5 }), { minLength: 1, maxLength: 8 }), async rows => {
        const file = await written({}, writer => writer.writeRows(rows.map(row => ({ cells: row.map(value => ({ value, type: 'text' as const })) }))))
        let cells = 0
        let characters = 0
        for (const row of rows) {
            cells += row.length
            for (const text of row) characters += text.length
        }
        const whole = { rows: rows.map((row, index) => [index + 1, ...row]) }
        assert.deepEqual(await readAll(file, { maxCells: cells, maxTextChars: characters }), whole)
        assert.match((await readAll(file, { maxCells: cells - 1 })).error ?? '', /^LIMIT: /)
        assert.match((await readAll(file, { maxTextChars: characters - 1 })).error ?? '', /^LIMIT: /)
    }), runs(120))
})

test('property: a sheet takes its row limit and not one row more', async () => {
    await fc.assert(fc.asyncProperty(fc.integer({ min: 1, max: 300 }), async maxRows => {
        const rows = Array.from({ length: maxRows }, (_, index) => ({ cells: [{ value: index }] }))
        const file = await written({ maxRows }, writer => writer.writeRows(rows))
        assert.equal((await readAll(file)).rows.length, maxRows)
        const writer = createXlsxWriter(sink().output, { maxRows })
        await assert.rejects(writer.writeRows([...rows, { cells: [{ value: 0 }] }]), SheetRowLimitError)
        await writer.abort()
    }), runs(40))
})

test('property: past a limit, the memory stays small for a sheet that is much larger', async () => {
    const memoryLimit = 48 * 1024 * 1024
    const text = 'x'.repeat(30000)
    const file = await written({ autoWidth: false }, async writer => {
        for (let batch = 0; batch < 80; batch++) await writer.writeRows(Array.from({ length: 100 }, () => ({ cells: [{ value: text }] })))
    })
    const limits = fc.oneof(
        fc.record({ maxUncompressedBytes: fc.integer({ min: 100000, max: 4000000 }) }),
        fc.record({ maxTextChars: fc.integer({ min: 30000, max: 4000000 }) }),
        fc.record({ maxCells: fc.integer({ min: 1, max: 200 }) })
    )
    await fc.assert(fc.asyncProperty(limits, async options => {
        collectGarbage()
        const before = process.memoryUsage()
        const { rows, error } = await readAll(file, options)
        const after = process.memoryUsage()
        assert.match(error ?? '', /^LIMIT: /)
        assert.ok(rows.length <= 200)
        const growth = after.heapUsed + after.external - before.heapUsed - before.external
        assert.ok(growth < memoryLimit, `the memory grew by ${Math.round(growth / 1048576)} MB`)
    }), runs(12))
})

const areaRows = fc.array(fc.record({ item: xmlText, qty: fc.integer() }), { maxLength: 8 })

test('property: the values of a template fill come back, and a value is never a marker', async () => {
    const template = await openTemplate(await simpleTemplate())
    try {
        await fc.assert(fc.asyncProperty(areaRows, async rows => {
            const filled = sink()
            const writer = template.createWriter(filled.output)
            for (const row of rows) await writer.writeObjects([row])
            await writer.end()
            assertPackageStrict(filled.bytes())
            const result = await readAll(filled.bytes(), { blankRows: true })
            assert.equal(result.error, undefined)
            const area = result.rows.slice(4, 4 + rows.length).map(row => [row[2] ?? null, row[3]])
            assert.deepEqual(area, rows.map(({ item, qty }) => [item === '' ? null : item, qty]))
            assert.equal(result.rows[4 + Math.max(1, rows.length)][1], 'Total')
        }), runs(120))
    } finally {
        await template.close()
    }
})

test('property: a template fill keeps the parts that have no cell of the area', async () => {
    const source = fullTemplate()
    const before = unzipSync(source)
    const template = await openTemplate(source, { area: { sheet: 'Data', cell: 'A5' } })
    try {
        await fc.assert(fc.asyncProperty(xmlText, areaRows, async (customer, rows) => {
            const filled = sink()
            const writer = template.createWriter(filled.output, { values: { customer } })
            await writer.writeObjects(rows)
            await writer.end()
            const after = unzipSync(filled.bytes())
            for (const name of ['xl/styles.xml', '_rels/.rels', 'xl/worksheets/_rels/sheet1.xml.rels', 'xl/drawings/_rels/drawing1.xml.rels', 'docProps/app.xml']) {
                assert.equal(strFromU8(after[name]), strFromU8(before[name]), name)
            }
        }), runs(60))
    } finally {
        await template.close()
    }
})
