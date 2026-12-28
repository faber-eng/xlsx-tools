import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fc from 'fast-check'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { CellInput } from '../index'
import { readAll, runs, written, xmlText } from './support/properties'
import { assertPackageStrict } from './support/strict-xml'
import { parseXmlTree } from './support/xml-tree'

const firstDate = Date.UTC(1900, 2, 1)
const lastDate = Date.UTC(9999, 11, 31, 23, 59, 59, 999)

interface Sample {
    cell: CellInput
    expected: unknown
}

const instant = fc.oneof(
    fc.integer({ min: firstDate, max: lastDate }),
    fc.integer({ min: firstDate, max: firstDate + 3 * 86400000 }),
    fc.integer({ min: lastDate - 2000, max: lastDate }),
    fc.integer({ min: Date.UTC(1903, 11, 30), max: Date.UTC(1904, 0, 3) }),
    fc.integer({ min: Date.UTC(1970, 0, 1), max: Date.UTC(2100, 0, 1) })
)
const finite = fc.oneof(fc.integer(), fc.double({ noNaN: true, noDefaultInfinity: true, min: -1e300, max: 1e300 }).filter(value => value === 0 || Math.abs(value) > 1e-300)).map(value => value + 0)

const sample: fc.Arbitrary<Sample> = fc.oneof(
    xmlText.map(value => ({ cell: { value, type: 'text' as const }, expected: value === '' ? null : value })),
    finite.map(value => ({ cell: { value }, expected: value })),
    fc.boolean().map(value => ({ cell: { value }, expected: value })),
    instant.map(time => ({ cell: { value: new Date(time), style: { numberFormat: 'yyyy-mm-dd hh:mm:ss.000' } }, expected: new Date(time) })),
    fc.tuple(fc.double({ min: 0, max: 100000, noNaN: true }), fc.constantFrom('[h]:mm', '[hh]:mm:ss', '[m]', '[mm]:ss', '[s]', '[ss].000'))
        .map(([value, numberFormat]) => ({ cell: { value: value + 0, style: { numberFormat } }, expected: value + 0 })),
    fc.constant({ cell: { value: null }, expected: null })
)

test('property: the rows that go in an .xlsx file come back', async () => {
    await fc.assert(fc.asyncProperty(fc.array(fc.array(sample, { minLength: 1, maxLength: 8 }), { minLength: 1, maxLength: 12 }), async samples => {
        const file = await written({ dateTimeZone: 'utc' }, async writer => {
            await writer.writeRows(samples.map(row => ({ cells: row.map(({ cell }) => cell) })))
        })
        const expected: unknown[][] = []
        for (let index = 0; index < samples.length; index++) {
            const values = samples[index].map(({ expected }) => expected)
            while (values.length > 0 && values[values.length - 1] === null) values.pop()
            expected.push([index + 1, ...values])
        }
        assert.deepEqual(await readAll(file, { dateTimeZone: 'utc', blankRows: true }), { rows: expected })
    }), runs(300))
})

const zones = ['UTC', 'Asia/Jakarta', 'America/New_York', 'Europe/Berlin', 'Pacific/Apia', 'Australia/Lord_Howe']
const wallClock = fc.record({
    year: fc.integer({ min: 1901, max: 9998 }), month: fc.integer({ min: 0, max: 11 }), day: fc.integer({ min: 1, max: 31 }),
    hour: fc.integer({ min: 0, max: 23 }), minute: fc.integer({ min: 0, max: 59 }), second: fc.integer({ min: 0, max: 59 }), millisecond: fc.integer({ min: 0, max: 999 })
})

test('property: a local date comes back in each time zone', async () => {
    const before = process.env.TZ
    try {
        await fc.assert(fc.asyncProperty(fc.constantFrom(...zones), fc.array(wallClock, { minLength: 1, maxLength: 20 }), async (zone, clocks) => {
            process.env.TZ = zone
            const dates = clocks.map(at => new Date(at.year, at.month, at.day, at.hour, at.minute, at.second, at.millisecond))
            const file = await written({}, writer => writer.writeRows(dates.map(value => ({ cells: [{ value }] }))))
            assert.deepEqual(await readAll(file), { rows: dates.map((value, index) => [index + 1, value]) })
        }), runs(120))
    } finally {
        if (before === undefined) delete process.env.TZ
        else process.env.TZ = before
    }
})

const milliseconds1904 = Date.UTC(1904, 0, 1)

test('property: a workbook with the 1904 date system gives its dates and its durations', async () => {
    const lastTime = 2957004 * 86400000 - 1
    const serial = fc.oneof(fc.integer({ min: 0, max: lastTime }), fc.integer({ min: lastTime - 2000, max: lastTime + 2000 })).map(value => value / 86400000)
    await fc.assert(fc.asyncProperty(fc.array(serial, { minLength: 1, maxLength: 20 }), async serials => {
        const file = await written({}, writer => writer.writeRows(serials.map(value => ({ cells: [{ value, style: { numberFormat: 'yyyy-mm-dd' } }, { value, style: { numberFormat: '[h]:mm' } }] }))))
        const parts = unzipSync(file)
        parts['xl/workbook.xml'] = strToU8(strFromU8(parts['xl/workbook.xml']).replace('<sheets>', '<workbookPr date1904="1"/><sheets>'))
        const expected = serials.map((value, index) => {
            const time = Math.round(value * 86400000)
            return [index + 1, time <= lastTime ? new Date(milliseconds1904 + time) : value, value]
        })
        assert.deepEqual(await readAll(Buffer.from(zipSync(parts, { level: 0 })), { dateTimeZone: 'utc' }), { rows: expected })
    }), runs(150))
})

test('property: a file with a password gives its rows, and no rows without the right password', async () => {
    const password = fc.string({ unit: 'grapheme', minLength: 1, maxLength: 20 }).filter(text => text.length <= 255 && text.trim() !== '')
    await fc.assert(fc.asyncProperty(password, fc.array(xmlText.filter(text => text !== ''), { minLength: 1, maxLength: 20 }), async (secret, texts) => {
        const file = await written({ password: secret }, writer => writer.writeRows(texts.map(value => ({ cells: [{ value, type: 'text' as const }] }))))
        assert.deepEqual(await readAll(file, { password: secret }), { rows: texts.map((text, index) => [index + 1, text]) })
        const wrong = await readAll(file, { password: `${secret}x` })
        assert.deepEqual(wrong.rows, [])
        assert.match(wrong.error!, /^WRONG_PASSWORD: /)
    }), runs(4))
})

const color = fc.constantFrom('#ff0000', '#00ff00', '#123456', undefined)
const style = fc.record({ color, backgroundColor: color, fontWeight: fc.constantFrom('bold' as const, 'normal' as const), numberFormat: fc.constantFrom('0.00', '#,##0 "x&y"', undefined), textAlign: fc.constantFrom('center' as const, 'left' as const, undefined) })
const styledCell = fc.record({ value: fc.oneof(xmlText, fc.integer(), fc.boolean()), style, colspan: fc.integer({ min: 1, max: 3 }), rowspan: fc.integer({ min: 1, max: 3 }) })

function columnNumber(name: string): number {
    let column = 0
    for (const letter of name) column = column * 26 + letter.charCodeAt(0) - 64
    return column
}

test('property: each part is valid XML, the cells are in order and each style exists', async () => {
    await fc.assert(fc.asyncProperty(fc.array(fc.array(styledCell, { minLength: 1, maxLength: 5 }), { minLength: 1, maxLength: 8 }), async rows => {
        const file = await written({}, writer => writer.writeRows(rows.map(cells => ({ cells }))))
        assertPackageStrict(file)
        const parts = unzipSync(file)
        const styles = parseXmlTree(strFromU8(parts['xl/styles.xml'])).child('cellXfs')!.childrenNamed('xf').length
        const sheet = parseXmlTree(strFromU8(parts['xl/worksheets/sheet1.xml']))
        let lastRow = 0
        for (const row of sheet.child('sheetData')!.childrenNamed('row')) {
            const number = Number(row.attribute('r'))
            assert.ok(number > lastRow, `row ${number} comes after row ${lastRow}`)
            lastRow = number
            let lastColumn = 0
            for (const cell of row.childrenNamed('c')) {
                const [, name, cellRow] = /^([A-Z]+)(\d+)$/.exec(cell.attribute('r')!)!
                const column = columnNumber(name)
                assert.equal(Number(cellRow), number)
                assert.ok(column > lastColumn, `${name}${cellRow} is not in order`)
                lastColumn = column
                assert.ok(Number(cell.attribute('s') ?? 0) < styles, `${name}${cellRow} has a style that is not in the list`)
            }
        }
        const covered = new Set<string>()
        for (const merge of sheet.child('mergeCells')?.childrenNamed('mergeCell') ?? []) {
            const [, from, top, to, bottom] = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(merge.attribute('ref')!)!
            for (let row = Number(top); row <= Number(bottom); row++) {
                for (let column = columnNumber(from); column <= columnNumber(to); column++) {
                    assert.ok(!covered.has(`${column}:${row}`), `two merges cover the same cell in ${merge.attribute('ref')}`)
                    covered.add(`${column}:${row}`)
                }
            }
        }
    }), runs(200))
})
