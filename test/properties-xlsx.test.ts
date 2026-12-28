import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fc from 'fast-check'
import type { CellInput } from '../index'
import { readAll, runs, written, xmlText } from './support/properties'

const firstDate = Date.UTC(1900, 2, 1)
const lastDate = Date.UTC(9999, 11, 31, 23, 59, 59, 991)

interface Sample {
    cell: CellInput
    expected: unknown
}

const instant = fc.oneof(
    fc.integer({ min: firstDate, max: lastDate }),
    fc.integer({ min: firstDate, max: firstDate + 3 * 86400000 }),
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
