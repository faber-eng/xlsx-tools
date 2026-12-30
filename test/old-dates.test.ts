import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { PassThrough } from 'node:stream'
import { unzipSync, strFromU8 } from 'fflate'
import { comment, createCsvWriter, formula, openTemplate, readRows, XlsxWriter, XlsxWriterOptions } from '../index'
import { written } from './support/properties'

type Zone = 'local' | 'utc'

function dateOf(zone: Zone, year: number, month: number, day: number, hours = 0, minutes = 0, seconds = 0, milliseconds = 0): Date {
    const date = new Date(Date.UTC(2000, 0, 1))
    if (zone === 'utc') {
        date.setUTCFullYear(year, month - 1, day)
        date.setUTCHours(hours, minutes, seconds, milliseconds)
    } else {
        date.setHours(0, 0, 0, 0)
        date.setFullYear(year, month - 1, day)
        date.setHours(hours, minutes, seconds, milliseconds)
    }
    return date
}

async function valuesOf(file: Buffer, zone: Zone): Promise<unknown[][]> {
    const rows: unknown[][] = []
    for await (const row of readRows(file, { dateTimeZone: zone })) rows.push(row.values)
    return rows
}

const make = (zone: Zone, use: (writer: XlsxWriter) => Promise<unknown>, options: Partial<XlsxWriterOptions> = {}): Promise<Buffer> => written({ dateTimeZone: zone, ...options }, use)

for (const zone of ['utc', 'local'] as const) {
    const birthday = dateOf(zone, 1899, 6, 1)
    const withTime = dateOf(zone, 1850, 5, 5, 10, 30, 0, 250)

    test(`a Date that Excel cannot store becomes text, and the limits stay dates (${zone})`, async () => {
        const first = dateOf(zone, 1900, 3, 1)
        const last = dateOf(zone, 9999, 12, 31, 23, 59, 59, 999)
        const dates = [birthday, withTime, dateOf(zone, 1900, 2, 28), dateOf(zone, 1900, 2, 28, 23, 59, 59, 999), dateOf(zone, 10000, 1, 1), dateOf(zone, 50, 6, 1), first, last, new Date(NaN)]
        const file = await make(zone, writer => writer.writeRows(dates.map(value => ({ cells: [{ value }, { value: 'x' }] }))))
        assert.deepEqual((await valuesOf(file, zone)).map(row => row[0]),
            ['1899-06-01', '1850-05-05 10:30:00.250', '1900-02-28', '1900-02-28 23:59:59.999', '10000-01-01', '0050-06-01', first, last, null])
    })

    test(`each cell type and each column type keeps an old Date (${zone})`, async () => {
        const types = [undefined, 'text', 'number', 'date', 'datetime', 'boolean'] as const
        const file = await make(zone, async writer => {
            await writer.writeHeader([{ cells: types.map(type => ({ value: 'h', type })) }])
            await writer.writeRows([
                { cells: types.map(() => ({ value: birthday })) },
                { cells: types.map(type => ({ value: birthday, type })) }
            ])
        })
        const texts = types.map(() => '1899-06-01')
        assert.deepEqual((await valuesOf(file, zone)).slice(1), [texts, texts])
    })

    test(`a header, a comment, a saved formula result and an object keep an old Date (${zone})`, async () => {
        const cells = await make(zone, async writer => {
            await writer.writeHeader([{ cells: [{ value: birthday }, { value: 'b' }] }])
            await writer.writeRows([{ cells: [{ value: comment(birthday, 'note') as never }, { value: formula('A1', birthday) as never }, { value: birthday, link: 'https://example.com' }] }])
        })
        assert.deepEqual(await valuesOf(cells, zone), [['1899-06-01', 'b'], ['1899-06-01', '1899-06-01', '1899-06-01']])
        const objects = await make(zone, writer => writer.writeObjects([{ a: birthday, b: withTime }], [{ key: 'a', type: 'date' }, { key: 'b', format: 'yyyy' }]))
        assert.deepEqual((await valuesOf(objects, zone))[1], ['1899-06-01', '1850-05-05 10:30:00.250'])
    })

    test(`a template fill keeps an old Date (${zone})`, async () => {
        const source = await make(zone, writer => writer.writeRows([{ cells: [{ value: '{{title}}' }] }, { cells: [{ value: '{{a}}' }] }]))
        const template = await openTemplate(source)
        try {
            const chunks: Buffer[] = []
            const output = new PassThrough()
            output.on('data', (chunk: Buffer) => chunks.push(chunk))
            const writer = template.createWriter(output, { values: { title: withTime }, dateTimeZone: zone })
            await writer.writeObjects([{ a: birthday }])
            await writer.end()
            assert.deepEqual(await valuesOf(Buffer.concat(chunks), zone), [['1850-05-05 10:30:00.250'], ['1899-06-01']])
        } finally {
            await template.close()
        }
    })

    test(`the text of an old Date is the text of the CSV writer (${zone})`, async () => {
        const chunks: Buffer[] = []
        const output = new PassThrough()
        output.on('data', (chunk: Buffer) => chunks.push(chunk))
        const csv = createCsvWriter(output, { bom: false, dateTimeZone: zone })
        await csv.addRows([[birthday], [withTime]])
        await csv.end()
        const file = await make(zone, writer => writer.writeRows([{ cells: [{ value: birthday }] }, { cells: [{ value: withTime }] }]))
        assert.deepEqual((await valuesOf(file, zone)).map(row => row[0]), Buffer.concat(chunks).toString('utf8').trim().split(/\r?\n/))
    })
}

test('an old Date gets no date format', async () => {
    const file = await make('utc', writer => writer.writeRows([{ cells: [{ value: new Date(Date.UTC(1899, 5, 1)), type: 'date' }] }]))
    assert.doesNotMatch(strFromU8(unzipSync(file)['xl/styles.xml']), /yyyy/)
})
