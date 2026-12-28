import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { createXlsxWriter, readRows, RowInput } from '../index'
import { isoSerialToDate, serialToDate } from '../src/read-values'
import { collect } from './support/build-template'
import { buildOds, odsTable } from './support/build-ods'

const DAY = 86400000
const EPOCHS = [[false, Date.UTC(1899, 11, 30), 2958466], [true, Date.UTC(1904, 0, 1), 2957004]] as const
const LAST = ['23:59:59.990', '23:59:59.991', '23:59:59.992', '23:59:59.999']

test('the last milliseconds of 9999 are dates, and the year 10000 is a number, in both date systems', () => {
    for (const [date1904, epoch, end] of EPOCHS) {
        for (const time of LAST) {
            const date = new Date(`9999-12-31T${time}Z`)
            assert.deepEqual(serialToDate((date.getTime() - epoch) / DAY, date1904, 'utc'), date)
        }
        for (const serial of [end - 0.4 / DAY, end, end + 1, 2958466, 1e15, Infinity]) assert.equal(isoSerialToDate(serial, date1904, 'utc'), undefined, `${serial}`)
    }
})

test('the end of the dates does not depend on the time zone', () => {
    const before = process.env.TZ
    try {
        for (const zone of ['Pacific/Kiritimati', 'Pacific/Pago_Pago']) {
            process.env.TZ = zone
            for (const [date1904, epoch, end] of EPOCHS) {
                const last = (Date.UTC(9999, 11, 31, 23, 59, 59, 999) - epoch) / DAY
                assert.deepEqual(serialToDate(last, date1904, 'local'), new Date(9999, 11, 31, 23, 59, 59, 999))
                assert.equal(serialToDate(end, date1904, 'local'), undefined)
            }
        }
    } finally {
        if (before === undefined) delete process.env.TZ
        else process.env.TZ = before
    }
})

async function written(rows: RowInput[]): Promise<Buffer> {
    const { stream, buffer } = collect()
    const writer = createXlsxWriter(stream, { dateTimeZone: 'utc' })
    await writer.writeRows(rows)
    await writer.end()
    return buffer()
}

async function valuesOf(file: Buffer): Promise<unknown[]> {
    const values: unknown[] = []
    for (const row of await readRows(file, { dateTimeZone: 'utc' }).toArray()) values.push(...row.values)
    return values
}

const last = new Date('9999-12-31T23:59:59.999Z')

test('.xlsx: the last date comes back, and a 1904 workbook has no date after 9999', async () => {
    assert.deepEqual(await valuesOf(await written([{ cells: [{ value: last }] }])), [last])
    const serials = [2957003, 2957004, 2958465]
    const file = await written(serials.map(value => ({ cells: [{ value, style: { numberFormat: 'yyyy-mm-dd' } }] })))
    const parts = unzipSync(file)
    parts['xl/workbook.xml'] = strToU8(strFromU8(parts['xl/workbook.xml']).replace('<sheets>', '<workbookPr date1904="1"/><sheets>'))
    assert.deepEqual(await valuesOf(Buffer.from(zipSync(parts))), [new Date('9999-12-31T00:00:00Z'), 2957004, 2958465])
})

test('SpreadsheetML and .ods: the last date comes back', async () => {
    const xml = '<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="S"><Table><Row><Cell><Data ss:Type="DateTime">9999-12-31T23:59:59.999</Data></Cell></Row></Table></Worksheet></Workbook>'
    assert.deepEqual(await valuesOf(Buffer.from(xml)), [last])
    const row = '<table:table-row><table:table-cell office:value-type="date" office:date-value="9999-12-31T23:59:59.999"/></table:table-row>'
    assert.deepEqual(await valuesOf(buildOds(odsTable('Data', row))), [last])
})
