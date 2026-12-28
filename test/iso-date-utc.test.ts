import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as path from 'path'
import { csvToXlsx, readRows } from '../index'
import { parseDateText } from '../src/cell-values'
import { excelSerialFromIsoText, parseIsoDate } from '../src/read-values'
import { CollectingWritable } from './support/convert-helpers'

const serialOf = (iso: string): number => Date.parse(iso) / 86400000 + 25569

test('parseDateText gives the UTC wall clock for Z and for an offset', () => {
    assert.equal(parseDateText('2024-03-10T12:00:00Z'), serialOf('2024-03-10T12:00:00Z'))
    assert.equal(parseDateText('2024-03-10T12:00:00z'), serialOf('2024-03-10T12:00:00Z'))
    assert.equal(parseDateText('2024-03-10 12:00:00+05:30'), serialOf('2024-03-10T06:30:00Z'))
    assert.equal(parseDateText('2024-03-10T12:00-0800'), serialOf('2024-03-10T20:00:00Z'))
    assert.equal(parseDateText('2024-03-10T12:00:00.5Z'), serialOf('2024-03-10T12:00:00.500Z'))
    assert.equal(parseDateText('2024-03-10T12:00:00'), serialOf('2024-03-10T12:00:00Z'))
})

test('parseDateText refuses a bad time, a bad offset and a date before 1900-03-01', () => {
    assert.equal(parseDateText('2024-03-10T25:00:00Z'), undefined)
    assert.equal(parseDateText('2024-02-30T10:00:00Z'), undefined)
    assert.equal(parseDateText('2024-03-10T10:00:00+24:00'), undefined)
    assert.equal(parseDateText('2024-03-10T10:00:00+05:60'), undefined)
    assert.equal(parseDateText('1900-03-01T00:00:00+01:00'), undefined)
    assert.equal(parseDateText('1900-03-01T01:00:00+01:00'), serialOf('1900-03-01T00:00:00Z'))
})

test('parseIsoDate of the reader gives the same wall clock as the writer', () => {
    const utc = parseIsoDate('2024-03-10T12:00:00+05:30', 'utc') as Date
    assert.equal(utc.toISOString(), '2024-03-10T06:30:00.000Z')
    const local = parseIsoDate('2024-03-10T12:00:00Z', 'local') as Date
    assert.deepEqual([local.getFullYear(), local.getMonth(), local.getDate(), local.getHours(), local.getMinutes()], [2024, 2, 10, 12, 0])
    assert.equal(parseIsoDate('2024-03-10T12:00:00+25:00', 'utc'), undefined)
})

test('parseIsoDate of the reader refuses a time that does not exist', () => {
    for (const time of ['24:00:01', '24:00:00.001', '24:01', '25:00', '99:00:00', '10:60:00', '10:00:60', '10:00:99.5']) {
        assert.equal(parseIsoDate(`2024-03-10T${time}`, 'utc'), undefined, time)
        assert.equal(parseDateText(`2024-03-10T${time}`), undefined, time)
        assert.equal(excelSerialFromIsoText(`2024-03-10T${time}`, false), undefined, time)
    }
    assert.equal(parseIsoDate('2024-03-10T23:59:59.999', 'utc')?.toISOString(), '2024-03-10T23:59:59.999Z')
    assert.equal(parseIsoDate('2024-12-31T24:00:00', 'utc')?.toISOString(), '2025-01-01T00:00:00.000Z')
    assert.equal(excelSerialFromIsoText('2024-12-31T24:00:00', false), excelSerialFromIsoText('2025-01-01', false))
})

test('csvToXlsx: a date and time with Z or an offset becomes a date cell', async () => {
    const sink = new CollectingWritable()
    await csvToXlsx(Buffer.from('v\n2024-01-05T10:00:00Z\n2024-01-05T10:00:00+02:00\n2024-01-05\n'), sink)
    const dates: unknown[] = []
    for await (const row of readRows(sink.bytes, { dateTimeZone: 'utc' })) if (row.number > 1) dates.push(row.values[0])
    assert.deepEqual(dates, [new Date('2024-01-05T10:00:00Z'), new Date('2024-01-05T08:00:00Z'), new Date('2024-01-05T00:00:00Z')])
})

const expected = {
    csv: [
        '2024-03-10T06:59:59.000Z', '2024-03-10T07:00:00.000Z', '2024-03-10T12:00:00.250Z', '2024-11-03T05:30:00.000Z', '2024-11-03T06:30:00.000Z',
        '2024-03-10T06:30:00.000Z', '2024-03-10T20:00:00.000Z', '2024-03-10T12:00:00.000Z'
    ]
}

for (const timeZone of ['UTC', 'America/New_York', 'Asia/Tokyo', 'Pacific/Auckland']) {
    test(`ISO text with Z or an offset gives the UTC date and time with TZ=${timeZone}, across DST changes`, () => {
        const child = spawnSync(process.execPath, [
            '-r', 'ts-node/register/transpile-only', path.join(__dirname, 'support', 'iso-date-child.ts')
        ], { encoding: 'utf8', env: { ...process.env, TZ: timeZone }, cwd: path.join(__dirname, '..'), timeout: 120000 })
        assert.equal(child.status, 0, child.stderr)
        const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
        assert.equal(result.timeZone, timeZone)
        assert.deepEqual(result.csv, expected.csv)
        assert.deepEqual(result.json, expected.csv)
        assert.deepEqual(result.html, expected.csv)
        assert.deepEqual(result.htmlRead, expected.csv)
    })
}

test('an offset without a time is not a date', () => {
    assert.equal(parseDateText('2026-12-05+05:00'), undefined)
    assert.equal(parseDateText('2024-01-15-1234'), undefined)
    assert.equal(parseIsoDate('2026-12-05+05:00', 'utc'), undefined)
})

test('a date past the last Excel date after the offset is not a date', () => {
    assert.equal(parseDateText('9999-12-31T23:00:00-05:00'), undefined)
    assert.notEqual(parseDateText('9999-12-31T23:00:00+05:00'), undefined)
})

test('a conversion refuses the sheetState option', async () => {
    const output = new CollectingWritable()
    await assert.rejects(csvToXlsx(Buffer.from('a\n1\n'), output, { sheetState: 'hidden' } as never), { name: 'TypeError', message: /^csvToXlsx has no option "sheetState"/ })
})

test('the reader keeps ISO years 0 to 99 and dates before 1900, and the writer keeps them as text', () => {
    assert.equal(parseIsoDate('0050-06-01', 'utc')?.toISOString(), '0050-06-01T00:00:00.000Z')
    assert.equal(parseIsoDate('0050-06-01T00:00:00Z', 'utc')?.toISOString(), '0050-06-01T00:00:00.000Z')
    assert.equal(parseIsoDate('0099-12-31T10:00:00Z', 'utc')?.toISOString(), '0099-12-31T10:00:00.000Z')
    assert.equal(parseIsoDate('1899-12-31T23:59:59Z', 'utc')?.toISOString(), '1899-12-31T23:59:59.000Z')
    assert.equal(parseIsoDate('1899-12-31T23:00:00-01:00', 'utc')?.toISOString(), '1900-01-01T00:00:00.000Z')
    assert.equal(parseIsoDate('0004-02-29', 'utc')?.toISOString(), '0004-02-29T00:00:00.000Z')
    assert.equal(parseIsoDate('0003-02-29', 'utc'), undefined)
    const local = parseIsoDate('0050-06-01T10:30:00', 'local') as Date
    assert.deepEqual([local.getFullYear(), local.getMonth(), local.getDate(), local.getHours(), local.getMinutes()], [50, 5, 1, 10, 30])
    for (const text of ['0050-06-01', '0099-12-31T10:00:00Z', '1899-12-31', '1900-01-01']) {
        assert.equal(parseDateText(text), undefined, text)
    }
    assert.notEqual(parseDateText('1900-03-01'), undefined)
})

test('csvToXlsx and the reader keep a date text before 1900 as text', async () => {
    const sink = new CollectingWritable()
    await csvToXlsx(Buffer.from('v\n0050-06-01\n0099-12-31T10:00:00Z\n1899-12-31\n'), sink)
    const values: unknown[] = []
    for await (const row of readRows(sink.bytes, { dateTimeZone: 'utc' })) values.push(row.values[0])
    assert.deepEqual(values, ['v', '0050-06-01', '0099-12-31T10:00:00Z', '1899-12-31'])
})

test('a SpreadsheetML date before 1900 has no serial number, and the two days of a time have only the time', () => {
    for (const date1904 of [false, true]) {
        for (const text of ['0000-01-01', '0050-06-01', '0099-12-31T10:00:00', '1850-01-01', '1899-12-29T23:59:59']) assert.equal(excelSerialFromIsoText(text, date1904), undefined, text)
        assert.equal(excelSerialFromIsoText('1899-12-30T12:00:00', date1904), 0.5)
        assert.equal(excelSerialFromIsoText('1899-12-31T12:00:00', date1904), 0.5)
    }
    assert.equal(excelSerialFromIsoText('1900-01-01', false), 1)
    assert.equal(excelSerialFromIsoText('1900-03-01', false), 61)
    assert.equal(excelSerialFromIsoText('1904-01-01', true), 0)
    assert.equal(excelSerialFromIsoText('1903-12-31', true), -1)
})
