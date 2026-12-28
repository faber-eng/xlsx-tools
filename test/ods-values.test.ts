import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { OdsCellText } from '../src/ods-text'
import {
    isOdsOldError, odsBoolean, odsDate, odsDuration, odsDurationMilliseconds, odsNumber, odsRepeat, odsSpaceCount,
} from '../src/ods-values'
import { XlsxReadError } from '../src/xlsx-read-error'

const DATES = { dates: true, dateTimeZone: 'utc' as const }
const SERIALS = { dates: false, dateTimeZone: 'utc' as const }

function iso(text: string): string {
    const value = odsDate(text, DATES)
    assert.ok(value instanceof Date, `${text} gives ${value}`)
    return value.toISOString()
}

function isCode(code: string, message?: RegExp): (error: unknown) => boolean {
    return error => error instanceof XlsxReadError && error.code === code && (message === undefined || message.test(error.message))
}

function cellText(build: (text: OdsCellText) => void): string {
    const text = new OdsCellText()
    build(text)
    return text.value()
}

function paragraph(...pieces: string[]): string {
    return cellText(text => {
        text.beginParagraph()
        for (const piece of pieces) text.text(piece)
        text.endParagraph()
    })
}

test('numbers that match the pattern', () => {
    const cases: [string, number][] = [['0', 0], ['50', 50], ['0.5', 0.5], ['.5', 0.5], ['5.', 5], ['+3', 3], ['-2.5e-3', -0.0025], ['1E+2', 100], [' \t\r\n7 ', 7]]
    for (const [text, expected] of cases) assert.equal(odsNumber(text, 0, 1), expected, text)
})

test('a number is never -0', () => {
    for (const text of ['-0', '-0.0', '-1e-999', '0e5']) assert.ok(Object.is(odsNumber(text, 0, 1), 0), text)
})

test('a bad number is BAD_VALUE', () => {
    for (const text of [' ', 'abc', '0x10', '1,5', 'Infinity', 'NaN', '1e999', '.', '1e', '1 2', '\u00a01', '--1']) {
        assert.throws(() => odsNumber(text, 1, 3), isCode('BAD_VALUE', /^Cell B3 is not valid: ".*" is not a number$/), text)
    }
    assert.throws(() => odsNumber('x'.repeat(100), 0, 1), isCode('BAD_VALUE', /"x{40}\.\.\."/))
})

test('booleans', () => {
    for (const text of ['true', 'TRUE', ' True\n', '1']) assert.equal(odsBoolean(text), true, text)
    for (const text of ['false', '0', 'yes', '', '01', '\u00a0true']) assert.equal(odsBoolean(text), false, text)
})

test('repeat values', () => {
    const cases: [string | undefined, number][] = [
        [undefined, 1], ['', 1], ['0', 1], ['-1', 1], ['1e9', 1], ['2.5', 1], ['x', 1], ['\u00a05', 1],
        ['1', 1], ['+5', 5], [' \t\r\n12 ', 12], ['2147483647', 2147483647], ['2147483648', 2147483647], ['9'.repeat(400), 2147483647],
    ]
    for (const [text, expected] of cases) assert.equal(odsRepeat(text), expected, String(text))
})

test('space counts', () => {
    assert.equal(odsSpaceCount(undefined), 1)
    assert.equal(odsSpaceCount('bad'), 1)
    assert.equal(odsSpaceCount('-2'), 1)
    assert.equal(odsSpaceCount('0'), 0)
    assert.equal(odsSpaceCount('3'), 3)
    assert.equal(odsSpaceCount('9'.repeat(30)), 2147483647)
})

test('old errors', () => {
    for (const value of [undefined, '', '0', '0.0', '-0']) assert.equal(isOdsOldError(value, 'Err:502'), true, String(value))
    for (const shown of ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A']) assert.equal(isOdsOldError('0', shown), true)
    assert.equal(isOdsOldError('1', 'Err:502'), false)
    assert.equal(isOdsOldError('x', '#N/A'), false)
    assert.equal(isOdsOldError('0', '#N/A '), false)
    assert.equal(isOdsOldError('0', '0'), false)
})

test('dates with a time and a zone', () => {
    assert.equal(iso('2024-03-05'), '2024-03-05T00:00:00.000Z')
    assert.equal(iso('2024-03-05T10:20'), '2024-03-05T10:20:00.000Z')
    assert.equal(iso('2024-03-05T10:20:30.5'), '2024-03-05T10:20:30.500Z')
    assert.equal(iso('2024-03-05T10:20:30Z'), '2024-03-05T10:20:30.000Z')
    assert.equal(iso('2024-03-05T10:20:30+07:00'), '2024-03-05T03:20:30.000Z')
    assert.equal(iso('2024-03-05T23:00:00-0130'), '2024-03-06T00:30:00.000Z')
    assert.equal(iso('2024-02-29'), '2024-02-29T00:00:00.000Z')
})

test('milliseconds are rounded with carry', () => {
    assert.equal(iso('2024-03-05T09:59:59.999999999'), '2024-03-05T10:00:00.000Z')
    assert.equal(iso('2024-12-31T23:59:59.9995'), '2025-01-01T00:00:00.000Z')
    assert.equal(iso('2024-12-31T23:59:59.9994999'), '2024-12-31T23:59:59.999Z')
    assert.equal(iso('2024-01-01T00:00:00.0005'), '2024-01-01T00:00:00.001Z')
})

test('24:00:00 is the start of the next day', () => {
    assert.equal(iso('2024-02-28T24:00:00'), '2024-02-29T00:00:00.000Z')
    assert.equal(iso('2024-02-28T24:00'), '2024-02-29T00:00:00.000Z')
    assert.equal(iso('2024-02-28T24:00:00.000'), '2024-02-29T00:00:00.000Z')
    assert.equal(odsDate('9999-12-31T24:00:00', SERIALS), 2958466)
})

test('a date after 9999 stays text, and is a number with serial numbers', () => {
    for (const text of ['9999-12-31T24:00:00', '9999-12-31T23:30:00-05:00', '9999-12-31T23:59:59.9996']) {
        assert.equal(odsDate(text, DATES), text)
        assert.equal(odsDate(text, { dates: true, dateTimeZone: 'local' }), text)
        assert.equal(typeof odsDate(text, SERIALS), 'number')
    }
    assert.equal(iso('9999-12-31T23:59:59.999'), '9999-12-31T23:59:59.999Z')
    assert.equal(iso('9999-12-31T23:59:59.9994'), '9999-12-31T23:59:59.999Z')
})

test('a date that does not exist stays text', () => {
    const texts = [
        '2024-03-05T25:00', '2024-03-05T24:00:01', '2024-03-05T24:01', '2024-03-05T24:00:00.0000001', '2024-03-05T10:60', '2024-03-05T10:00:60',
        '2023-02-29', '1900-02-29', '2024-13-01', '2024-00-10', '2024-01-00', '2024-04-31', '0000-01-01', '2024-01-01+24:00', '2024-01-01+01:60',
        '2024-1-1', '2024-01-01 10:00', '2024-01-01z', '\u00a02024-01-01', '2024-01-01T10', '',
    ]
    for (const text of texts) {
        assert.equal(odsDate(text, DATES), text)
        assert.equal(odsDate(text, SERIALS), text)
    }
})

test('a local Date has the clock time of the cell', () => {
    for (const text of ['2024-03-05T10:20:30', '0050-06-01T10:20:30']) {
        const value = odsDate(text, { dates: true, dateTimeZone: 'local' }) as Date
        assert.deepEqual([value.getFullYear(), value.getMonth(), value.getDate(), value.getHours(), value.getMinutes(), value.getSeconds()],
            [Number(text.substring(0, 4)), Number(text.substring(5, 7)) - 1, Number(text.substring(8, 10)), 10, 20, 30])
    }
})

test('years before 1900 are a Date with dates: true', () => {
    assert.equal(iso('0050-06-01'), '0050-06-01T00:00:00.000Z')
    assert.equal(iso('1899-06-01'), '1899-06-01T00:00:00.000Z')
    assert.equal(iso('0001-01-01'), '0001-01-01T00:00:00.000Z')
})

test('date serials with dates: false', () => {
    const cases: [string, number | string][] = [
        ['1899-12-30T08:30:00', 8.5 / 24], ['1899-12-31T08:30:00', 8.5 / 24], ['1899-12-30', 0], ['1899-12-31', 0],
        ['1899-12-29T08:30:00', '1899-12-29T08:30:00'], ['0050-06-01', '0050-06-01'], ['1899-06-01', '1899-06-01'],
        ['1900-01-01', 1], ['1900-02-28', 59], ['1900-03-01', 61], ['2024-01-01T12:00:00', 45292.5], ['9999-12-31', 2958465],
        ['1899-12-31T23:59:59.9995', 1], ['1900-01-01T00:00:00+01:00', 23 / 24], ['2024-01-01T01:00:00+02:00', 45291 + 23 / 24],
    ]
    for (const [text, expected] of cases) assert.equal(odsDate(text, SERIALS), expected, text)
})

test('duration milliseconds', () => {
    const cases: [string, number][] = [
        ['PT08H30M00S', 30600000], ['PT36H15M', 130500000], ['P1D', 86400000], ['P1DT1S', 86401000], ['-PT1H', -3600000],
        ['PT0.9995S', 1000], ['PT0,5S', 500], ['PT1.0004S', 1000], ['P9999999D', 9999999 * 86400000], ['PT999999999H', 999999999 * 3600000],
    ]
    for (const [text, expected] of cases) assert.equal(odsDurationMilliseconds(text), expected, text)
    assert.ok(Object.is(odsDurationMilliseconds('-PT0S'), 0))
    assert.ok(Object.is(odsDuration('-PT0.0001S', SERIALS), 0))
})

test('a duration that the reader does not read stays text', () => {
    const texts = ['P1Y', 'P1M', 'P1Y2M3D', 'P', 'PT', '-P', 'P00000001D', 'PT0000000001H', 'PT0000000001M', 'PT0000000001S', 'PT1.S', '1H', '\u00a0PT1H', 'PT1H\u00a0', '']
    for (const text of texts) {
        assert.equal(odsDuration(text, DATES), text)
        assert.equal(odsDuration(text, SERIALS), text)
    }
})

test('durations as Date and serial', () => {
    const date = (text: string) => (odsDuration(text, DATES) as Date).toISOString()
    assert.equal(date('PT8H30M'), '1899-12-30T08:30:00.000Z')
    assert.equal(date('PT23H'), '1899-12-30T23:00:00.000Z')
    assert.equal(date('PT24H'), '1900-01-01T00:00:00.000Z')
    assert.equal(date('PT36H'), '1900-01-01T12:00:00.000Z')
    assert.equal(date('-PT0S'), '1899-12-30T00:00:00.000Z')
    assert.equal(odsDuration('PT36H', SERIALS), 1.5)
    assert.equal(odsDuration('-PT1H', DATES), -1 / 24)
    assert.equal(odsDuration('P2958466D', DATES), 2958466)
    assert.equal(odsDuration('P9999999D', DATES), 9999999)
    assert.ok(odsDuration('P2958465D', DATES) instanceof Date)
})

test('white space with a tab or a line break collapses in one paragraph', () => {
    assert.equal(paragraph('\n  a \t\r\n  b\nc  \n'), 'a b c')
    assert.equal(paragraph('a  ', '\n', '  b'), 'a b')
    assert.equal(paragraph(' \n '), '')
    assert.equal(paragraph('a\tb\nc'), 'a b c')
    assert.equal(paragraph('a\u00a0\u00a0b\n'), 'a\u00a0\u00a0b')
})

test('each split of the text gives the same result', () => {
    const source = ' \ta  b c\r\n\r\nlonger words of text  d  '
    const expected = 'a  b c longer words of text  d  '
    for (let first = 0; first <= source.length; first++) {
        for (let second = first; second <= source.length; second++) {
            assert.equal(paragraph(source.substring(0, first), source.substring(first, second), source.substring(second)), expected, `${first} ${second}`)
        }
    }
    assert.equal(paragraph(...source.split('')), expected)
})

test('text:s, text:tab and text:line-break end a run of white space', () => {
    const around = (element: (text: OdsCellText) => void) => cellText(text => {
        text.beginParagraph()
        text.text('a  ')
        element(text)
        text.text('  b')
        text.endParagraph()
    })
    assert.equal(around(text => text.spaces(2)), 'a      b')
    assert.equal(around(text => text.spaces(0)), 'a    b')
    assert.equal(around(text => text.tab()), 'a  \t  b')
    assert.equal(around(text => text.lineBreak()), 'a  \n  b')
})

test('plain spaces stay as they are, also between two elements', () => {
    assert.equal(paragraph('  a   b  '), '  a   b  ')
    assert.equal(paragraph('a ', ' ', ' b'), 'a   b')
    assert.equal(paragraph('   '), '   ')
})

test('spaces from text:s stay at the start and the end of a paragraph', () => {
    assert.equal(cellText(text => {
        text.beginParagraph()
        text.spaces(2)
        text.text('a')
        text.spaces(1)
        text.endParagraph()
    }), '  a ')
})

test('paragraphs are joined with a line feed, and reset clears the cell', () => {
    const text = new OdsCellText()
    for (const words of [' one ', '', 'three']) {
        text.beginParagraph()
        text.text(words)
        text.endParagraph()
    }
    assert.equal(text.value(), ' one \n\nthree')
    assert.equal(text.firstParagraph(), ' one ')
    text.reset()
    assert.equal(text.value(), '')
    assert.equal(text.firstParagraph(), '')
    text.beginParagraph()
    text.text('\nnext')
    text.endParagraph()
    assert.equal(text.value(), 'next')
})

test('many pieces keep their order', () => {
    const value = cellText(text => {
        text.beginParagraph()
        for (let index = 0; index < 5000; index++) {
            text.text(`piece number ${index}`)
            text.tab()
        }
        text.endParagraph()
    })
    let expected = ''
    for (let index = 0; index < 5000; index++) expected += `piece number ${index}\t`
    assert.equal(value, expected)
})

test('the limit of one cell', () => {
    const full = new OdsCellText()
    full.beginParagraph()
    full.spaces(1048576)
    assert.equal(full.value().length, 1048576)
    assert.throws(() => full.tab(), isCode('LIMIT', /^A cell text is longer than 1048576 characters$/))
    const additions: ((cell: OdsCellText) => void)[] = [
        cell => cell.spaces(2000000000),
        cell => cell.spaces(2147483647),
        cell => cell.text('x'.repeat(1048577)),
        cell => cell.text(' '.repeat(1048577) + 'x'),
    ]
    for (const add of additions) {
        const cell = new OdsCellText()
        cell.beginParagraph()
        assert.throws(() => add(cell), isCode('LIMIT'))
    }
    const joined = new OdsCellText()
    joined.beginParagraph()
    joined.text('x'.repeat(1048576))
    joined.endParagraph()
    assert.throws(() => joined.beginParagraph(), isCode('LIMIT'))
})

test('dates and durations lose the white space at the two ends', () => {
    const options = { dates: false, dateTimeZone: 'utc' } as const
    assert.equal(odsDate(' \t2024-01-01\r\n', options), odsDate('2024-01-01', options))
    assert.equal(odsDuration('\n PT12H ', options), 0.5)
})
