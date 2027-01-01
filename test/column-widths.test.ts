import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { PassThrough, Readable } from 'stream'
import { unzipSync } from 'fflate'
import { CellInput, RowInput, createXlsxWriter, csvToXlsx } from '../index'
import { readXlsx } from './support/read-xlsx'
import { cellValueWidth } from '../src/column-width'
import { assertWithin, startClock } from './support/cpu-time'

function temporaryPath(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-widths-')), name)
}

function sheetPaths(data: Uint8Array): string[] {
    const names: string[] = []
    for (const name of Object.keys(unzipSync(data))) {
        if (name.startsWith('xl/worksheets/sheet')) names.push(name)
    }
    return names.sort()
}

test('columnWidths sets the width of each column and the writer does not calculate them', async () => {
    const target = temporaryPath('fixed.xlsx')
    const writer = createXlsxWriter(target, { columnWidths: [8, 40.5] })
    await writer.writeHeader('<tr><th>No</th><th>Error</th><th>Extra</th></tr>')
    await writer.writeRows([{ cells: [{ value: 1 }, { value: 'x'.repeat(200) }, { value: 'y'.repeat(80) }] }])
    await writer.end()
    const sheet = readXlsx(fs.readFileSync(target))
    assert.deepEqual(sheet.columnWidths, [8, 40.5])
    assert.deepEqual(sheet.rows.map(row => row.cells.length), [3, 3])
})

test('columnWidths writes the first rows at once and does not hold them back', async () => {
    const output = new PassThrough()
    let received = 0
    output.on('data', chunk => { received += chunk.length })
    const writer = createXlsxWriter(output, { columnWidths: [10] })
    for (let batch = 0; batch < 20 && received === 0; batch++) {
        const rows = []
        for (let index = 0; index < 500; index++) rows.push({ cells: [{ value: `row ${batch} ${index} ${'z'.repeat(40)}` }] })
        await writer.writeRows(rows)
        await new Promise(resolve => setImmediate(resolve))
    }
    assert.ok(received > 0)
    await writer.abort()
})

test('addSheet columnWidths applies to that sheet only', async () => {
    const target = temporaryPath('sheets.xlsx')
    const writer = createXlsxWriter(target, { columnWidths: [30] })
    await writer.writeRows([{ cells: [{ value: 'a' }] }])
    await writer.addSheet('Errors', { columnWidths: [12, 60] })
    await writer.writeRows([{ cells: [{ value: 'b' }, { value: 'c' }] }])
    await writer.addSheet('Auto')
    await writer.writeRows([{ cells: [{ value: 'd' }] }])
    await writer.end()
    const data = fs.readFileSync(target)
    const widths = sheetPaths(data).map(sheetPath => readXlsx(data, sheetPath).columnWidths)
    assert.deepEqual(widths, [[30], [12, 60], [10.83203125]])
})

test('addSheet before the first row keeps the columnWidths of the writer', async () => {
    const target = temporaryPath('first.xlsx')
    const writer = createXlsxWriter(target, { columnWidths: [25] })
    await writer.addSheet('Data')
    await writer.writeRows([{ cells: [{ value: 'a' }] }])
    await writer.end()
    assert.deepEqual(readXlsx(fs.readFileSync(target)).columnWidths, [25])
})

test('a column width that Excel cannot use is an error before the file opens', async () => {
    const target = temporaryPath('bad.xlsx')
    assert.throws(() => createXlsxWriter(target, { columnWidths: [10, 0] }), /Column width 2 must be a number/)
    assert.throws(() => createXlsxWriter(target, { columnWidths: [256] }), /Column width 1/)
    assert.throws(() => createXlsxWriter(target, { columnWidths: [Number.NaN] }), /Column width 1/)
    assert.equal(fs.existsSync(target), false)

    const writer = createXlsxWriter(new PassThrough())
    await assert.rejects(writer.addSheet('Bad', { columnWidths: [-1] }), /Column width 1/)
})

async function readToEnd(output: PassThrough): Promise<string> {
    const reader = (Readable.toWeb(output) as ReadableStream<Uint8Array>).getReader()
    try {
        let chunk = await reader.read()
        while (!chunk.done) chunk = await reader.read()
        return 'complete'
    } catch (error) {
        return (error as Error).message
    }
}

test('abort gives its error to the reader of a Writable output', async () => {
    const output = new PassThrough()
    const reading = readToEnd(output)
    const writer = createXlsxWriter(output, { widthSampleRows: 1 })
    await writer.writeRows([{ cells: [{ value: 'x'.repeat(100000) }] }])
    await writer.abort(new Error('database failed'))
    assert.equal(await reading, 'database failed')
})

test('abort without an error still gives an error to the reader', async () => {
    const output = new PassThrough()
    const reading = readToEnd(output)
    const writer = createXlsxWriter(output)
    await writer.writeRows([{ cells: [{ value: 'a' }] }])
    await writer.abort()
    assert.equal(await reading, 'The export stopped before it was complete')
})

test('a failed write gives its error to the reader', async () => {
    const output = new PassThrough()
    const reading = readToEnd(output)
    const writer = createXlsxWriter(output, { maxRows: 1 })
    await assert.rejects(writer.writeRows([{ cells: [{ value: 'a' }] }, { cells: [{ value: 'b' }] }]))
    assert.match(await reading, /A sheet holds 1 rows at most/)
})

function widthOfCharacters(characters: number): number {
    return Math.floor((characters * 6 + 5) / 6 * 256) / 256
}

async function calculatedWidths(rows: CellInput[][], options: { batchSize?: number } = {}): Promise<number[]> {
    const target = temporaryPath('calculated.xlsx')
    const writer = createXlsxWriter(target)
    const input: RowInput[] = []
    for (const cells of rows) input.push({ cells })
    const batchSize = options.batchSize ?? input.length
    for (let start = 0; start < input.length; start += batchSize) await writer.writeRows(input.slice(start, start + batchSize))
    await writer.end()
    return readXlsx(fs.readFileSync(target)).columnWidths
}

async function widthOfCell(cell: CellInput): Promise<number> {
    return (await calculatedWidths([[cell]]))[0]
}

test('wide characters count 2 and a surrogate pair counts one character', async () => {
    assert.equal(await widthOfCell({ value: '日本語日本語' }), widthOfCharacters(12 + 2))
    assert.equal(await widthOfCell({ value: '한국어한국어' }), widthOfCharacters(12 + 2))
    assert.equal(await widthOfCell({ value: '😀😀😀😀😀' }), widthOfCharacters(10 + 2))
    assert.equal(await widthOfCell({ value: 'Ａ' + 'ｱ'.repeat(10) }), widthOfCharacters(2 + 10 + 2))
    assert.equal(await widthOfCell({ value: 'abc日本語🙂ab' }), widthOfCharacters(3 + 6 + 2 + 2 + 2))
    assert.equal(await widthOfCell({ value: 'x'.repeat(14) }), widthOfCharacters(16))
})

test('a text with line breaks counts its longest line', async () => {
    assert.equal(await widthOfCell({ value: 'ab\nabcdefghijkl\nabc' }), widthOfCharacters(14))
    assert.equal(await widthOfCell({ value: 'abcdefghijkl\r\nab' }), widthOfCharacters(14))
    assert.equal(await widthOfCell({ value: 'ab\n日本語日本語日本' }), widthOfCharacters(16 + 2))
})

test('a number counts the text that its number format shows', async () => {
    assert.equal(await widthOfCell({ value: 1234567.5, style: { numberFormat: '#,##0.00' } }), widthOfCharacters(12 + 2))
    assert.equal(await widthOfCell({ value: 0.256, style: { numberFormat: '0%' } }), widthOfCharacters(10))
    assert.equal(await widthOfCell({ value: 123456789.5, style: { numberFormat: '0.0000%' } }), widthOfCharacters(17 + 2))
    assert.equal(await widthOfCell({ value: -1234567.891, style: { numberFormat: '#,##0.000' } }), widthOfCharacters(14 + 2))
    assert.equal(await widthOfCell({ value: 1234, style: { numberFormat: '"Total: "0" units"' } }), widthOfCharacters(7 + 4 + 6 + 2))
    assert.equal(await widthOfCell({ value: 46000, style: { numberFormat: 'yyyy-mm-dd' } }), widthOfCharacters(12))
    assert.equal(await widthOfCell({ value: 46000, style: { numberFormat: 'mmmm d, yyyy' } }), widthOfCharacters(9 + 1 + 2 + 1 + 1 + 4 + 2))
    assert.equal(await widthOfCell({ value: 46000.5, style: { numberFormat: 'dddd hh:mm AM/PM' } }), widthOfCharacters(9 + 1 + 5 + 1 + 2 + 2))
})

test('a number in General counts at most 11 characters', async () => {
    assert.equal(await widthOfCell({ value: 1 / 3 }), widthOfCharacters(11 + 2))
    assert.equal(await widthOfCell({ value: 123456789012345 }), widthOfCharacters(11 + 2))
    assert.equal(await widthOfCell({ value: 123456789012, style: { numberFormat: 'General' } }), widthOfCharacters(11 + 2))
    assert.equal(await widthOfCell({ value: 123456789 }), widthOfCharacters(11))
})

test('the font size changes the width and bold does not', async () => {
    assert.equal(await widthOfCell({ value: 'x'.repeat(20), style: { fontSize: 16 } }), widthOfCharacters(Math.ceil(20 * 16 / 11) + 2))
    assert.equal(await widthOfCell({ value: 'x'.repeat(20), style: { fontSize: 8 } }), widthOfCharacters(Math.ceil(20 * 8 / 11) + 2))
    assert.equal(await widthOfCell({ value: 'x'.repeat(20), style: { fontWeight: 'bold' } }), widthOfCharacters(22))
})

test('a cell with a colspan does not count and the header counts', async () => {
    const widths = await calculatedWidths([
        [{ value: 'A very long title over three columns', colspan: 3 }],
        [{ value: 'Region' }, { value: 'Sales' }, { value: 'Profit' }]
    ])
    assert.deepEqual(widths, [widthOfCharacters(10), widthOfCharacters(10), widthOfCharacters(10)])

    const target = temporaryPath('header.xlsx')
    const writer = createXlsxWriter(target)
    await writer.writeHeader('<tr><th>A header that is long</th><th>b</th></tr>')
    await writer.writeRows([{ cells: [{ value: 'x' }, { value: 'y' }] }])
    await writer.end()
    assert.deepEqual(readXlsx(fs.readFileSync(target)).columnWidths, [widthOfCharacters(21 + 2), widthOfCharacters(10)])
})

test('the batch size does not change the calculated widths', async () => {
    const rows: CellInput[][] = []
    for (let index = 0; index < 300; index++) {
        rows.push([
            { value: `行${'日'.repeat(index % 17)}` },
            { value: index * 1234.567, style: { numberFormat: '#,##0.00' } },
            { value: `a\n${'b'.repeat(index % 23)}`, style: { fontSize: 14 } }
        ])
    }
    const whole = await calculatedWidths(rows)
    for (const batchSize of [1, 7, 64]) assert.deepEqual(await calculatedWidths(rows, { batchSize }), whole)
})

async function sheetWidths(options: { autoWidth?: boolean, maxColumnWidth?: number, columnWidths?: number[] }, rows: CellInput[][]): Promise<number[]> {
    const target = temporaryPath('options.xlsx')
    const writer = createXlsxWriter(target, options)
    const input: RowInput[] = []
    for (const cells of rows) input.push({ cells })
    await writer.writeRows(input)
    await writer.end()
    return readXlsx(fs.readFileSync(target)).columnWidths
}

test('autoWidth false writes no calculated width and holds back no rows', async () => {
    assert.deepEqual(await sheetWidths({ autoWidth: false }, [[{ value: 'x'.repeat(30) }]]), [])
    assert.deepEqual(await sheetWidths({ autoWidth: false, columnWidths: [12] }, [[{ value: 'x'.repeat(30) }, { value: 'y'.repeat(30) }]]), [12])

    const output = new PassThrough()
    let received = 0
    output.on('data', chunk => { received += chunk.length })
    const writer = createXlsxWriter(output, { autoWidth: false })
    let batches = 0
    for (; batches < 20 && received === 0; batches++) {
        const rows = []
        for (let index = 0; index < 500; index++) rows.push({ cells: [{ value: `row ${batches} ${index} ${'z'.repeat(40)}` }] })
        await writer.writeRows(rows)
        await new Promise(resolve => setImmediate(resolve))
    }
    assert.ok(received > 0)
    assert.ok(batches <= 12)
    await writer.abort()
})

test('autoWidth true with fixed widths calculates only the columns without a fixed width', async () => {
    const rows: CellInput[][] = [[{ value: 'x'.repeat(100) }, { value: 'y'.repeat(30) }, { value: 'z'.repeat(8) }]]
    assert.deepEqual(
        await sheetWidths({ autoWidth: true, columnWidths: [20] }, rows),
        [20, widthOfCharacters(32), widthOfCharacters(10)]
    )
    assert.deepEqual(await sheetWidths({ columnWidths: [20] }, rows), [20])

    const target = temporaryPath('columns.xlsx')
    const writer = createXlsxWriter(target, { autoWidth: true, columns: [undefined, { width: 15 }] })
    await writer.writeRows([{ cells: rows[0] }])
    await writer.end()
    assert.deepEqual(readXlsx(fs.readFileSync(target)).columnWidths, [widthOfCharacters(50), 15, widthOfCharacters(10)])
})

test('autoWidth true with fixed widths holds the rows until the sample is full', async () => {
    const output = new PassThrough()
    let received = 0
    output.on('data', chunk => { received += chunk.length })
    const writer = createXlsxWriter(output, { autoWidth: true, columnWidths: [10], widthSampleRows: 100000 })
    const rows = []
    for (let index = 0; index < 200; index++) rows.push({ cells: [{ value: `row ${index} ${'z'.repeat(40)}` }] })
    await writer.writeRows(rows)
    await new Promise(resolve => setImmediate(resolve))
    assert.equal(received, 0)
    await writer.abort()
})

test('maxColumnWidth limits the calculated width only', async () => {
    const rows: CellInput[][] = [[{ value: 'x'.repeat(100) }, { value: 'y'.repeat(100) }]]
    assert.deepEqual(await sheetWidths({}, rows), [widthOfCharacters(50), widthOfCharacters(50)])
    assert.deepEqual(await sheetWidths({ maxColumnWidth: 20 }, rows), [widthOfCharacters(20), widthOfCharacters(20)])
    assert.deepEqual(await sheetWidths({ maxColumnWidth: 120 }, rows), [widthOfCharacters(102), widthOfCharacters(102)])
    assert.deepEqual(await sheetWidths({ maxColumnWidth: 5 }, [[{ value: 'abc' }, { value: 'x'.repeat(100) }]]), [widthOfCharacters(5), widthOfCharacters(5)])
    assert.deepEqual(await sheetWidths({ maxColumnWidth: 20, autoWidth: true, columnWidths: [80] }, rows), [80, widthOfCharacters(20)])
    assert.deepEqual(await sheetWidths({ maxColumnWidth: 20, columnWidths: [80, 70] }, rows), [80, 70])
})

test('bad autoWidth and maxColumnWidth values are errors', async () => {
    const target = temporaryPath('bad.xlsx')
    for (const maxColumnWidth of [0, 0.5, 256, -1, NaN, Infinity, '20' as unknown as number]) {
        assert.throws(() => createXlsxWriter(target, { maxColumnWidth }), /maxColumnWidth must be a number from 1 to 255/)
    }
    for (const autoWidth of ['no' as unknown as boolean, 1 as unknown as boolean, null as unknown as boolean]) {
        assert.throws(() => createXlsxWriter(target, { autoWidth }), /autoWidth must be true or false/)
    }
    const writer = createXlsxWriter(target)
    await assert.rejects(writer.addSheet('Two', { maxColumnWidth: 300 }), /maxColumnWidth must be a number from 1 to 255/)
    await writer.abort()
})

test('addSheet can change autoWidth and maxColumnWidth for one sheet', async () => {
    const target = temporaryPath('override.xlsx')
    const writer = createXlsxWriter(target, { maxColumnWidth: 20 })
    await writer.writeRows([{ cells: [{ value: 'x'.repeat(100) }] }])
    await writer.addSheet('Wide', { maxColumnWidth: 80 })
    await writer.writeRows([{ cells: [{ value: 'x'.repeat(100) }] }])
    await writer.addSheet('Off', { autoWidth: false })
    await writer.writeRows([{ cells: [{ value: 'x'.repeat(100) }] }])
    await writer.addSheet('Inherit')
    await writer.writeRows([{ cells: [{ value: 'x'.repeat(100) }] }])
    await writer.end()
    const data = fs.readFileSync(target)
    const widths = sheetPaths(data).map(sheetPath => readXlsx(data, sheetPath).columnWidths)
    assert.deepEqual(widths, [[widthOfCharacters(20)], [widthOfCharacters(80)], [], [widthOfCharacters(50)]])
})

test('csvToXlsx gives both options to the overflow sheets and rejects bad values', async () => {
    let csv = 'name,note\n'
    for (let index = 0; index < 20; index++) csv += `n${index},${'x'.repeat(60)}\n`
    for (const [options, expected] of [
        [{ maxColumnWidth: 12 }, [widthOfCharacters(10), widthOfCharacters(12)]],
        [{ autoWidth: false }, []]
    ] as const) {
        const target = temporaryPath('overflow.xlsx')
        await csvToXlsx(Buffer.from(csv), target, { ...options, maxRows: 8, sheetOverflow: 'newSheet' })
        const data = fs.readFileSync(target)
        const paths = sheetPaths(data)
        assert.ok(paths.length >= 3)
        for (const sheetPath of paths) assert.deepEqual(readXlsx(data, sheetPath).columnWidths, expected)
    }
    await assert.rejects(csvToXlsx(Buffer.from(csv), temporaryPath('bad.xlsx'), { maxColumnWidth: 0 }), /maxColumnWidth must be a number from 1 to 255/)
    await assert.rejects(csvToXlsx(Buffer.from(csv), temporaryPath('bad.xlsx'), { autoWidth: 'yes' as unknown as boolean }), /autoWidth must be true or false/)
})

test('a number format that ends with a backslash, an underscore or an asterisk gives a width', async () => {
    for (const numberFormat of ['0\\', '0_', '0*', '\\', '_', '*', '', ';', ';;;', '[$']) {
        const width = cellValueWidth(1, numberFormat, undefined)
        assert.ok(Number.isInteger(width) && width >= 0, `format ${JSON.stringify(numberFormat)}`)
        const target = temporaryPath('ending.xlsx')
        const writer = createXlsxWriter(target)
        await writer.writeRows([{ cells: [{ value: 1, style: { numberFormat } }] }])
        await writer.end()
        assert.equal(readXlsx(fs.readFileSync(target)).rows.length, 1)
    }
    const target = temporaryPath('html-ending.xlsx')
    const writer = createXlsxWriter(target)
    await writer.writeChunk('<tr><td data-type="number" data-format="0\\">1</td><td data-type="number" data-format="0_">1</td></tr>')
    await writer.end()
    assert.equal(readXlsx(fs.readFileSync(target)).rows.length, 1)
})

test('a number format of more than 255 characters uses the General width and costs no parse time', () => {
    const long = '[$' + 'x'.repeat(200_000)
    const clock = startClock()
    assert.equal(cellValueWidth(12345, long, undefined), 5)
    assertWithin(clock(), 100)
})

test('random number formats never throw and give a finite width', () => {
    let seed = 20261217
    const next = (): number => {
        seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0
        return seed
    }
    const alphabet = '0#?.,%;"\\_*[]$-@EeyYmMdDhHsS/ AP'
    for (let round = 0; round < 5000; round++) {
        const length = next() % 301
        let format = ''
        for (let index = 0; index < length; index++) {
            format += next() % 8 === 0 ? String.fromCharCode(next() % 256) : alphabet[next() % alphabet.length]
        }
        for (const value of [0, 1, -1, 12345.678, -0.5, 1e22]) {
            const width = cellValueWidth(value, format, undefined)
            assert.ok(Number.isInteger(width) && width >= 0, `format ${JSON.stringify(format)}`)
        }
    }
})
