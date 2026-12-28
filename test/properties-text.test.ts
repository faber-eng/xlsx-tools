import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fc from 'fast-check'
import { PassThrough, Readable } from 'stream'
import { createCsvWriter } from '../index'
import { inBlocks, readAll, ReadResult, runs, written, xmlText } from './support/properties'

/** RFC 4180, written here so that the test does not use a parser of the library. */
function parseCsv(text: string, delimiter: string, lineEnding: string): string[][] {
    const rows: string[][] = []
    let row: string[] = []
    let at = 0
    while (at < text.length) {
        let field = ''
        if (text[at] === '"') {
            at++
            for (;;) {
                const quote = text.indexOf('"', at)
                assert.notEqual(quote, -1, 'a quote is not closed')
                field += text.substring(at, quote)
                at = quote + 1
                if (text[at] !== '"') break
                field += '"'
                at++
            }
        } else {
            while (at < text.length && text[at] !== delimiter && !text.startsWith(lineEnding, at)) field += text[at++]
        }
        row.push(field)
        if (text[at] === delimiter) {
            at++
            continue
        }
        assert.ok(text.startsWith(lineEnding, at), `no line end after a field at ${at}`)
        at += lineEnding.length
        rows.push(row)
        row = []
    }
    return rows
}

const guarded = ['=', '+', '-', '@', '\t', '\r']

test('property: each text of a CSV row comes back', async () => {
    const options = fc.record({ delimiter: fc.constantFrom(',', ';', '\t', '|'), lineEnding: fc.constantFrom('\r\n' as const, '\n' as const), escapeFormulas: fc.boolean() })
    await fc.assert(fc.asyncProperty(fc.array(fc.array(xmlText, { minLength: 1, maxLength: 6 }), { minLength: 1, maxLength: 10 }), options, async (rows, chosen) => {
        const output = new PassThrough()
        const parts: Buffer[] = []
        output.on('data', (part: Buffer) => parts.push(part))
        const writer = createCsvWriter(output, { ...chosen, bom: false })
        await writer.addRows(rows)
        await writer.end()
        const expected = rows.map(row => row.map(text => chosen.escapeFormulas && guarded.includes(text[0]) ? `'${text}` : text))
        assert.deepEqual(parseCsv(Buffer.concat(parts).toString('utf8'), chosen.delimiter, chosen.lineEnding), expected)
    }), runs(400))
})

const cellText = fc.oneof(fc.constantFrom('a', 'é', '漢字', '\ud83d\ude00', 'a\r\nb', '&amp;', '&eacute;', '&#x41;', '&', '<br>', '<b>x</b>', '<!-- c -->', ' ', '\r', '\n', '12', '2026-12-28'), fc.string({ maxLength: 5 }))
const cells = fc.array(fc.array(cellText, { maxLength: 4 }).map(parts => parts.join('')), { minLength: 1, maxLength: 4 })
const table = fc.array(cells, { minLength: 1, maxLength: 5 })
const htmlText = table.map(rows => `<table>${rows.map(row => `<tr>${row.map(cell => `<td>${cell}</td>`).join('')}</tr>`).join('\r\n')}</table>`)
const spreadsheetText = table.map(rows => `<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="S"><Table>${rows.map(row => `<Row>${row.map(cell => `<Cell><Data ss:Type="String">${cell}</Data></Cell>`).join('')}</Row>`).join('')}</Table></Worksheet></Workbook>`)
const tabText = table.map(rows => rows.map(row => ['a', ...row].join('\t')).join('\r\n'))
// fc.double gives mostly numbers near 0, so a share of it is almost always the start.
const share = fc.integer({ min: 0, max: 1000 }).map(value => value / 1000)
const maybeCut = (source: fc.Arbitrary<string>): fc.Arbitrary<Buffer> => fc.tuple(source, fc.boolean(), share).map(([text, cut, part]) => {
    const bytes = Buffer.from(text, 'utf8')
    return cut ? bytes.subarray(0, Math.ceil(bytes.length * part)) : bytes
})
const blockSizes = fc.oneof(fc.constant([1]), fc.array(fc.integer({ min: 1, max: 40 }), { minLength: 1, maxLength: 5 }))

for (const [name, source] of [['HTML', htmlText], ['SpreadsheetML', spreadsheetText], ['tab-separated', tabText]] as const) {
    test(`property: the block sizes of a ${name} stream do not change the rows or the error`, async () => {
        await fc.assert(fc.asyncProperty(maybeCut(source), blockSizes, async (bytes, sizes) => {
            const whole = await readAll(bytes)
            assert.deepEqual(await readAll(Readable.from(inBlocks(bytes, sizes))), whole)
        }), runs(200))
    })
}

// The reader keeps a stream in a file and reads that file in blocks of this size. The filler moves the end of a block into the table.
const READ_BLOCK_BYTES = 65536
const fillers: [string, fc.Arbitrary<string>, string, (length: number) => string, number][] = [
    ['HTML', htmlText, '<table>', length => `<!--${'x'.repeat(length)}-->`, 0],
    ['SpreadsheetML', spreadsheetText, '<Table>', length => `<!--${'x'.repeat(length)}-->`, 0],
    ['tab-separated', tabText, '', length => `a\t${`${'x'.repeat(30000)}\t`.repeat(Math.floor(length / 30000))}${'x'.repeat(length % 30000)}\r\n`, 1]
]

for (const [name, source, place, filler, fillerRows] of fillers) {
    test(`property: the end of a read block in a ${name} table does not change the rows or the error`, async () => {
        const cuts = fc.array(share, { minLength: 4, maxLength: 4 })
        await fc.assert(fc.asyncProperty(maybeCut(source), cuts, fc.boolean(), async (bytes, shares, fromTable) => {
            fc.pre(bytes.includes(place))
            const at = bytes.indexOf(place) + place.length
            const table = bytes.subarray(at)
            const filled = (length: number): Buffer => Buffer.concat([bytes.subarray(0, at), Buffer.from(filler(length)), table])
            const readFilled = async (length: number): Promise<ReadResult> => {
                const { rows, error } = await readAll(filled(length))
                return { rows: rows.slice(fillerRows), error: error?.replace(/\d+/g, 'n') }
            }
            const inOneBlock = await readFilled(1)
            const readFrom = fromTable ? at - place.length : 0
            const before = readFrom + READ_BLOCK_BYTES - at
            const overhead = filler(before).length - before
            for (const part of shares) {
                const inTwoBlocks = await readFilled(before - overhead - Math.floor(part * (table.length + 1)))
                assert.equal(inTwoBlocks.error, inOneBlock.error)
                // The rows of a block come out together, so a block with an error gives none of its rows.
                const count = inOneBlock.error === undefined ? Infinity : Math.min(inOneBlock.rows.length, inTwoBlocks.rows.length)
                assert.deepEqual(inTwoBlocks.rows.slice(0, count), inOneBlock.rows.slice(0, count))
            }
        }), runs(200))
    })
}

const spans = fc.array(fc.tuple(cellText, fc.integer({ min: 1, max: 3 }), fc.integer({ min: 1, max: 2 })), { minLength: 1, maxLength: 4 })
const htmlCells = spans.map(row => `<tr>${row.map(([cell, rowspan, colspan]) => `<td rowspan="${rowspan}" colspan="${colspan}">${cell}</td>`).join('')}</tr>`)

test('property: the HTML rows for the writer can be split at any row', async () => {
    await fc.assert(fc.asyncProperty(fc.array(htmlCells, { minLength: 1, maxLength: 8 }), fc.array(fc.integer({ min: 1, max: 4 }), { minLength: 1, maxLength: 4 }), async (rows, sizes) => {
        const whole = await written({}, writer => writer.writeChunk(rows.join('')))
        const split = await written({}, async writer => {
            for (let index = 0, at = 0; at < rows.length; index++) {
                const size = sizes[index % sizes.length]
                await writer.writeChunk(rows.slice(at, at + size).join(''))
                at += size
            }
        })
        assert.deepEqual(await readAll(split), await readAll(whole))
    }), runs(200))
})
