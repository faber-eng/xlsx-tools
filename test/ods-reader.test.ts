import { odsTemporaryFolders } from './support/own-temporary-folder'
import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { budgetOf } from '../src/limits'
import { ODS_SPOOL } from '../src/ods-content'
import { findOdsContent } from '../src/ods-package'
import { OdsWorkbookReader } from '../src/ods-reader'
import { ReadRow } from '../src/xlsx-reader'
import { XlsxReadError } from '../src/xlsx-read-error'
import { BufferByteSource, StreamRegistry, ZipArchive } from '../src/zip-reader'
import { buildOds, OdsOptions, odsTable } from './support/build-ods'
import { collectGarbage } from './support/runtime'

type Options = { dates?: boolean, dateTimeZone?: 'local' | 'utc', blankRows?: boolean, formulas?: boolean }
interface Limits { maxCells?: number, maxTextChars?: number, maxUncompressedBytes?: number }

async function open(file: Buffer, limits: Limits = {}): Promise<OdsWorkbookReader> {
    const registry: StreamRegistry = { streams: new Set(), closed: false }
    const archive = await ZipArchive.open(new BufferByteSource(file))
    if (limits.maxUncompressedBytes !== undefined) archive.limitInflatedBytes(limits.maxUncompressedBytes)
    const entry = await findOdsContent(archive, registry)
    assert.ok(entry !== undefined)
    const workbook = await OdsWorkbookReader.open(archive, entry, registry, undefined, budgetOf(limits.maxTextChars, 'maxTextChars'))
    workbook.cellBudget = budgetOf(limits.maxCells, 'maxCells')
    return workbook
}

async function collect(rows: AsyncIterable<ReadRow>): Promise<[number, unknown[]][]> {
    const result: [number, unknown[]][] = []
    for await (const { number, values } of rows) result.push([number, values])
    return result
}

async function read(rows: string, options: Options = {}, limits: Limits = {}, ods: OdsOptions = {}): Promise<[number, unknown[]][]> {
    const workbook = await open(buildOds(odsTable('A', rows), ods), limits)
    try {
        return await collect(workbook.rows(0, { dateTimeZone: 'utc', ...options }))
    } finally {
        await workbook.close()
    }
}

async function values(cells: string, options: Options = {}): Promise<unknown[]> {
    const rows = await read(row(cells), options)
    return rows.length === 0 ? [] : rows[0][1]
}

async function refused(rows: string, code: string, message: RegExp, limits: Limits = {}): Promise<void> {
    await assert.rejects(read(rows, {}, limits), error => {
        assert.ok(error instanceof XlsxReadError, String(error))
        assert.equal(error.code, code, error.message)
        assert.match(error.message, message)
        return true
    })
}

function row(cells: string, attributes = ''): string {
    return `<table:table-row${attributes}>${cells}</table:table-row>`
}

function cell(content: string, attributes = ''): string {
    return `<table:table-cell${attributes}>${content}</table:table-cell>`
}

function typed(type: string, name: string, value: string, shown = 'shown', attributes = ''): string {
    return cell(`<text:p>${shown}</text:p>`, ` office:value-type="${type}" office:${name}="${value}"${attributes}`)
}

const word = (text: string, attributes = ''): string => cell(`<text:p>${text}</text:p>`, ` office:value-type="string"${attributes}`)
const columns = (count: number): string => ` table:number-columns-repeated="${count}"`
const repeated = (count: number): string => ` table:number-rows-repeated="${count}"`

test('each value type gives its attribute, not the shown text', async () => {
    const cells = typed('float', 'value', '1.5') + typed('currency', 'value', '-2') + typed('percentage', 'value', '0.5') + typed('date', 'date-value', '2026-12-25T10:30:00') +
        typed('time', 'time-value', 'PT36H') + typed('boolean', 'boolean-value', 'true') + typed('string', 'string-value', 'real') + word('plain')
    assert.deepEqual(await values(cells), [1.5, -2, 0.5, new Date('2026-12-25T10:30:00Z'), new Date('1900-01-01T12:00:00Z'), true, 'real', 'plain'])
    const serials = await values(cells, { dates: false })
    assert.equal(serials[4], 1.5)
    assert.equal(serials[3], 46381.4375)
    assert.deepEqual(await values(cells, { formulas: true }), await values(cells))
})

test('a missing or empty attribute gives the text of the cell', async () => {
    const cells = cell('<text:p>1</text:p>', ' office:value-type="float"') + typed('date', 'date-value', '', 'd') + typed('time', 'time-value', '', 't') +
        typed('boolean', 'boolean-value', '', 'b') + typed('string', 'string-value', '', 's') + cell('<text:p>x</text:p>') + typed('other', 'value', '5', 'o')
    assert.deepEqual(await values(cells), ['1', 'd', 't', 'b', 's', 'x', 'o'])
    await refused(row(word('a') + typed('float', 'value', '1x')), 'BAD_VALUE', /Cell B1 is not valid: "1x" is not a number/)
})

test('the namespace of value-type decides, in each order', async () => {
    const attributes = ['office:value-type="string"', 'calcext:value-type="float"', 'office:string-value="s"']
    for (const order of [[0, 1, 2], [1, 0, 2], [2, 1, 0]]) {
        let text = ''
        for (const index of order) text += ` ${attributes[index]}`
        assert.deepEqual(await values(cell('<text:p>p</text:p>', text)), ['s'])
    }
})

test('an error cell gives its shown text, also from an old LibreOffice', async () => {
    const formula = ' table:formula="of:=1/0"'
    assert.deepEqual(await values(typed('string', 'string-value', 'hidden', '#DIV/0!', ' calcext:value-type="error"')), ['#DIV/0!'])
    assert.deepEqual(await values(typed('float', 'value', '0', 'Err:502', formula)), ['Err:502'])
    assert.deepEqual(await values(cell('<text:p>#REF!</text:p>', ` office:value-type="float"${formula}`)), ['#REF!'])
    assert.deepEqual(await values(typed('float', 'value', '0', '0.00', formula)), [0])
    assert.deepEqual(await values(typed('float', 'value', '0', 'Err:502')), [0])
    assert.deepEqual(await values(typed('float', 'value', '0', 'Err:502', `${formula} calcext:value-type="float"`)), [0])
    assert.deepEqual(await values(typed('float', 'value', '7', 'Err:502', formula)), [7])
})

test('the text of a cell', async () => {
    const cases: [string, string][] = [
        ['<text:p>a</text:p><text:p/><text:p>b</text:p>', 'a\n\nb'],
        ['<text:p>\n  a \n\t b  \n</text:p>', 'a b'],
        ['<text:p> a   <text:span> b</text:span></text:p><text:p> c </text:p>', ' a    b\n c '],
        ['<text:p>a<text:s/>b<text:s text:c="3"/>c<text:tab/>d<text:line-break/>e</text:p>', 'a b   c\td\ne'],
        ['<text:p>a <text:span>b</text:span> <text:a>c</text:a></text:p>', 'a b c'],
        ['<text:p>a<text:note><text:p>no</text:p></text:note>b<draw:frame><text:p>no</text:p></draw:frame>c</text:p>', 'abc'],
        ['<office:annotation><text:p>note</text:p></office:annotation><text:p>a</text:p><draw:frame><text:p>no</text:p></draw:frame>', 'a'],
        ['<text:list><text:list-item><text:p>a</text:p></text:list-item><text:list-item><text:p>b</text:p></text:list-item></text:list><text:h>c</text:h>', 'a\nb\nc'],
        ['<text:p><text:ruby><text:ruby-base>a</text:ruby-base><text:ruby-text>no</text:ruby-text></text:ruby></text:p>', 'a'],
        ['<text:p>&lt;&amp;é日<![CDATA[<b>]]></text:p>', '<&é日<b>'],
        ['<text:p>out</text:p><table:table><table:table-row><table:table-cell><text:p>in</text:p></table:table-cell></table:table-row></table:table>', 'out']
    ]
    for (const [content, expected] of cases) assert.deepEqual(await values(cell(content)), [expected], content)
    await refused(row(cell('<text:p>a<text:s text:c="2000000000"/></text:p>')), 'LIMIT', /cell text is longer than 1048576/)
})

test('empty cells move the column and make no slot at the end', async () => {
    assert.deepEqual(await values(cell('', columns(2)) + word('a') + cell('') + word('') + word('b') + cell('', columns(16000)) + cell('', columns(2147483647)) + cell('', columns(5))), [null, null, 'a', null, null, 'b'])
    assert.deepEqual(await read(row(cell('', columns(16384))) + row('')), [])
})

test('a covered cell keeps its place and its value', async () => {
    assert.deepEqual(await values(word('a', ' table:number-columns-spanned="3"') + '<table:covered-table-cell/><table:covered-table-cell><text:p>c</text:p></table:covered-table-cell>' + word('d')), ['a', null, 'c', 'd'])
})

test('repeated cells and rows', async () => {
    assert.deepEqual(await values(word('a', columns(3)) + typed('float', 'value', '1', '1', columns(0)) + typed('float', 'value', '2', '2', columns(-4))), ['a', 'a', 'a', 1, 2])
    const rows = row(word('a'), repeated(2)) + row(cell(''), repeated(3)) + row(word('b')) + row(cell(''), repeated(1048570))
    assert.deepEqual(await read(rows), [[1, ['a']], [2, ['a']], [6, ['b']]])
    assert.deepEqual(await read(row('') + rows, { blankRows: true }), [[1, []], [2, ['a']], [3, ['a']], [4, []], [5, []], [6, []], [7, ['b']]])
})

test('no two cells share an array or a Date', async () => {
    const rows = await read(row(typed('date', 'date-value', '2026-12-25', 'd', columns(2)), repeated(3)))
    const dates = new Set<unknown>()
    for (const [, cells] of rows) for (const value of cells) dates.add(value)
    assert.equal(dates.size, 6)
    ;(rows[0][1][0] as Date).setFullYear(1999)
    assert.deepEqual(rows[2][1], [new Date('2026-12-25T00:00:00Z'), new Date('2026-12-25T00:00:00Z')])
})

test('a small file with many repeated dates holds one Date for each element', async () => {
    const workbook = await open(buildOds(odsTable('A', row(typed('date', 'date-value', '2026-12-25', 'd', columns(16384))).repeat(60))))
    collectGarbage()
    const before = process.memoryUsage().heapUsed
    let count = 0
    for await (const { values: cells } of workbook.rows()) {
        if (count++ === 0) {
            collectGarbage()
            const held = (process.memoryUsage().heapUsed - before) / 1048576
            assert.ok(held < 32, `${held.toFixed(0)} MB`)
        }
        assert.equal(cells.length, 16384)
        assert.notEqual(cells[0], cells[16383])
    }
    assert.equal(count, 60)
    await workbook.close()
})

test('groups are transparent, and other children of a table are skipped', async () => {
    const rows = '<table:title>t</table:title><table:table-column table:number-columns-repeated="16384"/><table:table-header-rows>' + row(word('h')) + '</table:table-header-rows>' +
        '<table:table-row-group><table:table-row-group><table:table-rows>' + row(word('a')) + '</table:table-rows></table:table-row-group>' + row(word('b')) + '</table:table-row-group>' +
        '<table:shapes>' + row(word('no')) + '</table:shapes>' + row(`<office:forms>${word('no')}</office:forms>` + word('c'))
    assert.deepEqual(await read(rows), [[1, ['h']], [2, ['a']], [3, ['b']], [4, ['c']]])
})

test('the sheet limits', async () => {
    assert.equal((await values(cell('', columns(16383)) + word('z'))).length, 16384)
    assert.equal((await values(word('z', columns(16384)))).length, 16384)
    await refused(row(cell('', columns(16384)) + word('z')), 'LIMIT', /Row 1 has more than 16384 cells/)
    await refused(row(word('z', columns(16385))), 'LIMIT', /Row 1 has more than 16384 cells/)
    assert.deepEqual(await read(row('', repeated(1048575)) + row(word('z'))), [[1048576, ['z']]])
    await refused(row('', repeated(1048576)) + row(word('z')), 'BAD_VALUE', /past the Excel limit of 1048576 rows/)
    await refused(row(word('z'), repeated(1048577)), 'BAD_VALUE', /past the Excel limit of 1048576 rows/)
    await refused(row(word('x'.repeat(2100), columns(16000))), 'LIMIT', /Row 1 has more than 33554432 characters of text/)
})

test('each copy counts against maxCells and maxTextChars, and a repeat that fails gave its first rows', async () => {
    const file = buildOds(odsTable('A', row(word('abc', columns(2)), repeated(10))))
    const cases: [Limits, number, RegExp][] = [
        [{ maxCells: 7 }, 3, /more than 7 cell slots/],
        [{ maxTextChars: 20 }, 3, /more than 20 characters of cell text/],
        [{ maxCells: 5, maxTextChars: 17 }, 2, /cell slots/]
    ]
    for (const [limits, expected, message] of cases) {
        const workbook = await open(file, limits)
        let count = 0
        await assert.rejects(async () => { for await (const _ of workbook.rows()) count++ }, message)
        assert.equal(count, expected)
        await workbook.close()
    }
    await refused(row(cell(''), repeated(100)) + row(word('a')), 'LIMIT', /cell slots/, { maxCells: 0 })
})

test('a billion cells from two attributes stop at maxCells with flat memory', async () => {
    const workbook = await open(buildOds(odsTable('A', row(typed('float', 'value', '1', '1', columns(16384)), repeated(1048576)))), { maxCells: 20000000 })
    let count = 0
    await assert.rejects(async () => { for await (const _ of workbook.rows()) count++ }, /cell slots/)
    assert.equal(count, 1220)
    await workbook.close()
})

const many = (count: number): string => {
    let tables = ''
    for (let index = 0; index < count; index++) tables += odsTable(`S${index}`, row(word(`é${index}`)) + row(typed('float', 'value', String(index))))
    return tables
}

async function withSpoolLimits(minimum: number, maximum: number, run: () => Promise<void>): Promise<void> {
    const saved = { ...ODS_SPOOL }
    ODS_SPOOL.minimumDroppedBytes = minimum
    ODS_SPOOL.maximumBytes = maximum
    try {
        await run()
    } finally {
        Object.assign(ODS_SPOOL, saved)
    }
}

test('the sheets of a file, in order, in reverse, at the same time, from the zip and from the temporary file', async () => {
    for (const minimum of [0, 67108864]) {
        await withSpoolLimits(minimum, 4294967296, async () => {
            const before = odsTemporaryFolders()
            const workbook = await open(buildOds(many(20)))
            const orders: number[][] = [[], []]
            for (let index = 0; index < 20; index++) {
                orders[0].push(index)
                orders[1].unshift(index)
            }
            for (const order of orders) {
                for (const index of order) assert.deepEqual(await collect(workbook.rows(`S${index}`)), [[1, [`é${index}`]], [2, [index]]])
            }
            const together = await Promise.all(orders[0].map(index => collect(workbook.rows(index))))
            for (const index of orders[0]) assert.deepEqual(together[index][1], [2, [index]])
            assert.equal(odsTemporaryFolders().length - before.length, minimum === 0 ? 1 : 0)
            await workbook.close()
            await workbook.close()
            assert.deepEqual(odsTemporaryFolders(), before)
            await assert.rejects(collect(workbook.rows(0)), /The workbook is closed/)
        })
    }
})

test('a failed temporary file leaves nothing, and the next call tries again', async () => {
    await withSpoolLimits(0, 100, async () => {
        const before = odsTemporaryFolders()
        const workbook = await open(buildOds(many(20)))
        for (let pass = 0; pass < 2; pass++) {
            for (let index = 0; index < 20; index++) await collect(workbook.rows(index)).catch(error => { assert.match(error.message, /only from a part of 100 bytes at most/) })
        }
        await assert.rejects(collect(workbook.rows(19)), /only from a part of 100 bytes at most/)
        ODS_SPOOL.maximumBytes = 4294967296
        assert.deepEqual(await collect(workbook.rows(19)), [[1, ['é19']], [2, [19]]])
        assert.equal(odsTemporaryFolders().length, before.length + 1)
        await workbook.close()
        assert.deepEqual(odsTemporaryFolders(), before)
    })
})

test('close during the write of the temporary file removes it', async () => {
    await withSpoolLimits(0, 4294967296, async () => {
        const before = odsTemporaryFolders()
        let rows = ''
        for (let index = 0; index < 20000; index++) rows += row(word(`text ${index}`))
        const workbook = await open(buildOds(odsTable('A', rows) + odsTable('B', row(word('b')))))
        for (let index = 0; index < 2; index++) await collect(workbook.rows('B'))
        const reading = collect(workbook.rows('B'))
        const failed = assert.rejects(reading, /The workbook is closed/)
        await new Promise(resolve => setImmediate(resolve))
        await workbook.close()
        await failed.catch(() => {})
        assert.deepEqual(odsTemporaryFolders(), before)
    })
})

test('maxUncompressedBytes counts the pre-pass and the ranges, not the dropped bytes', async () => {
    const file = buildOds(many(20))
    const size = (await open(file)) as unknown as { content: { entry: { size: number }, sheets: { start: number, end: number }[] } }
    const { entry, sheets } = size.content
    const enough = 46 + entry.size + sheets[19].end - sheets[19].start
    const workbook = await open(file, { maxUncompressedBytes: enough })
    assert.equal((await collect(workbook.rows(19))).length, 2)
    await assert.rejects(collect(workbook.rows(0)), /maxUncompressedBytes limit/)
    await workbook.close()
})

test('a break closes the streams, and objects use the header row', async () => {
    const workbook = await open(buildOds(odsTable('A', row(word('k') + word('n')) + row(word('x') + typed('float', 'value', '1')) + row(word('y')))))
    for await (const _ of workbook.rows()) break
    const objects: unknown[] = []
    for await (const object of workbook.objects()) objects.push(object)
    assert.deepEqual(objects, [{ k: 'x', n: 1 }, { k: 'y', n: null }])
    await workbook.close()
})
