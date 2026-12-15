import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { ArrayAreas, ArrayBounds } from '../src/array-areas'
import { readRows } from '../index'
import { buildXlsx, sheetXml } from './support/build-xlsx'
import { spreadsheetMl, worksheet } from './support/text-helpers'

const COLUMNS = 16384

class ColumnLoopAreas {
    private readonly lastRows = new Int32Array(COLUMNS)

    formulaProblem(row: number, column: number): boolean {
        return column < COLUMNS && this.lastRows[column] > row
    }

    claim(bounds: ArrayBounds): boolean {
        for (let column = bounds.firstColumn; column <= bounds.lastColumn; column++) {
            if (this.lastRows[column] > bounds.firstRow) return false
        }
        for (let column = bounds.firstColumn; column <= bounds.lastColumn; column++) this.lastRows[column] = bounds.lastRow + 1
        return true
    }
}

function createRandom(seed: number): () => number {
    let state = seed >>> 0
    return () => {
        state = (state + 0x6d2b79f5) >>> 0
        let mixed = Math.imul(state ^ (state >>> 15), 1 | state)
        mixed = (mixed + Math.imul(mixed ^ (mixed >>> 7), 61 | mixed)) ^ mixed
        return ((mixed ^ (mixed >>> 14)) >>> 0) / 4294967296
    }
}

test('the segment tree gives the same answers as the column loop', () => {
    for (let seed = 1; seed <= 40; seed++) {
        const random = createRandom(seed)
        const tree = new ArrayAreas()
        const loop = new ColumnLoopAreas()
        const span = seed % 4 === 0 ? COLUMNS : seed % 3 === 0 ? 40 : 600
        let row = 0
        for (let step = 0; step < 1500; step++) {
            row += Math.floor(random() * 3)
            const column = Math.floor(random() * (span + 2)) % (COLUMNS + 3)
            if (random() < 0.5) {
                assert.equal(tree.formulaProblem(row, column) !== undefined, loop.formulaProblem(row, column), `seed ${seed} step ${step} check`)
                continue
            }
            const firstColumn = Math.min(column, COLUMNS - 1)
            const width = random() < 0.2 ? COLUMNS : 1 + Math.floor(random() * 30)
            const bounds = { firstColumn, firstRow: row, lastColumn: Math.min(COLUMNS - 1, firstColumn + width - 1), lastRow: row + Math.floor(random() * 6) }
            assert.equal(tree.claim(bounds) === undefined, loop.claim(bounds), `seed ${seed} step ${step} claim`)
        }
    }
})

async function bestOf(runs: number, work: () => void | Promise<void>): Promise<number> {
    let best = Infinity
    for (let run = 0; run < runs; run++) {
        const start = process.hrtime.bigint()
        await work()
        best = Math.min(best, Number(process.hrtime.bigint() - start) / 1e6)
    }
    return best
}

test('a range over all columns costs about the same as a range of one cell', async () => {
    const claimAll = (width: number) => () => {
        const areas = new ArrayAreas()
        for (let row = 0; row < 100000; row++) {
            areas.formulaProblem(row, 0)
            areas.claim({ firstColumn: 0, firstRow: row, lastColumn: width - 1, lastRow: row })
        }
    }
    const narrow = await bestOf(5, claimAll(1))
    const wide = await bestOf(5, claimAll(COLUMNS))
    assert.ok(wide < narrow * 6 + 50, `wide ${wide.toFixed(0)} ms, narrow ${narrow.toFixed(0)} ms`)
})

async function readTime(source: Buffer | string, formulas: boolean): Promise<number> {
    return bestOf(5, async () => {
        for await (const row of readRows(source, { formulas })) void row
    })
}

test('reading an array formula over each full row stays near the time without formulas (.xlsx)', async () => {
    let rows = ''
    for (let row = 1; row <= 65536; row++) rows += `<row r="${row}"><c r="A${row}"><f t="array" ref="A${row}:XFD${row}">1</f><v>1</v></c></row>`
    const file = buildXlsx(sheetXml(rows), { level: 0 })
    const off = await readTime(file, false)
    const on = await readTime(file, true)
    assert.ok(on < off * 6 + 50, `on ${on.toFixed(0)} ms, off ${off.toFixed(0)} ms`)
})

test('reading an array formula over each full row stays near the time without formulas (SpreadsheetML)', async () => {
    let rows = ''
    for (let row = 1; row <= 65536; row++) rows += `<Row><Cell ss:Formula="=1" ss:ArrayRange="RC:RC[16383]"><Data ss:Type="Number">1</Data></Cell></Row>`
    const file = spreadsheetMl(worksheet(rows))
    const off = await readTime(file, false)
    const on = await readTime(file, true)
    assert.ok(on < off * 6 + 50, `on ${on.toFixed(0)} ms, off ${off.toFixed(0)} ms`)
})

test('an array range over a full row blocks a formula in the next row it covers', async () => {
    const rows = '<row r="1"><c r="A1"><f t="array" ref="A1:XFD2">1</f><v>1</v></c></row><row r="2"><c r="B2"><f>1</f><v>1</v></c></row>'
    await assert.rejects(async () => {
        for await (const row of readRows(buildXlsx(sheetXml(rows)), { formulas: true })) void row
    }, /inside the range of an array formula/)
})
