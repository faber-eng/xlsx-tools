import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import fc from 'fast-check'
import { readRows, SheetRowLimitError } from '../index'
import { CellInput, LayoutTarget, RowInput, TableLayout } from '../src/table-layout'
import { runs, written } from './support/properties'

async function rowNumbers(rows: RowInput[], maxRows?: number): Promise<[number, unknown][]> {
    const file = await written({ maxRows }, writer => writer.writeRows(rows))
    const found: [number, unknown][] = []
    for await (const row of readRows(file)) {
        const texts = row.values.filter(value => value !== null)
        if (texts.length > 0) found.push([row.number, texts])
    }
    return found
}

class Recorder implements LayoutTarget {
    row = 1
    readonly rows: number[] = []
    readonly merges: number[][] = []

    writeRow(): void {
        this.rows.push(this.row++)
    }

    skipRows(count: number): void {
        this.row += count
    }

    addMerge(...merge: number[]): void {
        this.merges.push(merge)
    }
}

test('skipRows skips all its rows when a rowspan ends before them', async () => {
    for (const rowspan of [1, 2, 3, 6]) {
        for (const skipRows of [0, 1, 2, 3, 5, 9]) {
            const rows = [{ cells: [{ value: 'a', rowspan }] }, { skipRows, cells: [{ value: 'b' }] }, { cells: [{ value: 'c' }] }]
            const next = 2 + skipRows
            assert.deepEqual(await rowNumbers(rows), [[1, ['a']], [next, ['b']], [next + 1, ['c']]], `rowspan ${rowspan}, skipRows ${skipRows}`)
        }
    }
})

test('skipRows with rowspans of different heights gives the same rows with and without waits', async () => {
    const first: CellInput[] = [{ value: 'a', rowspan: 4 }, { value: 'b', rowspan: 2, colspan: 2 }, { value: 'c' }]
    for (let skipRows = 0; skipRows <= 8; skipRows++) {
        const rows: RowInput[] = [{ cells: first }, { skipRows, cells: [{ value: 'd' }] }]
        const direct = new Recorder()
        const paced = new Recorder()
        const directLayout = new TableLayout(direct)
        const pacedLayout = new TableLayout(paced)
        for (const row of rows) {
            directLayout.addRow(row)
            await pacedLayout.addRowPaced(row, () => Promise.resolve())
        }
        directLayout.finish()
        pacedLayout.finish()
        assert.equal(direct.row, skipRows + 3)
        assert.equal(direct.rows[direct.rows.length - 1], skipRows + 2)
        assert.deepEqual([paced.row, paced.rows, paced.merges], [direct.row, direct.rows, direct.merges])
    }
})

test('the skipped rows after a rowspan count toward the row limit', async () => {
    const rows = (skipRows: number): RowInput[] => [{ cells: [{ value: 'a', rowspan: 3 }] }, { skipRows, cells: [{ value: 'b' }] }]
    assert.deepEqual(await rowNumbers(rows(98), 100), [[1, ['a']], [100, ['b']]])
    await assert.rejects(rowNumbers(rows(99), 100), SheetRowLimitError)
})

test('a header row after skipRows keeps the types and formats of the columns', async () => {
    for (const rowspan of [1, 3]) {
        for (const skipRows of [0, 1, 2, 5]) {
            const header: CellInput = { value: 'Day', type: 'date', rowspan, style: { numberFormat: 'yyyy/mm/dd' } }
            const data = '2026-01-02'
            const rows: RowInput[] = [
                { header: true, cells: [header, { value: 'Group' }] },
                { header: true, skipRows, cells: rowspan > skipRows + 1 ? [{ value: 'Name' }] : [{ value: '' }, { value: 'Name' }] },
                { cells: rowspan > skipRows + 2 ? [{ value: 'x' }] : [{ value: data }, { value: 'x' }] },
                { cells: [{ value: data }, { value: 'y' }] }
            ]
            const file = await written({}, writer => writer.writeRows(rows))
            const found = await readRows(file).toArray()
            const last = found[found.length - 1]
            assert.ok(last.values[0] instanceof Date, `rowspan ${rowspan}, skipRows ${skipRows}: ${String(last.values[0])}`)
        }
    }
})

test('a header row after an empty row of the user starts new column formats', async () => {
    const file = await written({}, writer => writer.writeRows([
        { header: true, cells: [{ value: 'Day', type: 'date', rowspan: 3 }, { value: 'Group' }] },
        { cells: [] },
        { header: true, cells: [{ value: 'Name' }] },
        { cells: [{ value: '2026-01-02' }, { value: 'x' }] }
    ]))
    const found = await readRows(file).toArray()
    assert.equal(found[found.length - 1].values[0], '2026-01-02')
})

test('each row comes directly after the skipped rows, with all rowspans', async () => {
    const cell = fc.record({ rowspan: fc.integer({ min: 1, max: 5 }), colspan: fc.integer({ min: 1, max: 2 }) })
    const row = fc.record({ skipRows: fc.nat(7), spans: fc.array(cell, { minLength: 1, maxLength: 4 }) })
    await fc.assert(fc.asyncProperty(fc.array(row, { minLength: 1, maxLength: 12 }), async rows => {
        const expected: [number, unknown][] = []
        let number = 0
        const input: RowInput[] = []
        for (const [index, { skipRows, spans }] of rows.entries()) {
            number += skipRows + 1
            expected.push([number, spans.map(() => `row ${index}`)])
            input.push({ skipRows, cells: spans.map(span => ({ value: `row ${index}`, ...span })) })
        }
        assert.deepEqual(await rowNumbers(input), expected)
    }), runs(200))
})
