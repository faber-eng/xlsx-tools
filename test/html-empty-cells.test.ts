import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { readRows } from '../index'
import './support/late-code'
import { assertWithin, startClock } from './support/cpu-time'

const FAST_MS = 1000

function emptyWideCells(rows: number): Buffer {
    return Buffer.from('<table>' + ('<tr>' + '<td colspan=1000>'.repeat(16)).repeat(rows) + '</table>')
}

function coveredThenEmptyRows(rows: number): Buffer {
    return Buffer.from('<table><tr>' + '<td rowspan="65534" colspan="1000"></td>'.repeat(16) + '<td>x</td>' + '<tr><td>'.repeat(rows) + '</table>')
}

async function readAll(source: Buffer, options: { maxCells?: number } = {}): Promise<unknown[][]> {
    const rows: unknown[][] = []
    for await (const row of readRows(source, options)) rows.push(row.values)
    return rows
}

for (const [name, source, rows] of [
    ['empty cells with colspan', emptyWideCells(2000), 2000],
    ['empty cells under covered columns', coveredThenEmptyRows(2000), 2001]
] as [string, Buffer, number][]) {
    test(`${name} read fast, with maxCells set`, async () => {
        const clock = startClock()
        const result = await readAll(source, { maxCells: 1000000 })
        assert.equal(result.length, rows)
        assertWithin(clock(), FAST_MS)
    })
}

test('the 539 KB file of empty cells ends fast, and each row without a cell counts as one slot', async () => {
    const clock = startClock()
    assert.equal((await readAll(emptyWideCells(2000), { maxCells: 2000 })).length, 2000)
    await assert.rejects(readAll(emptyWideCells(2000), { maxCells: 1999 }), { code: 'LIMIT', message: /maxCells/ })
    assertWithin(clock(), FAST_MS)
})

test('covered columns then empty rows stop fast at maxCells', async () => {
    const clock = startClock()
    await assert.rejects(readAll(coveredThenEmptyRows(20000), { maxCells: 1000 }), { code: 'LIMIT', message: /maxCells/ })
    assertWithin(clock(), FAST_MS)
})

test('maxCells fires when a non-empty cell hands out real slots', async () => {
    const source = Buffer.from('<table>' + '<tr><td colspan=1000><td>x'.repeat(50) + '</table>')
    await assert.rejects(readAll(source, { maxCells: 1000 }), { code: 'LIMIT', message: /maxCells/ })
})

test('empty cells move the column and a later value pads the row', async () => {
    const source = Buffer.from('<table><tr><td><td colspan=3><td>a<tr><td><td></table>')
    assert.deepEqual(await readAll(source), [[null, null, null, null, 'a'], []])
})

function randomGenerator(seed: number): () => number {
    let state = seed
    return () => {
        state = (Math.imul(state, 1664525) + 1013904223) >>> 0
        return state / 4294967296
    }
}

test('rowspan and colspan layout equals a plain model on random tables', async () => {
    const random = randomGenerator(7)
    for (let table = 0; table < 300; table++) {
        const rowCount = 1 + Math.floor(random() * 8)
        const covered: number[] = new Array(40).fill(0)
        const expected: (string | null)[][] = []
        let html = '<table>'
        for (let row = 1; row <= rowCount; row++) {
            html += '<tr>'
            const values: (string | null)[] = []
            let column = 0
            const cells = Math.floor(random() * 5)
            for (let cell = 0; cell < cells; cell++) {
                while (column < 40 && covered[column] >= row) column++
                const colspan = 1 + Math.floor(random() * 4)
                const rowspan = 1 + Math.floor(random() * 4)
                const text = random() < 0.4 ? '' : `r${row}c${cell}`
                html += `<td colspan=${colspan} rowspan=${rowspan}>${text}`
                if (text !== '') {
                    while (values.length < column) values.push(null)
                    values.push(text)
                }
                for (let index = column; index < column + colspan; index++) if (rowspan > 1) covered[index] = row + rowspan - 1
                column += colspan
            }
            while (values.length > 0 && values[values.length - 1] === null) values.pop()
            expected.push(values)
        }
        const actual = await readAll(Buffer.from(html + '</table>'))
        assert.deepEqual(actual, expected)
    }
})
