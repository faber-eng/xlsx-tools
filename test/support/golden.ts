import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { SheetModel } from './read-xlsx'

const fixedDefects: Record<string, (golden: SheetModel) => void> = {
    'multi-level-header': golden => {
        golden.columnWidths[0] = golden.columnWidths[1]
    },
    styles: golden => {
        const mediumBorderCell = golden.rows[0].cells[0].style!
        for (const side of ['left', 'right', 'top', 'bottom'] as const) mediumBorderCell.border[side].color = '333333'
        golden.rows[2].cells[1].style!.font.color = '0A141E'
    }
}

function removeDefaultWhiteFill(golden: SheetModel): void {
    for (const row of golden.rows) {
        for (const cell of row.cells) {
            if (cell.style?.fill === 'FFFFFF') cell.style.fill = null
        }
    }
}

export function readGolden(name: string): SheetModel {
    const golden: SheetModel = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'golden', `${name}.json`), 'utf8'))
    removeDefaultWhiteFill(golden)
    fixedDefects[name]?.(golden)
    return golden
}

export function assertMatchesGolden(actual: SheetModel, name: string): void {
    const expected = readGolden(name)
    assert.deepEqual(actual.columnWidths, expected.columnWidths)
    assert.deepEqual([...actual.merges].sort(), [...expected.merges].sort())
    assert.equal(actual.rows.length, expected.rows.length)
    actual.rows.forEach((row, index) => {
        const expectedRow = expected.rows[index]
        assert.equal(row.index, expectedRow.index)
        assert.ok(Math.abs((row.height ?? 0) - (expectedRow.height ?? 0)) < 1e-9, `height of row ${row.index}`)
        assert.deepEqual(row.cells, expectedRow.cells, `cells of row ${row.index}`)
    })
}
