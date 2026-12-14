import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as path from 'path'
import { openWorkbook } from '../index'
import type { ReadOptions } from '../index'
import { rowsOf } from './support/text-helpers'

const fixtures = path.join(__dirname, 'fixtures', 'read', 'text')

interface Row {
    number: number
    values: unknown[]
}

function withoutEmptyRows(rows: Row[]): Row[] {
    const kept: Row[] = []
    for (let index = 0; index < rows.length; index++) if (rows[index].values.length > 0) kept.push(rows[index])
    return kept
}

function normalizedLineBreaks(rows: Row[]): Row[] {
    for (let index = 0; index < rows.length; index++) {
        const values = rows[index].values
        for (let column = 0; column < values.length; column++) {
            if (typeof values[column] === 'string') values[column] = (values[column] as string).replace(/\r\n/g, '\n')
        }
    }
    return rows
}

async function assertSame(name: string, options: ReadOptions): Promise<void> {
    const xml = await openWorkbook(path.join(fixtures, `${name}.xml`))
    const names = xml.sheets.map(sheet => sheet.name)
    const states = xml.sheets.map(sheet => sheet.state)
    await xml.close()
    const xlsx = await openWorkbook(path.join(fixtures, `${name}.xlsx`))
    assert.deepEqual(xlsx.sheets.map(sheet => sheet.name), names)
    assert.deepEqual(xlsx.sheets.map(sheet => sheet.state), states)
    await xlsx.close()
    for (let index = 0; index < names.length; index++) {
        const fromXml = normalizedLineBreaks(withoutEmptyRows(await rowsOf(path.join(fixtures, `${name}.xml`), names[index], options)))
        const fromXlsx = normalizedLineBreaks(withoutEmptyRows(await rowsOf(path.join(fixtures, `${name}.xlsx`), names[index], options)))
        assert.deepEqual(fromXml, fromXlsx, `${name} ${names[index]} ${JSON.stringify(options)}`)
        assert.ok(fromXml.length > 0)
    }
}

test('SpreadsheetML gives the same rows as .xlsx', async () => {
    for (const options of [{}, { dates: false }, { dateTimeZone: 'utc' as const }, { dates: false, dateTimeZone: 'utc' as const }]) {
        await assertSame('excel-2003', options)
    }
})

test('SpreadsheetML 1904 gives the same rows as .xlsx', async () => {
    for (const options of [{}, { dates: false }, { dateTimeZone: 'utc' as const }]) await assertSame('excel-2003-1904', options)
})

test('Excel tab text gives the same values as .xlsx for text and numbers', async () => {
    const fromTab = await rowsOf(path.join(fixtures, 'excel-tab.txt'))
    const fromXlsx = await rowsOf(path.join(fixtures, 'excel-2003.xlsx'), 'Data', { dates: false })
    for (const row of [1, 2]) {
        const tab = fromTab[row - 1].values
        const xlsx = fromXlsx.find(item => item.number === row)?.values ?? []
        assert.equal(tab.length, xlsx.length)
        for (let column = 0; column < tab.length; column++) {
            if (typeof xlsx[column] === 'string' && !String(tab[column]).includes('?')) assert.equal(String(tab[column]).replace(/\r\n/g, '\n'), String(xlsx[column]).replace(/\r\n/g, '\n'))
        }
    }
    assert.equal(fromTab[0].values[4], 'café')
    assert.equal(fromTab[1].values[0], 1)
    assert.equal(fromTab[1].values[2], 123.45)
})
