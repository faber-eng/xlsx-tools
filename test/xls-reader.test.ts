import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable, Writable } from 'stream'
import { openWorkbook, readObjects, readRows, xlsxToCsv, xlsxToJson } from '../index'
import type { ReadRow, ReadRowsOptions, XlsxSource } from '../index'
import { buildXlsx, sheetXml } from './support/build-xlsx'
import {
    EOF_RECORD, SstString, XlsSpec, bofRecord, biffRecord, buildXls, cell, encodeRk, sstRecords, xlUnicodeString
} from './support/build-xls'

function xls(records: Buffer[], spec: Partial<XlsSpec> = {}): Buffer {
    return buildXls({ sheets: [{ name: 'Data', records }], ...spec })
}

async function rowsOf(source: XlsxSource, options: ReadRowsOptions = {}): Promise<ReadRow[]> {
    const rows: ReadRow[] = []
    for await (const row of readRows(source, options)) rows.push(row)
    return rows
}

async function valuesOf(source: XlsxSource, options: ReadRowsOptions = {}): Promise<unknown[][]> {
    const rows = await rowsOf(source, options)
    return rows.map(row => row.values)
}

function cellHeader(row: number, col: number, xf = 0): Buffer {
    const header = Buffer.alloc(6)
    header.writeUInt16LE(row, 0)
    header.writeUInt16LE(col, 2)
    header.writeUInt16LE(xf, 4)
    return header
}

function temporaryFile(name: string, content: Buffer): string {
    const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-xls-')), name)
    fs.writeFileSync(file, content)
    return file
}

const fixtures = path.join(__dirname, 'fixtures', 'read')

test('openWorkbook reads an .xls file and gives format xls', async () => {
    const workbook = await openWorkbook(xls([cell.number(0, 0, 7)]))
    try {
        assert.equal(workbook.format, 'xls')
        assert.deepEqual(workbook.sheets, [{ name: 'Data', index: 0, state: 'visible', type: 'worksheet' }])
    } finally {
        await workbook.close()
    }
    const zip = await openWorkbook(buildXlsx(sheetXml('<row r="1"><c r="A1"><v>1</v></c></row>')))
    assert.equal(zip.format, 'xlsx')
    await zip.close()
})

test('readRows and readObjects accept an .xls file path, Buffer, Uint8Array and Readable', async () => {
    const file = xls([cell.label(0, 0, 'name'), cell.label(0, 1, 'qty'), cell.label(1, 0, 'apple'), cell.number(1, 1, 3)])
    const target = temporaryFile('input.xls', file)
    const expectedRows = [['name', 'qty'], ['apple', 3]]
    const sources: XlsxSource[] = [target, file, new Uint8Array(file), Readable.from([file.subarray(0, 700), file.subarray(700)])]
    for (const source of sources) {
        const rows = await valuesOf(source instanceof Readable ? source : source)
        assert.deepEqual(rows, expectedRows)
    }
    const objects: unknown[] = []
    for await (const object of readObjects(file)) objects.push(object)
    assert.deepEqual(objects, [{ name: 'apple', qty: 3 }])
})

test('sheets lists worksheets, chart and macro sheets in tab order with their state', async () => {
    const file = buildXls({
        sheets: [
            { name: 'First', records: [] },
            { name: 'Second', state: 1, records: [] },
            { name: 'Chart', dt: 2, state: 2, records: [] },
            { name: 'Macro', dt: 1, records: [] },
            { name: 'Last', records: [cell.number(0, 0, 1)] }
        ]
    })
    const workbook = await openWorkbook(file)
    try {
        assert.deepEqual(workbook.sheets, [
            { name: 'First', index: 0, state: 'visible', type: 'worksheet' },
            { name: 'Second', index: 1, state: 'hidden', type: 'worksheet' },
            { name: 'Chart', index: 2, state: 'veryHidden', type: 'chartsheet' },
            { name: 'Macro', index: 3, state: 'visible', type: 'other' },
            { name: 'Last', index: 4, state: 'visible', type: 'worksheet' }
        ])
        const rows: unknown[] = []
        for await (const row of workbook.rows('Last')) rows.push(row.values)
        assert.deepEqual(rows, [[1]])
    } finally {
        await workbook.close()
    }
})

test('a VBA module entry is not listed', async () => {
    const file = buildXls({ sheets: [{ name: 'Sheet1', records: [] }, { name: 'Module1', dt: 6, records: [] }, { name: 'Sheet2', records: [] }] })
    const workbook = await openWorkbook(file)
    try {
        assert.deepEqual(workbook.sheets.map(sheet => sheet.name), ['Sheet1', 'Sheet2'])
        assert.deepEqual(workbook.sheets.map(sheet => sheet.index), [0, 1])
    } finally {
        await workbook.close()
    }
})

test('rows on a chart sheet fails with UNSUPPORTED', async () => {
    const file = buildXls({ sheets: [{ name: 'Data', records: [] }, { name: 'Chart', dt: 2, records: [] }, { name: 'Macro', dt: 1, records: [] }] })
    await assert.rejects(rowsOf(file, { sheet: 'Chart' }), (error: { code: string, message: string }) =>
        error.code === 'UNSUPPORTED' && error.message === 'The sheet "Chart" is a chart sheet. It has no rows.')
    await assert.rejects(rowsOf(file, { sheet: 'Macro' }), (error: { code: string, message: string }) =>
        error.code === 'UNSUPPORTED' && /The sheet "Macro" is not a worksheet\./.test(error.message))
})

test('LABELSST gives the shared string', async () => {
    const file = xls([cell.labelSst(0, 0, 1), cell.labelSst(0, 1, 0)], { sst: sstRecords(['alpha', 'beta']) })
    assert.deepEqual(await valuesOf(file), [['beta', 'alpha']])
})

test('LABEL and RSTRING give their text', async () => {
    const rich = biffRecord(0x00d6, Buffer.concat([cellHeader(0, 1), xlUnicodeString('rich'), Buffer.from([1, 0, 0, 0, 0, 0])]))
    assert.deepEqual(await valuesOf(xls([cell.label(0, 0, 'plain'), rich])), [['plain', 'rich']])
})

test('a compressed and an uncompressed string give the same text', async () => {
    const compressed = biffRecord(0x0204, Buffer.concat([cellHeader(0, 0), xlUnicodeString('café', { high: false })]))
    const uncompressed = biffRecord(0x0204, Buffer.concat([cellHeader(0, 1), xlUnicodeString('café', { high: true })]))
    assert.deepEqual(await valuesOf(xls([compressed, uncompressed])), [['café', 'café']])
})

test('an SST string split across CONTINUE with a new flag byte decodes', async () => {
    const counts = Buffer.alloc(8)
    counts.writeUInt32LE(2, 0)
    counts.writeUInt32LE(2, 4)
    const header = Buffer.from([6, 0, 0])
    const first = biffRecord(0x00fc, Buffer.concat([counts, header, Buffer.from('abc', 'latin1')]))
    const second = biffRecord(0x003c, Buffer.concat([Buffer.from([1]), Buffer.from('def', 'utf16le'), xlUnicodeString('tail')]))
    const file = xls([cell.labelSst(0, 0, 0), cell.labelSst(0, 1, 1)], { sst: [first, second] })
    assert.deepEqual(await valuesOf(file), [['abcdef', 'tail']])

    const strings: (string | SstString)[] = ['a'.repeat(120), { text: 'é日本'.repeat(40), high: true }, 'tail']
    const generated = xls([cell.labelSst(0, 0, 0), cell.labelSst(0, 1, 1), cell.labelSst(0, 2, 2)], { sst: sstRecords(strings, { maxRecordBytes: 64 }) })
    assert.deepEqual(await valuesOf(generated), [['a'.repeat(120), 'é日本'.repeat(40), 'tail']])
})

test('an SST string header split across CONTINUE decodes', async () => {
    for (let split = 1; split <= 2; split++) {
        const sst = sstRecords(['one', 'two', { text: 'three', runs: 2 }], { splitInHeader: split })
        assert.ok(sst.length >= 2)
        const file = xls([cell.labelSst(0, 0, 0), cell.labelSst(0, 1, 1), cell.labelSst(0, 2, 2)], { sst })
        assert.deepEqual(await valuesOf(file), [['one', 'two', 'three']])
    }
})

test('rich text runs and phonetic data across CONTINUE are skipped', async () => {
    const strings: (string | SstString)[] = [{ text: 'rich text', runs: 40, ext: 150 }, 'after', { text: '日本', high: true, ext: 90 }, 'end']
    const file = xls([0, 1, 2, 3].map(index => cell.labelSst(0, index, index)), { sst: sstRecords(strings, { maxRecordBytes: 50 }) })
    assert.deepEqual(await valuesOf(file), [['rich text', 'after', '日本', 'end']])
})

function floatRk(value: number, scaled: boolean): number {
    const bytes = Buffer.alloc(8)
    bytes.writeDoubleLE(value, 0)
    return ((bytes.readUInt32LE(4) & 0xfffffffc) | (scaled ? 1 : 0)) >>> 0
}

test('RK gives integers, x100 integers, floats and x100 floats', async () => {
    const records = [
        cell.rk(0, 0, encodeRk(5) as number),
        cell.rk(0, 1, encodeRk(-7) as number),
        cell.rk(0, 2, encodeRk(123.45) as number),
        cell.rk(0, 3, encodeRk(-0.5) as number),
        cell.rk(0, 4, floatRk(1.5, false)),
        cell.rk(0, 5, floatRk(1.5, true)),
        cell.rk(0, 6, encodeRk(536870911) as number)
    ]
    assert.deepEqual(await valuesOf(xls(records)), [[5, -7, 123.45, -0.5, 1.5, 0.015, 536870911]])
})

test('MULRK gives each cell with its own style', async () => {
    const file = xls([cell.mulRk(0, 1, [{ rk: encodeRk(44270) as number, xf: 1 }, { rk: encodeRk(44270) as number, xf: 0 }])], { xfFormats: [0, 14] })
    assert.deepEqual(await valuesOf(file, { dateTimeZone: 'utc' }), [[null, new Date(Date.UTC(2021, 2, 15)), 44270]])
})

test('NUMBER gives the number', async () => {
    assert.deepEqual(await valuesOf(xls([cell.number(0, 0, 3.14159), cell.number(0, 1, -1e-10), cell.number(0, 2, 1e15)])), [[3.14159, -1e-10, 1e15]])
})

test('BOOLERR gives a boolean or the error text', async () => {
    const records = [
        cell.boolErr(0, 0, 1, false), cell.boolErr(0, 1, 0, false), cell.boolErr(0, 2, 0x07, true), cell.boolErr(0, 3, 0x2a, true),
        cell.boolErr(0, 4, 0x00, true), cell.boolErr(0, 5, 0x0f, true), cell.boolErr(0, 6, 0x17, true), cell.boolErr(0, 7, 0x1d, true),
        cell.boolErr(0, 8, 0x24, true), cell.boolErr(0, 9, 0x2b, true), cell.boolErr(0, 10, 0x55, true)
    ]
    assert.deepEqual(await valuesOf(xls(records)), [[true, false, '#DIV/0!', '#N/A', '#NULL!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#GETTING_DATA', '#N/A']])
})

test('FORMULA gives the cached number, string, empty string, boolean and error', async () => {
    const records = [
        cell.formulaNumber(0, 0, 3),
        cell.formulaSpecial(0, 1, 0), ...cell.stringResult('abc'),
        cell.formulaSpecial(0, 2, 3),
        cell.formulaSpecial(0, 3, 1, 1),
        cell.formulaSpecial(0, 4, 2, 0x07)
    ]
    assert.deepEqual(await valuesOf(xls(records)), [[3, 'abc', '', true, '#DIV/0!']])
})

test('a formula string result across CONTINUE decodes', async () => {
    const text = 'split result é text'
    const records = [cell.formulaSpecial(0, 0, 0), ...cell.stringResult(text, [4, 9]), cell.number(0, 1, 2)]
    assert.deepEqual(await valuesOf(xls(records)), [[text, 2]])
    const wide = [cell.formulaSpecial(0, 0, 0), ...cell.stringResult('日本語文', [2]), cell.number(0, 1, 2)]
    assert.deepEqual(await valuesOf(xls(wide)), [['日本語文', 2]])
})

test('SHRFMLA between FORMULA and STRING keeps the string result', async () => {
    const shared = biffRecord(0x04bc, Buffer.alloc(12))
    const array = biffRecord(0x0221, Buffer.alloc(14))
    const records = [cell.formulaSpecial(0, 0, 0), shared, array, ...cell.stringResult('kept'), cell.number(0, 1, 2)]
    assert.deepEqual(await valuesOf(xls(records)), [['kept', 2]])
})

test('a formula string without a STRING record gives null', async () => {
    assert.deepEqual(await valuesOf(xls([cell.formulaSpecial(0, 0, 0), cell.number(0, 1, 5)])), [[null, 5]])
    assert.deepEqual(await valuesOf(xls([cell.formulaSpecial(0, 0, 0)])), [[]])
})

test('a built-in date format gives a Date', async () => {
    const file = xls([cell.number(0, 0, 44270, 1), cell.number(0, 1, 44270.75, 2), cell.number(0, 2, 44270, 3)], { xfFormats: [0, 14, 22, 2] })
    assert.deepEqual(await valuesOf(file, { dateTimeZone: 'utc' }), [[new Date(Date.UTC(2021, 2, 15)), new Date(Date.UTC(2021, 2, 15, 18)), 44270]])
})

test('a custom date format gives a Date, also when FORMAT comes after the XF', async () => {
    const formats = [{ id: 164, code: 'yyyy-mm-dd' }, { id: 165, code: '0.00" days"' }]
    for (const formatsAfterXf of [false, true]) {
        const file = xls([cell.number(0, 0, 44270, 1), cell.number(0, 1, 44270, 2)], { formats, xfFormats: [0, 164, 165], formatsAfterXf })
        assert.deepEqual(await valuesOf(file, { dateTimeZone: 'utc' }), [[new Date(Date.UTC(2021, 2, 15)), 44270]])
    }
})

test('a style XF index in a cell is counted with all XF records', async () => {
    const xfFormats = [0, 0, 0, 0, 0, 14]
    const file = xls([cell.number(0, 0, 44270, 5), cell.number(0, 1, 44270, 4)], { xfFormats })
    assert.deepEqual(await valuesOf(file, { dateTimeZone: 'utc' }), [[new Date(Date.UTC(2021, 2, 15)), 44270]])
})

test('dates false gives the serial number', async () => {
    assert.deepEqual(await valuesOf(xls([cell.number(0, 0, 44270, 1)], { xfFormats: [0, 14] }), { dates: false }), [[44270]])
})

test('DATEMODE 1904 shifts the dates', async () => {
    const records = [cell.number(0, 0, 0, 1)]
    assert.deepEqual(await valuesOf(xls(records, { xfFormats: [0, 14], date1904: true }), { dateTimeZone: 'utc' }), [[new Date(Date.UTC(1904, 0, 1))]])
    assert.deepEqual(await valuesOf(xls([cell.number(0, 0, 1000, 1)], { xfFormats: [0, 14] }), { dateTimeZone: 'utc' }), [[new Date(Date.UTC(1902, 8, 26))]])
})

test('dateTimeZone utc gives UTC dates', async () => {
    const file = xls([cell.number(0, 0, 44270.5, 1)], { xfFormats: [0, 22] })
    assert.deepEqual(await valuesOf(file, { dateTimeZone: 'utc' }), [[new Date(Date.UTC(2021, 2, 15, 12))]])
    assert.deepEqual(await valuesOf(file, { dateTimeZone: 'local' }), [[new Date(2021, 2, 15, 12)]])
})

test('BLANK and MULBLANK give no value', async () => {
    const records = [cell.blank(0, 0), cell.mulBlank(0, 1, 2), cell.number(0, 3, 5), cell.mulBlank(1, 0, 3)]
    assert.deepEqual(await rowsOf(xls(records)), [{ number: 1, values: [null, null, null, 5] }, { number: 2, values: [] }])
})

test('a ROW record without cells gives an empty row, as in .xlsx', async () => {
    assert.deepEqual(await rowsOf(xls([cell.row(0), cell.row(1), cell.number(0, 0, 1), cell.row(3)])), [
        { number: 1, values: [1] }, { number: 2, values: [] }, { number: 4, values: [] }
    ])
})

test('blankRows fills the missing rows', async () => {
    const file = xls([cell.number(1, 0, 1), cell.number(4, 0, 2)])
    assert.deepEqual((await rowsOf(file)).map(row => row.number), [2, 5])
    assert.deepEqual(await rowsOf(file, { blankRows: true }), [
        { number: 1, values: [] }, { number: 2, values: [1] }, { number: 3, values: [] }, { number: 4, values: [] }, { number: 5, values: [2] }
    ])
})

test('trailing empty cells are removed', async () => {
    assert.deepEqual(await valuesOf(xls([cell.number(0, 0, 1), cell.blank(0, 5)])), [[1]])
})

test('cells out of column order in one row are placed by column', async () => {
    assert.deepEqual(await valuesOf(xls([cell.number(0, 2, 3), cell.number(0, 0, 1)])), [[1, null, 3]])
})

test('rows out of order inside the sort window come in order', async () => {
    const file = xls([cell.number(5, 0, 6), cell.number(1, 0, 2), cell.number(3, 0, 4), cell.number(1, 1, 22)])
    assert.deepEqual(await rowsOf(file), [{ number: 2, values: [2, 22] }, { number: 4, values: [4] }, { number: 6, values: [6] }])
})

test('the sort window of 1,024 rows moves over a long sheet', async () => {
    const count = 5000
    const records: Buffer[] = []
    for (let block = 0; block < count; block += 500) {
        for (let row = block + 499; row >= block; row--) records.push(cell.number(row, 0, row))
        for (let row = block - 500; row >= 0 && row < block; row++) records.push(cell.number(row, 1, -row))
    }
    for (let row = count - 500; row < count; row++) records.push(cell.number(row, 1, -row))
    const rows = await rowsOf(xls(records))
    assert.equal(rows.length, count)
    for (let row = 0; row < count; row++) assert.deepEqual(rows[row], { number: row + 1, values: [row, -row] })
})

test('the sort window keeps exactly the last 1,024 rows', async () => {
    const records: Buffer[] = []
    for (let row = 0; row <= 3000; row++) records.push(cell.number(row, 0, row))
    const rows = await rowsOf(xls([...records, cell.number(1977, 1, 7)]))
    assert.deepEqual(rows[1977], { number: 1978, values: [1977, 7] })
    await assert.rejects(rowsOf(xls([...records, cell.number(1976, 1, 7)])), /has a cell in row 1977 after row 1977\./)
})

test('the sort window starts again after a row block', async () => {
    const records: Buffer[] = []
    for (let row = 0; row < 1500; row++) records.push(cell.number(row, 0, row))
    records.push(cell.dbcell())
    for (let row = 1500; row < 3000; row++) records.push(cell.number(row, 0, row))
    const rows = await rowsOf(xls([...records, cell.number(1976, 1, 7)]))
    assert.equal(rows.length, 3000)
    for (let row = 0; row < rows.length; row++) assert.deepEqual(rows[row], { number: row + 1, values: row === 1976 ? [row, 7] : [row] })
    await assert.rejects(rowsOf(xls([...records, cell.number(1975, 1, 7)])), /has a cell in row 1976 after row 1976\./)
})

test('long texts make the sort window smaller, and short rows fill it again', async () => {
    const records: Buffer[] = []
    const columns = 40
    for (let row = 0; row < 1130; row++) {
        for (let column = 0; column < columns; column++) records.push(cell.labelSst(row, column, 0))
    }
    for (let row = 1130; row < 2129; row++) records.push(cell.number(row, 0, row))
    const spec = { sst: sstRecords(['x'.repeat(32767)]) }
    const options = { maxTextChars: Infinity }
    const rows = await rowsOf(xls([...records, cell.number(1105, columns, 7)], spec), options)
    assert.equal(rows.length, 2129)
    assert.equal(rows[1105].values[columns], 7)
    for (let row = 0; row < rows.length; row++) assert.equal(rows[row].number, row + 1)
    await assert.rejects(rowsOf(xls([...records, cell.number(1104, columns, 7)], spec), options), /has a cell in row 1105 after row 1105\./)
})

test('a second value for one cell replaces the first', async () => {
    assert.deepEqual(await valuesOf(xls([cell.number(0, 0, 1), cell.label(0, 0, 'second')])), [['second']])
})

test('an embedded chart substream in a worksheet is skipped', async () => {
    const records = [cell.number(0, 0, 1), bofRecord(0x0020), cell.number(0, 5, 99), cell.number(9, 0, 99), bofRecord(0x0020), cell.number(0, 6, 98), EOF_RECORD, EOF_RECORD, cell.number(1, 0, 2)]
    assert.deepEqual(await valuesOf(xls(records)), [[1], [2]])
})

test('merged cells are ignored', async () => {
    const merged = biffRecord(0x00e5, Buffer.from([1, 0, 0, 0, 0, 0, 2, 0, 0, 0]))
    assert.deepEqual(await valuesOf(xls([cell.label(0, 0, 'merged'), merged])), [['merged']])
})

test('CODEPAGE is ignored', async () => {
    const codepage = biffRecord(0x0042, Buffer.from([0xa4, 0x03]))
    const file = xls([cell.label(0, 0, 'café'), cell.labelSst(0, 1, 0)], { extraGlobals: [codepage], sst: sstRecords(['日本']) })
    assert.deepEqual(await valuesOf(file), [['café', '日本']])
})

test('readObjects uses the header row of an .xls sheet', async () => {
    const file = xls([cell.label(0, 0, 'id'), cell.label(0, 1, 'name'), cell.number(1, 0, 1), cell.label(1, 1, 'a'), cell.number(2, 0, 2)])
    const objects: unknown[] = []
    for await (const object of readObjects(file)) objects.push(object)
    assert.deepEqual(objects, [{ id: 1, name: 'a' }, { id: 2, name: null }])
})

test('the 65536th row and the 256th column are read', async () => {
    const rows = await rowsOf(xls([cell.number(0, 0, 1), cell.label(65535, 255, 'corner')]))
    assert.equal(rows.length, 2)
    assert.equal(rows[1].number, 65536)
    assert.equal(rows[1].values.length, 256)
    assert.equal(rows[1].values[255], 'corner')
})

test('maxSharedStringBytes stops a large SST and names the option', async () => {
    const strings: string[] = []
    for (let index = 0; index < 200; index++) strings.push(`string number ${index} `.repeat(10))
    const file = xls([cell.labelSst(0, 0, 0)], { sst: sstRecords(strings) })
    await assert.rejects(rowsOf(file, { maxSharedStringBytes: 1000 }), (error: { code: string, message: string }) =>
        error.code === 'LIMIT' && /maxSharedStringBytes/.test(error.message))
    assert.deepEqual(await valuesOf(file), [[strings[0]]])
})

function collectText(): { stream: Writable, text: () => string } {
    const parts: Buffer[] = []
    const stream = new Writable({ write(chunk, _encoding, callback) { parts.push(Buffer.from(chunk)); callback() } })
    return { stream, text: () => Buffer.concat(parts).toString('utf8') }
}

test('xlsxToCsv and xlsxToJson convert an .xls file', async () => {
    const file = xls([cell.label(0, 0, 'id'), cell.label(0, 1, 'name'), cell.number(1, 0, 1), cell.label(1, 1, 'a,b')])
    const csv = collectText()
    const summary = await xlsxToCsv(file, csv.stream)
    assert.equal(csv.text(), 'id,name\r\n1,"a,b"\r\n')
    assert.deepEqual(summary, { rows: 2, sheet: 'Data' })
    const json = collectText()
    await xlsxToJson(file, json.stream)
    assert.deepEqual(JSON.parse(json.text()), [{ id: 1, name: 'a,b' }])
})

test('a file with an .xlsx name and .xls content reads, and the reverse', async () => {
    const legacy = temporaryFile('legacy.xlsx', xls([cell.label(0, 0, 'old format')]))
    const modern = temporaryFile('modern.xls', buildXlsx(sheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>new format</t></is></c></row>')))
    assert.deepEqual(await valuesOf(legacy), [['old format']])
    assert.deepEqual(await valuesOf(modern), [['new format']])
    assert.deepEqual(await valuesOf(path.join(fixtures, 'excel.xls'), { sheet: 'Hidden' }), [['hidden sheet']])
})
