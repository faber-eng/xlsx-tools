import './support/own-temporary-folder'
import { after, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { createHash } from 'crypto'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { inspect } from 'util'
import { strFromU8, unzipSync } from 'fflate'
import { convertToBuffer, createXlsxWriter, csvToXlsx, html, jsonToXlsx, openTemplate, openWorkbook, SheetProtection, xlsToXlsx, XlsxWriter, XlsxWriterOptions } from '../index'
import { HtmlRowsBuilder, parseHtmlRows } from '../src/html-rows'
import { HtmlTokenizer } from '../src/html-tokenizer'
import { ProtectionHashes, PROTECTION_RANDOM } from '../src/sheet-protection'
import { EXCEL_MAX_CELL_STYLES, StyleRegistry } from '../src/style-registry'
import type { RowInput } from '../src/table-layout'
import { buildPackage, collect, CT, inline, MAIN_NS, rels, REL_NS, STYLES } from './support/build-template'
import { cpuTimed } from './support/cpu-time'
import { decryptFile } from './support/decrypt-encrypted'
import { colorPng } from './support/real-image'

const PASSWORD = 'Zq9 unique \u00e4 \u20ac \ud83d\udd11 sheet'
const SALT = Buffer.from('000102030405060708090a0b0c0d0e0f', 'hex')
const workFolder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-protection-'))
const unhandled: unknown[] = []
const onUnhandled = (reason: unknown): void => { unhandled.push(reason) }
process.on('unhandledRejection', onUnhandled)
const randomSalt = PROTECTION_RANDOM.salt

after(() => {
    process.off('unhandledRejection', onUnhandled)
    fs.rmSync(workFolder, { recursive: true, force: true })
})

async function countedSalts<T>(run: () => Promise<T>): Promise<{ result: T, derivations: number }> {
    let derivations = 0
    PROTECTION_RANDOM.salt = () => {
        derivations++
        return Buffer.from(SALT)
    }
    try {
        return { result: await run(), derivations }
    } finally {
        PROTECTION_RANDOM.salt = randomSalt
    }
}

/** The hash of sheet protection as ECMA-376 part 1, 18.3.1.85 says, without the code under test. */
function expectedHash(password: string, salt: Buffer, spinCount: number): string {
    let hash = createHash('sha512').update(salt).update(Buffer.from(password, 'utf16le')).digest()
    const number = Buffer.alloc(4)
    for (let round = 0; round < spinCount; round++) {
        number.writeUInt32LE(round, 0)
        hash = createHash('sha512').update(hash).update(number).digest()
    }
    return hash.toString('base64')
}

async function written(options: XlsxWriterOptions, run: (writer: XlsxWriter) => Promise<void>): Promise<Buffer> {
    const sink = collect()
    const writer = createXlsxWriter(sink.stream, options)
    await run(writer)
    await writer.end()
    return sink.buffer()
}

function oneRow(options: XlsxWriterOptions): Promise<Buffer> {
    return written(options, writer => writer.writeRows([{ cells: [{ value: 1 }] }]))
}

function part(file: Buffer, name: string): string {
    return strFromU8(unzipSync(file)[name])
}

function sheetXml(file: Buffer, sheet = 1): string {
    return part(file, `xl/worksheets/sheet${sheet}.xml`)
}

function protectionElement(file: Buffer, sheet = 1): string | undefined {
    return /<sheetProtection [^>]*\/>/.exec(sheetXml(file, sheet))?.[0]
}

function cellFormats(file: Buffer): string[] {
    const cellXfs = /<cellXfs count="\d+">(.*)<\/cellXfs>/s.exec(part(file, 'xl/styles.xml')) as RegExpExecArray
    return cellXfs[1].match(/<xf [^>]*\/>|<xf [^>]*>.*?<\/xf>/g) as string[]
}

/** The references of all cells of a sheet, and whether each of them is unlocked. */
function unlockedCells(file: Buffer, sheet = 1): Record<string, boolean> {
    const formats = cellFormats(file)
    const cells: Record<string, boolean> = {}
    for (const match of sheetXml(file, sheet).matchAll(/<c r="([A-Z]+\d+)" s="(\d+)"/g)) {
        cells[match[1]] = /<protection locked="0"\/>/.test(formats[Number(match[2])])
    }
    return cells
}

function unlockedReferences(file: Buffer, sheet = 1): string[] {
    return Object.entries(unlockedCells(file, sheet)).filter(([, unlocked]) => unlocked).map(([reference]) => reference)
}

const PLAIN_ELEMENT = '<sheetProtection sheet="1" objects="1" scenarios="1"/>'

test('true and an empty object protect without a password, false and undefined do not protect', async () => {
    for (const protection of [true, {}, { allow: {} }, { password: undefined, allow: undefined }]) {
        assert.equal(protectionElement(await oneRow({ protection })), PLAIN_ELEMENT)
    }
    const plain = await oneRow({})
    for (const protection of [false, undefined]) {
        const file = await oneRow({ protection })
        assert.equal(protectionElement(file), undefined)
        assert.deepEqual(unzipSync(file), unzipSync(plain))
    }
})

test('each name of allow changes its own attribute only', async () => {
    const attributes: Record<string, string> = {
        formatCells: 'formatCells="0"', formatColumns: 'formatColumns="0"', formatRows: 'formatRows="0"', insertColumns: 'insertColumns="0"',
        insertRows: 'insertRows="0"', insertHyperlinks: 'insertHyperlinks="0"', deleteColumns: 'deleteColumns="0"', deleteRows: 'deleteRows="0"',
        sort: 'sort="0"', autoFilter: 'autoFilter="0"', pivotTables: 'pivotTables="0"'
    }
    for (const [name, attribute] of Object.entries(attributes)) {
        const element = protectionElement(await oneRow({ protection: { allow: { [name]: true } } }))
        assert.equal(element, `<sheetProtection sheet="1" objects="1" scenarios="1" ${attribute}/>`, name)
        assert.equal(protectionElement(await oneRow({ protection: { allow: { [name]: false } } })), PLAIN_ELEMENT, name)
    }
    const element = async (allow: SheetProtection['allow']) => protectionElement(await oneRow({ protection: { allow } }))
    assert.equal(await element({ editObjects: true }), '<sheetProtection sheet="1" scenarios="1"/>')
    assert.equal(await element({ editScenarios: true }), '<sheetProtection sheet="1" objects="1"/>')
    assert.equal(await element({ selectLockedCells: false }), '<sheetProtection sheet="1" objects="1" scenarios="1" selectLockedCells="1"/>')
    assert.equal(await element({ selectUnlockedCells: false }), '<sheetProtection sheet="1" objects="1" scenarios="1" selectUnlockedCells="1"/>')
    assert.equal(await element({ selectLockedCells: true, selectUnlockedCells: true }), PLAIN_ELEMENT)
    assert.equal(await element({ pivotTables: true, selectUnlockedCells: false, autoFilter: true, sort: true, selectLockedCells: false, formatCells: true }),
        '<sheetProtection sheet="1" objects="1" scenarios="1" formatCells="0" selectLockedCells="1" sort="0" autoFilter="0" pivotTables="0" selectUnlockedCells="1"/>')
})

test('the password gives the hash of ECMA-376 with the number last, a new salt and 100,000 rounds', async () => {
    const salts = new Set<string>()
    for (const password of [PASSWORD, 'a', 'x'.repeat(255), 'VelvetSweatshop']) {
        const element = protectionElement(await oneRow({ protection: { password } })) as string
        const found = /^<sheetProtection algorithmName="SHA-512" hashValue="([^"]+)" saltValue="([^"]+)" spinCount="100000" sheet="1" objects="1" scenarios="1"\/>$/.exec(element) as RegExpExecArray
        assert.ok(found, element)
        const salt = Buffer.from(found[2], 'base64')
        assert.equal(salt.length, 16)
        assert.equal(found[1], expectedHash(password, salt, 100000))
        salts.add(found[2])
    }
    assert.equal(salts.size, 4)
})

test('a fixed salt gives the same element two times', async () => {
    const { result } = await countedSalts(async () => [await oneRow({ protection: { password: 'edit' } }), await oneRow({ protection: { password: 'edit' } })])
    assert.equal(protectionElement(result[0]), protectionElement(result[1]))
    assert.ok((protectionElement(result[0]) as string).includes(`saltValue="${SALT.toString('base64')}"`))
    assert.ok((protectionElement(result[0]) as string).includes(`hashValue="${expectedHash('edit', SALT, 100000)}"`))
})

test('a bad protection option is an error before the output opens', () => {
    const file = path.join(workFolder, 'bad.xlsx')
    const bad: [unknown, RegExp | { name: string, message: RegExp }][] = [
        [null, /protection must be true, false or an object/],
        ['yes', /protection must be true, false or an object/],
        [1, /protection must be true, false or an object/],
        [[], /protection must be true, false or an object/],
        [{ pasword: 'x' }, /protection has no setting "pasword"/],
        [{ allow: ['sort'] }, /protection\.allow must be an object/],
        [{ allow: true }, /protection\.allow must be an object/],
        [{ allow: null }, /protection\.allow must be an object/],
        [{ allow: { Sort: true } }, /protection\.allow has no action "Sort"/],
        [{ allow: { toString: true } }, /protection\.allow has no action "toString"/],
        [{ allow: { sort: 1 } }, /protection\.allow\.sort must be true or false/],
        [{ allow: { sort: 'false' } }, /protection\.allow\.sort must be true or false/],
        [{ allow: { sort: null } }, /protection\.allow\.sort must be true or false/]
    ]
    for (const [protection, expected] of bad) {
        assert.throws(() => createXlsxWriter(file, { protection } as XlsxWriterOptions), expected, inspect(protection))
    }
    for (const password of [null, '', 'x'.repeat(256), 5, 'a\ud800b']) {
        assert.throws(() => createXlsxWriter(file, { protection: { password } } as XlsxWriterOptions), { name: 'TypeError', message: /^protection\.password must/ }, inspect(password))
    }
    assert.throws(() => createXlsxWriter(file, { columns: [{ locked: 'no' as unknown as boolean }] }), /Column 1: locked must be true or false/)
    assert.equal(fs.existsSync(file), false)
    assert.deepEqual(fs.readdirSync(workFolder).filter(name => name.endsWith('.tmp')), [])
})

test('a bad option of addSheet or of a conversion does not change the old file', async () => {
    const file = path.join(workFolder, 'kept.xlsx')
    fs.writeFileSync(file, 'old')
    const writer = createXlsxWriter(file)
    await writer.writeRows([{ cells: [{ value: 1 }] }])
    await assert.rejects(writer.addSheet('two', { protection: { allow: { nothing: true } } as unknown as SheetProtection }), /no action "nothing"/)
    await assert.rejects(writer.end())
    for (const run of [
        () => csvToXlsx(Buffer.from('a\n1\n'), file, { protection: { password: '' } }),
        () => jsonToXlsx(Buffer.from('[{"a":1}]'), file, { protection: { password: '' } }),
        () => xlsToXlsx(Buffer.from('<table><tr><td>1</td></tr></table>'), file, { protection: { password: '' } })
    ]) await assert.rejects(run(), { name: 'TypeError', message: /^protection\.password must/ })
    assert.equal(fs.readFileSync(file, 'utf8'), 'old')
    assert.deepEqual(fs.readdirSync(workFolder).filter(name => name.endsWith('.tmp')), [])
})

test('the password of addSheet names protection.password', async () => {
    const writer = createXlsxWriter(collect().stream)
    await assert.rejects(writer.addSheet('two', { password: 'x' } as object), { name: 'TypeError', message: /protection\.password/ })
})

test('the element stands after sheetData and before the filter, merges, validations, margins and the drawing', async () => {
    const file = await written({ protection: { password: 'edit', allow: { autoFilter: true } }, autoFilter: true, freezeRows: 1 }, async writer => {
        await writer.writeHeader([{ cells: [{ value: 'a', list: ['x', 'y'] }, { value: 'b' }] }])
        await writer.writeRows([{ cells: [{ value: 'x', colspan: 2 }] }, { cells: [{ value: 'y' }, { value: 2 }] }])
        await writer.addImage(colorPng(4, 4, 1), { cell: 'C1' })
    })
    const names = [...sheetXml(file).matchAll(/<\/sheetData>|<(sheetViews|cols|sheetData|sheetProtection|autoFilter|mergeCells|dataValidations|pageMargins|drawing)\b/g)].map(match => match[1] ?? '/sheetData')
    assert.deepEqual(names, ['sheetViews', 'cols', 'sheetData', '/sheetData', 'sheetProtection', 'autoFilter', 'mergeCells', 'dataValidations', 'pageMargins', 'drawing'])
})

test('an empty sheet and a sheet with background compression get the element too', async () => {
    const empty = await written({ protection: true }, async () => {})
    assert.equal(protectionElement(empty), PLAIN_ELEMENT)
    const file = await written({ protection: { password: 'edit' }, backgroundCompression: true }, async writer => {
        await writer.writeObjects(Array.from({ length: 3000 }, (_, index) => ({ index })))
        await writer.addSheet('two', { protection: { password: 'edit' } })
    })
    assert.ok(protectionElement(file, 1))
    assert.equal(protectionElement(file, 2), protectionElement(file, 1))
})

test('the protection belongs to one sheet, and addSheet before the first row keeps the option of the writer', async () => {
    const later = await written({ protection: true }, async writer => {
        await writer.writeRows([{ cells: [{ value: 1 }] }])
        await writer.addSheet('plain')
        await writer.writeRows([{ cells: [{ value: 1, style: { locked: false } }] }])
        await writer.addSheet('protected', { protection: { allow: { sort: true } } })
    })
    assert.equal(protectionElement(later, 1), PLAIN_ELEMENT)
    assert.equal(protectionElement(later, 2), undefined)
    assert.deepEqual(unlockedReferences(later, 2), [])
    assert.ok((protectionElement(later, 3) as string).includes('sort="0"'))

    const named = await written({ protection: true }, async writer => { await writer.addSheet('named') })
    assert.equal(protectionElement(named), PLAIN_ELEMENT)
    const off = await written({ protection: true }, async writer => { await writer.addSheet('named', { protection: false }) })
    assert.equal(protectionElement(off), undefined)
})

test('locked false in a cell style unlocks the cell, and the other cells stay locked', async () => {
    const file = await written({ protection: true }, async writer => {
        await writer.writeRows([{ cells: [{ value: 1 }, { value: 2, style: { locked: false } }, { value: 3, style: { locked: true } }, { value: null, style: { locked: false } }] }])
        await writer.writeRows([{ cells: [{ value: 'link', link: 'https://example.com', style: { locked: false } }, { value: new Date(2026, 0, 1), style: { locked: false } }] }])
    })
    assert.deepEqual(unlockedReferences(file), ['B1', 'D1', 'A2', 'B2'])
    const formats = cellFormats(file)
    const unlocked = formats.filter(format => format.includes('locked="0"'))
    for (const format of unlocked) {
        assert.match(format, / applyProtection="1"><alignment [^>]*\/><protection locked="0"\/><\/xf>$/)
        assert.ok(formats.includes(format.replace(' applyProtection="1"', '').replace('<protection locked="0"/>', '')), format)
    }
})

test('a column with locked false unlocks the cells that the writer makes in it, and a cell style beats the column', async () => {
    const file = await written({ protection: true, columns: [undefined, { locked: false }, { locked: false, width: 20, wrap: false, verticalAlign: 'top' }, { locked: true }] }, async writer => {
        await writer.writeHeader([{ cells: [{ value: 'a' }, { value: 'b' }, { value: 'c' }, { value: 'd' }] }])
        await writer.writeRows([
            { cells: [{ value: 1 }, { value: 2 }, { value: 3 }, { value: 4, style: { locked: false } }] },
            { cells: [{ value: 1 }, { value: 2, style: { locked: true } }] },
            { cells: [{ value: 'span', colspan: 3 }] },
            { cells: [{ value: 'tall', rowspan: 2 }, { value: 'tall', rowspan: 2 }] },
            { cells: [] }
        ])
    })
    assert.deepEqual(unlockedReferences(file), ['B1', 'C1', 'B2', 'C2', 'D2', 'C3', 'B4', 'C4', 'B5', 'C5', 'B6', 'C6'])
    assert.ok(sheetXml(file).includes('<c r="C3" s='), 'the row with one cell has the padding cell')
    const format = cellFormats(file)[Number(/<c r="C2" s="(\d+)"/.exec(sheetXml(file))?.[1])]
    assert.match(format, /vertical="top" wrapText="0"/)
})

test('colspan and rowspan fill with the lock of the first cell', async () => {
    const file = await written({ protection: true }, async writer => {
        await writer.writeRows([{ cells: [{ value: 'a', colspan: 2, style: { locked: false } }, { value: 'b', rowspan: 2, style: { locked: false } }] }, { cells: [{ value: 'c' }] }])
    })
    assert.deepEqual(unlockedReferences(file), ['A1', 'B1', 'C1', 'C2'])
})

test('writeObjects unlocks the data cells of a column with a style, and the header stays locked', async () => {
    const file = await written({ protection: true }, async writer => {
        await writer.writeObjects([{ name: 'a', amount: 1 }, { name: 'b', amount: 2 }], [{ key: 'name' }, { key: 'amount', format: '0.00', style: { locked: false } }])
    })
    assert.deepEqual(unlockedReferences(file), ['B2', 'B3'])
    assert.ok(cellFormats(file).some(format => /numFmtId="164".*locked="0"/.test(format)))
})

test('a number format and a date keep the unlocked style', async () => {
    const file = await written({ protection: true, columns: [{ locked: false }] }, async writer => {
        await writer.writeHeader([{ cells: [{ value: 'n', type: 'number', style: { numberFormat: '#,##0' } }] }])
        await writer.writeRows([{ cells: [{ value: '5' }] }, { cells: [{ value: new Date(2026, 0, 1) }] }])
    })
    assert.deepEqual(unlockedReferences(file), ['A1', 'A2', 'A3'])
})

test('packed rows of xlsToXlsx take the lock of the column', async () => {
    const source = Buffer.from('<table><tr><td>a</td><td>b</td><td>c</td></tr><tr><td></td><td>2</td><td>3</td></tr></table>')
    const sink = collect()
    await xlsToXlsx(source, sink.stream, { header: false, protection: true, columns: [{ locked: false }, { locked: false }] })
    assert.deepEqual(unlockedReferences(sink.buffer()), ['A1', 'B1', 'B2'])
})

test('a sheet without protection gets no unlocked style', async () => {
    const file = await written({ columns: [{ locked: false }] }, async writer => {
        await writer.writeRows([{ cells: [{ value: 1, style: { locked: false } }] }])
        await writer.writeChunk('<tr data-locked="false"><td data-locked="false">2</td></tr>')
    })
    assert.equal(part(file, 'xl/styles.xml').includes('protection'), false)
    assert.equal(part(file, 'xl/styles.xml').includes('applyProtection'), false)
})

const LOCKED_HTML = '<table><tr data-locked="false"><th>a</th><th data-locked="true">b</th><td data-locked=" FALSE ">c</td></tr>'
    + '<tr><td data-locked="false" style="color:red">d</td><td data-locked="no">e</td><td>f</td></tr>'
    + '<tr data-locked="false"><td colspan="2">g</td><td data-locked="true">h</td></tr></table>'
const UNLOCKED_OF_HTML = ['A1', 'C1', 'A2', 'A3', 'B3']

test('data-locked on td, th and tr unlocks, and a cell beats its row', async () => {
    const file = await written({ protection: true }, async writer => {
        await writer.writeHeader(html`<tr><th data-locked="false">h</th></tr>`)
        await writer.writeChunk(LOCKED_HTML)
    })
    assert.deepEqual(unlockedReferences(file), ['A1', 'A2', 'C2', 'A3', 'A4', 'B4'])

    const columns = await written({ protection: true, columns: [{ locked: false }, { locked: false }, { locked: false }] }, async writer => {
        await writer.writeChunk('<tr data-locked="true"><td>a</td><td data-locked="false">b</td></tr><tr><td>c</td></tr>')
    })
    assert.deepEqual(unlockedReferences(columns), ['B1', 'A2', 'B2'])
})

test('the first writeChunk of a protected writer reads data-locked, before a sheet is open', async () => {
    const file = await written({ protection: true }, async writer => { await writer.writeChunk(LOCKED_HTML) })
    assert.deepEqual(unlockedReferences(file), UNLOCKED_OF_HTML)
})

test('the parser reads data-locked the same in pieces of 1 and 7 characters, and only for a protected sheet', () => {
    const whole = parseHtmlRows(LOCKED_HTML, true)
    for (const size of [1, 7, LOCKED_HTML.length]) {
        const rows: RowInput[] = []
        const builder = new HtmlRowsBuilder(false, row => { rows.push(row) }, true)
        const tokenizer = new HtmlTokenizer(builder, 'text', new Set(['tr', 'td', 'th', 'a', 'img']), 0, Number.MAX_SAFE_INTEGER)
        for (let at = 0; at < LOCKED_HTML.length; at += size) tokenizer.write(LOCKED_HTML.slice(at, at + size))
        tokenizer.end()
        builder.tracker.finish(LOCKED_HTML.length)
        assert.deepEqual(rows, whole, `pieces of ${size}`)
    }
    assert.deepEqual(whole.map(row => row.cells.map(cell => cell.style?.locked)), [[false, true, false], [false, undefined, undefined], [false, true]])
    assert.ok(parseHtmlRows(LOCKED_HTML).every(row => row.cells.every(cell => cell.style?.locked === undefined)))
})

test('the functions for small tables do not read data-locked', async () => {
    const file = await convertToBuffer(LOCKED_HTML)
    assert.equal(part(file, 'xl/styles.xml').includes('protection'), false)
})

test('unlocked styles count to the style limit', () => {
    const styles = new StyleRegistry()
    const first = styles.indexOf({ numberFormat: 'format 0' })
    for (let index = 1; styles.size < EXCEL_MAX_CELL_STYLES - 1; index++) styles.indexOf({ color: index.toString(16).padStart(6, '0') })
    const unlocked = styles.unlockedIndexOf(first)
    assert.equal(styles.size, EXCEL_MAX_CELL_STYLES)
    assert.equal(styles.unlockedIndexOf(first), unlocked)
    assert.throws(() => styles.unlockedIndexOf(first + 1), /more than 65490 different cell styles/)
    assert.throws(() => styles.indexOf({ color: 'ffffff' }), /more than 65490 different cell styles/)
})

test('one derivation serves all sheets with one password, and each new password costs one', async () => {
    const workbook = (passwords: (string | undefined)[]) => countedSalts(() => written({}, async writer => {
        for (let index = 0; index < passwords.length; index++) {
            await writer.addSheet(`s${index + 1}`, { protection: { password: passwords[index] } })
        }
    }))
    const same = await workbook(['one', 'one', undefined, 'one'])
    assert.equal(same.derivations, 1)
    assert.equal(protectionElement(same.result, 4), protectionElement(same.result, 1))
    assert.equal(protectionElement(same.result, 3), PLAIN_ELEMENT)
    const different = await workbook(['one', 'two'])
    assert.equal(different.derivations, 2)
    assert.notEqual(protectionElement(different.result, 1), protectionElement(different.result, 2))
    assert.equal((await workbook(['one', 'two', 'one'])).derivations, 3, 'the writer keeps the last hash only')
})

test('4,096 protected sheets with one password cost one derivation', { timeout: 600000 }, async () => {
    const { result, milliseconds } = await cpuTimed(() => countedSalts(() => written({}, async writer => {
        for (let index = 0; index < 4096; index++) {
            await writer.addSheet(`s${index}`, { protection: { password: 'edit' }, columns: [{ locked: false }] })
            await writer.writeRows([{ cells: [{ value: index }] }])
        }
    })))
    assert.equal(result.derivations, 1)
    assert.deepEqual(unlockedReferences(result.result, 4096), ['A1'])
    assert.ok(milliseconds < 20000, `${milliseconds} ms of processor time`)
})

test('each sheet of sheetOverflow gets the protection, with one derivation', async () => {
    const csv = Buffer.from('a,b\n1,2\n3,4\n5,6\n')
    const json = Buffer.from('[{"a":1},{"a":2},{"a":3}]')
    const options = { protection: { password: 'edit', allow: { sort: true } }, columns: [{ locked: false }], sheetOverflow: 'newSheet' as const, maxRows: 2 }
    for (const convert of [
        (sink: ReturnType<typeof collect>) => csvToXlsx(csv, sink.stream, options),
        (sink: ReturnType<typeof collect>) => jsonToXlsx(json, sink.stream, options),
        (sink: ReturnType<typeof collect>) => xlsToXlsx(Buffer.from('<table><tr><td>a</td></tr><tr><td>1</td></tr><tr><td>2</td></tr><tr><td>3</td></tr></table>'), sink.stream, options)
    ]) {
        const sink = collect()
        const { result, derivations } = await countedSalts(() => convert(sink))
        assert.equal(result.sheets.length, 3)
        assert.equal(derivations, 1)
        const file = sink.buffer()
        for (let sheet = 1; sheet <= 3; sheet++) {
            assert.ok((protectionElement(file, sheet) as string).includes('sort="0"'))
            assert.deepEqual(unlockedReferences(file, sheet), ['A1', 'A2'])
        }
    }
})

test('the password is not in util.inspect of a writer, in a log or in an error', async () => {
    const seen: string[] = []
    const look = (value: unknown) => seen.push(inspect(value, { depth: 20, showHidden: true, maxStringLength: null, maxArrayLength: null }))
    const sink = collect()
    const writer = createXlsxWriter(sink.stream, { protection: { password: PASSWORD }, logger: message => seen.push(message) })
    look(writer)
    await writer.writeRows([{ cells: [{ value: 1 }] }])
    await writer.addSheet('two', { protection: { password: PASSWORD + '2' } })
    look(writer)
    await writer.addSheet('two', { protection: { password: PASSWORD } }).catch((error: Error) => { look(error) })
    look(writer)
    assert.ok(seen.length >= 4)
    for (const text of seen) assert.equal(text.includes('unique'), false, text.slice(0, 200))
    assert.throws(() => createXlsxWriter(collect().stream, { protection: { password: PASSWORD.repeat(20) } }), error => !inspect(error).includes('unique'))
})

test('abort during the derivation rejects end with the abort error and leaves no unhandled rejection', async () => {
    const file = path.join(workFolder, 'aborted.xlsx')
    fs.writeFileSync(file, 'old')
    const writer = createXlsxWriter(file, { protection: { password: 'edit' } })
    await writer.writeRows([{ cells: [{ value: 1 }] }])
    const ended = writer.end()
    const rejected = assert.rejects(ended, /stop now/)
    await new Promise(resolve => setImmediate(resolve))
    await writer.abort(new Error('stop now'))
    await rejected

    const unfinished = createXlsxWriter(file, { protection: { password: 'edit' } })
    await unfinished.writeRows([{ cells: [{ value: 1 }] }])
    await unfinished.abort()
    const forgotten = createXlsxWriter(collect().stream, { protection: { password: 'edit' } })
    await forgotten.writeRows([{ cells: [{ value: 1 }] }])
    await new Promise(resolve => setTimeout(resolve, 500))
    await forgotten.abort()
    assert.equal(fs.readFileSync(file, 'utf8'), 'old')
    assert.deepEqual(fs.readdirSync(workFolder).filter(name => name.endsWith('.tmp')), [])
    assert.deepEqual(unhandled, [])
})

test('the derivation stops at the next slice after the stop signal, and its promise does not reject', async () => {
    let looks = 0
    const stop = { get closed() { return ++looks > 0 } }
    const outcome = await new ProtectionHashes().of('edit', stop)
    assert.ok(outcome instanceof Error)
    assert.equal(looks, 1)
    assert.deepEqual(unhandled, [])
})

test('the derivation gives the event loop a turn between its slices', async () => {
    let turns = 0
    let running = true
    const count = () => {
        turns++
        if (running) setImmediate(count)
    }
    setImmediate(count)
    await new ProtectionHashes().of('edit', { closed: false })
    running = false
    assert.ok(turns >= 20, `${turns} turns`)
})

test('a file has a password to open and a password of the sheet', async () => {
    const file = path.join(workFolder, 'both.xlsx')
    const writer = createXlsxWriter(file, { password: 'open', protection: { password: 'edit' }, columns: [{ locked: false }] })
    await writer.writeRows([{ cells: [{ value: 'secret' }] }])
    await writer.end()
    const plain = decryptFile(fs.readFileSync(file), 'open').plain
    const element = protectionElement(plain) as string
    const found = /hashValue="([^"]+)" saltValue="([^"]+)"/.exec(element) as RegExpExecArray
    assert.equal(found[1], expectedHash('edit', Buffer.from(found[2], 'base64'), 100000))
    assert.deepEqual(unlockedReferences(plain), ['A1'])
    const workbook = await openWorkbook(file, { password: 'open' })
    for await (const row of workbook.rows(0)) assert.deepEqual(row.values, ['secret'])
    await workbook.close()
})

const TEMPLATE_PROTECTION = '<sheetProtection algorithmName="SHA-512" hashValue="aGFzaA==" saltValue="c2FsdA==" spinCount="100000" sheet="1" objects="1" scenarios="1" sort="0"/>'
const UNLOCKED_XF = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>'

function protectedTemplate(): Buffer {
    const styles = STYLES.replace('<cellXfs count="3">', '<cellXfs count="4">').replace('</cellXfs>', `${UNLOCKED_XF}</cellXfs>`)
    const rows = `<row r="1">${inline('A1', '{{title}}', 3)}</row><row r="2">${inline('A2', '{{date}}', 3)}${inline('B2', '{{item}}', 3)}${inline('C2', 'fixed')}</row>`
    return buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml`, 'xl/styles.xml': `${CT}.spreadsheetml.styles+xml` },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL_NS}/styles" Target="styles.xml"/>`),
            'xl/styles.xml': styles,
            'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>${rows}</sheetData>${TEMPLATE_PROTECTION}</worksheet>`
        }
    })
}

test('a filled template keeps its protection and the unlocked styles of the marked row, also for a date', async () => {
    const template = await openTemplate(protectedTemplate())
    const sink = collect()
    const writer = template.createWriter(sink.stream, { values: { title: 'T' } })
    await writer.writeObjects([{ date: new Date(2026, 0, 1), item: 'a' }, { date: new Date(2026, 0, 2), item: 'b' }])
    await writer.end()
    await template.close()
    const file = sink.buffer()
    assert.equal(protectionElement(file), TEMPLATE_PROTECTION)
    assert.deepEqual(unlockedReferences(file), ['A1', 'A2', 'B2', 'A3', 'B3'])
    const date = cellFormats(file)[Number(/<c r="A3" s="(\d+)"/.exec(sheetXml(file))?.[1])]
    assert.doesNotMatch(date, /numFmtId="0"/)
    assert.match(date, /<protection locked="0"\/>/)
})

test('a template made by the writer keeps the protection of the writer', async () => {
    const source = await written({ protection: { password: 'edit', allow: { sort: true } } }, async writer => {
        await writer.writeRows([{ cells: [{ value: '{{item}}', style: { locked: false } }, { value: 'x' }] }])
    })
    const template = await openTemplate(source)
    const sink = collect()
    const writer = template.createWriter(sink.stream)
    await writer.writeObjects([{ item: 'a' }, { item: 'b' }])
    await writer.end()
    await template.close()
    assert.equal(protectionElement(sink.buffer()), protectionElement(source))
    assert.deepEqual(unlockedReferences(sink.buffer()), ['A1', 'A2'])
})
