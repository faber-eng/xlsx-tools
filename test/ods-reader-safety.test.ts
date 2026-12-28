import { odsTemporaryFolders } from './support/own-temporary-folder'
import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as path from 'path'
import { randomBytes } from 'crypto'
import { budgetOf } from '../src/limits'
import { ODS_SPOOL } from '../src/ods-content'
import { NamespaceScanner } from '../src/namespace-scanner'
import { CONTENT_PART } from '../src/ods-index'
import { ODS_NAMESPACES } from '../src/ods-spaces'
import { OdsStyleTable, durationStyles } from '../src/ods-styles'
import { decodeOdsText, findOdsContent, odsView, readOdsIndex } from '../src/ods-package'
import { OdsWorkbookReader } from '../src/ods-reader'
import { OdsRowsHandler, yieldOdsRows } from '../src/ods-rows'
import { ReadRow } from '../src/xlsx-reader'
import { XlsxReadError } from '../src/xlsx-read-error'
import { BufferByteSource, StreamRegistry, ZipArchive } from '../src/zip-reader'
import { buildOds, odsContent, OdsOptions, odsTable } from './support/build-ods'
import { collectGarbage } from './support/runtime'

const PROCESSOR_LIMIT_MS = 5000
const HEAP_GROWTH_LIMIT = 64 * 1024 * 1024
const KEPT_ROWS = 16
const OVER_CELL_LIMIT = 1048700
const OVER_TOKEN_LIMIT = 1060000

interface Limits { maxCells?: number, maxTextChars?: number, maxUncompressedBytes?: number }

interface Outcome {
    code: string
    message: string
    rows: number
    first: [number, unknown[]][]
}

const row = (cells: string, attributes = ''): string => `<table:table-row${attributes}>${cells}</table:table-row>`
const cell = (content: string, attributes = ''): string => `<table:table-cell${attributes}>${content}</table:table-cell>`
const word = (text: string, attributes = ''): string => cell(`<text:p>${text}</text:p>`, ` office:value-type="string"${attributes}`)
const stringValue = (length: number): string => cell('', ` office:value-type="string" office:string-value="${'a'.repeat(length)}"`)
const columns = (count: number | string): string => ` table:number-columns-repeated="${count}"`
const repeatedRows = (count: number | string): string => ` table:number-rows-repeated="${count}"`
const sheet = (rows: string): Buffer => buildOds(odsTable('A', rows))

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

/** Reads all sheets, and checks the processor time and the growth of the heap without garbage. Node.js 24 can hold 192 MB of new garbage. */
async function attack(file: Buffer, limits: Limits = {}): Promise<Outcome> {
    collectGarbage()
    const base = process.memoryUsage().heapUsed
    let peak = base
    const sample = (): void => {
        let used = process.memoryUsage().heapUsed
        if (used - base >= HEAP_GROWTH_LIMIT) {
            collectGarbage()
            used = process.memoryUsage().heapUsed
        }
        peak = Math.max(peak, used)
    }
    const timer = setInterval(sample, 5)
    const outcome: Outcome = { code: 'OK', message: '', rows: 0, first: [] }
    const started = process.cpuUsage()
    try {
        const workbook = await open(file, limits)
        try {
            for (let index = 0; index < workbook.sheets.length; index++) {
                for await (const { number, values } of workbook.rows(index)) {
                    if (outcome.first.length < KEPT_ROWS) outcome.first.push([number, values])
                    if (outcome.rows++ % 1000 === 0) sample()
                }
            }
        } finally {
            await workbook.close()
        }
    } catch (error) {
        if (!(error instanceof XlsxReadError)) throw error
        outcome.code = error.code
        outcome.message = error.message
    } finally {
        clearInterval(timer)
    }
    const used = process.cpuUsage(started)
    const milliseconds = Math.round((used.user + used.system) / 1000)
    sample()
    assert.ok(milliseconds < PROCESSOR_LIMIT_MS, `${milliseconds} ms of processor time`)
    assert.ok(peak - base < HEAP_GROWTH_LIMIT, `${((peak - base) / 1048576).toFixed(1)} MB of heap growth`)
    return outcome
}

async function expectCode(file: Buffer, code: string, limits: Limits = {}): Promise<Outcome> {
    const outcome = await attack(file, limits)
    assert.equal(outcome.code, code, outcome.message)
    return outcome
}

async function expectRows(file: Buffer, rows: [number, unknown[]][]): Promise<void> {
    const outcome = await expectCode(file, 'OK')
    assert.deepEqual(outcome.first, rows)
}

test('bad repeat numbers count as 1', async () => {
    for (const bad of ['-1', '1e9', '0x10', '1.5', '', ' ', '0', '-' + '9'.repeat(400)]) {
        await expectRows(sheet(row(word('a', columns(bad)) + word('b'), repeatedRows(bad))), [[1, ['a', 'b']]])
    }
})

test('huge repeat numbers of 400 digits are capped', async () => {
    const huge = '9'.repeat(400)
    await expectCode(sheet(row(word('a', columns(huge)))), 'LIMIT')
    await expectCode(sheet(row(word('a'), repeatedRows(huge))), 'BAD_VALUE')
    await expectCode(sheet(row(cell('', columns(huge)).repeat(3) + word('a'))), 'LIMIT')
    await expectCode(sheet(row('', repeatedRows(huge)).repeat(3) + row(word('a'))), 'BAD_VALUE')
    await expectCode(sheet(row(cell(`<text:p><text:s text:c="${huge}"/></text:p>`))), 'LIMIT')
    await expectRows(sheet(row('', repeatedRows(huge)) + row(cell('', columns(huge)))), [])
})

test('many small empty repeats cost no rows and no cells', async () => {
    const empty = row(cell('', columns(16384)).repeat(100), repeatedRows(1000000))
    await expectRows(sheet(empty.repeat(1500) + row('<table:table-cell/>').repeat(100000)), [])
})

test('many long text:s elements stop at the text limit of a row or of a cell', async () => {
    await expectCode(sheet(row(cell('<text:p><text:s text:c="1048576"/></text:p>').repeat(2000))), 'LIMIT')
    await expectCode(sheet(row(cell(`<text:p>${'<text:s text:c="100000"/>'.repeat(20000)}</text:p>`))), 'LIMIT')
})

test('a cell of many small pieces joins one time', async () => {
    const pieces = 'a<!--x--><text:span>b</text:span><![CDATA[c]]><text:s text:c="0"/>'.repeat(60000)
    const outcome = await expectCode(sheet(row(cell(`<text:p>${pieces}</text:p>`))), 'OK')
    assert.equal(outcome.first[0][1][0], 'abc'.repeat(60000))
    await expectCode(sheet(row(cell('<text:p/>'.repeat(200000) + '<text:p>a</text:p>'))), 'OK')
})

test('many sheets with much padding, read in a loop', async () => {
    const before = odsTemporaryFolders()
    let tables = ''
    for (let index = 0; index < 256; index++) tables += odsTable(`S${index}`, row(word('a')) + `<!--${' '.repeat(65536)}-->`)
    const outcome = await expectCode(buildOds(tables), 'OK')
    assert.equal(outcome.rows, 256)
    assert.deepEqual(odsTemporaryFolders(), before)
})

test('4096 rows() calls at the same time', async () => {
    const before = odsTemporaryFolders()
    let tables = ''
    for (let index = 0; index < 4096; index++) tables += odsTable(`S${index}`, row(word(`v${index}`)))
    const workbook = await open(buildOds(tables))
    const running: Promise<[number, unknown[]][]>[] = []
    for (let index = 0; index < 4096; index++) running.push(collect(workbook.rows(index)))
    const results = await Promise.all(running)
    for (let index = 0; index < 4096; index++) assert.deepEqual(results[index], [[1, [`v${index}`]]])
    await workbook.close()
    assert.deepEqual(odsTemporaryFolders(), before)
})

test('a sheet that inflates to much more than the file stops at maxUncompressedBytes', async () => {
    const file = sheet(row('<table:table-cell/>'.repeat(800000) + word('a')))
    assert.ok(file.length < 200000)
    await expectCode(file, 'LIMIT', { maxUncompressedBytes: 1000000 })
    await expectCode(file, 'LIMIT', { maxUncompressedBytes: 20000000 })
    await expectCode(file, 'LIMIT')
})

test('the pre-pass stops at maxUncompressedBytes before a temporary file exists', async () => {
    const before = odsTemporaryFolders()
    let tables = ''
    for (let index = 0; index < 100; index++) tables += odsTable(`S${index}`, `<!--${' '.repeat(100000)}-->`)
    await expectCode(buildOds(tables), 'LIMIT', { maxUncompressedBytes: 5000000 })
    assert.deepEqual(odsTemporaryFolders(), before)
})

function withDeclaredSize(file: Buffer, change: number): Buffer {
    const copy = Buffer.from(file)
    const signature = Buffer.from([0x50, 0x4b, 0x01, 0x02])
    for (let at = copy.indexOf(signature); at !== -1; at = copy.indexOf(signature, at + 4)) {
        if (copy.toString('latin1', at + 46, at + 46 + copy.readUInt16LE(at + 28)) === CONTENT_PART) {
            copy.writeUInt32LE(copy.readUInt32LE(at + 24) + change, at + 24)
            return copy
        }
    }
    throw new Error('no content.xml')
}

test('a false declared size of content.xml is an error', async () => {
    const file = sheet(row(word('a')).repeat(10000))
    await expectCode(withDeclaredSize(file, -1000), 'LIMIT')
    await expectCode(withDeclaredSize(file, 1000), 'BAD_ZIP')
})

test('text that looks like an end tag does not move the end of a sheet', async () => {
    const traps = '<!-- </table:table><table:table> --><![CDATA[</table:table>]]><?x </table:table> ?>' +
        `<office:annotation office:name="</table:table>" x='>'><table:table><table:table/></table:table></office:annotation>`
    const first = traps + row(word('a', ' table:formula="</table:table>"') + cell(traps + '<text:p>b</text:p>') + cell(traps, ' office:value-type="float" office:value="1"')) + traps
    const outcome = await expectCode(buildOds(odsTable('A', first) + odsTable('B', row(word('c')))), 'OK')
    assert.deepEqual(outcome.first, [[1, ['a', 'b', 1]], [1, ['c']]])
})

const nest = (start: string, end: string, count: number, middle: string): string => start.repeat(count) + middle + end.repeat(count)

test('deep groups, nested tables and nested lists stop at 256 levels', async () => {
    const list = (count: number): string => row(cell(nest('<text:list><text:list-item>', '</text:list-item></text:list>', count, '<text:p>a</text:p>')))
    const group = (count: number): string => nest('<table:table-row-group>', '</table:table-row-group>', count, row(word('a')))
    const table = (count: number): string => row(cell(nest('<table:table><table:table-row><table:table-cell>', '</table:table-cell></table:table-row></table:table>', count, '')) + word('a'))
    await expectRows(sheet(group(240)), [[1, ['a']]])
    await expectRows(sheet(list(120)), [[1, ['a']]])
    await expectRows(sheet(table(80)), [[1, [null, 'a']]])
    await expectCode(sheet(group(100000)), 'LIMIT')
    await expectCode(sheet(list(100000)), 'LIMIT')
    await expectCode(sheet(table(100000)), 'LIMIT')
})

test('long element names at many levels', async () => {
    const nested = (length: number): string => {
        const name = 'text:' + 'n'.repeat(length - 5)
        return row(cell(`<text:p>${nest(`<${name}>`, `</${name}>`, 240, 'a')}</text:p>`))
    }
    await expectRows(sheet(nested(1024)), [[1, ['a']]])
    await expectCode(sheet(nested(1025)), 'LIMIT')
})

test('other addresses behind the usual prefixes give no table, row or value', async () => {
    const other = 'urn:other'
    const inCell = word('a') + cell('<text:p>b</text:p>', ` xmlns:office="${other}" office:value-type="float" office:value="7"`) +
        `<table:table-cell xmlns:table="${other}"><text:p>no</text:p></table:table-cell>` + cell(`<text:p xmlns:text="${other}">no</text:p><text:p>c</text:p>`)
    const rows = `<table:table-row xmlns:table="${other}">${word('no')}</table:table-row>` + row(inCell)
    const tables = `<table:table xmlns:table="${other}" table:name="No"/>` + odsTable('A', rows)
    await expectRows(buildOds(tables), [[1, ['a', 'b', 'c']]])
})

test('a million namespace declarations', async () => {
    let declarations = ''
    for (let index = 0; index < 1000; index++) declarations += ` xmlns:p${index}="u"`
    const siblings = `<table:table-column${declarations}/>`.repeat(1000)
    await expectRows(sheet(siblings + row(word('a'))), [[1, ['a']]])
    await expectCode(sheet(nest(`<table:table-row-group${declarations}>`, '</table:table-row-group>', 2, '')), 'LIMIT')
})

test('a DOCTYPE and entities are refused', async () => {
    const doctype = '<!DOCTYPE office:document-content [<!ENTITY a "aaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;"><!ENTITY x SYSTEM "file:///etc/passwd">]>'
    const content = odsContent(odsTable('A', row(word('&b;'))))
    await expectCode(buildOds('', { content: content.replace('?>', '?>' + doctype) }), 'BAD_XML')
    await expectCode(sheet(row(word('&b;'))), 'BAD_XML')
    await expectCode(sheet(row(cell('', ' office:value-type="string" office:string-value="&x;"'))), 'BAD_XML')
    await expectCode(sheet('<!ENTITY a "b">'), 'BAD_XML')
    for (const reference of ['&#0;', '&#xD800;', '&#1114112;', '&#99999999999;', '&', '&amp']) await expectCode(sheet(row(word(reference))), 'BAD_XML')
})

test('links to pictures and to other files give no access and no sheet', async () => {
    const link = '<draw:frame><draw:image xlink:href="http://192.0.2.1/x.png" xmlns:xlink="http://www.w3.org/1999/xlink"/></draw:frame>'
    const external = `<table:table table:name="'file:///C:/no/such.ods'#S">${row(word('cached'))}</table:table>`
    await expectRows(buildOds(odsTable('A', row(cell(link + '<text:p>a</text:p>'))) + external), [[1, ['a']]])
})

test('formula text of a hostile file is not given out', async () => {
    const formula = ' table:formula="of:=DDE(&quot;cmd&quot;;&quot;/c calc&quot;;&quot;A1&quot;)"'
    const workbook = await open(sheet(row(cell('<text:p>link</text:p>', ` office:value-type="float" office:value="1"${formula}`))))
    assert.deepEqual(await collect(workbook.rows(0, { formulas: true })), [[1, [1]]])
    await workbook.close()
})

test('large base64 pictures in the styles and in the cells', async () => {
    const picture = `<office:binary-data>${'QUJD'.repeat(2000000)}</office:binary-data>`
    const styles = `<style:style style:name="t" style:family="table"><style:table-properties><style:background-image>${picture}</style:background-image></style:table-properties></style:style>`
    const rows = `<table:shapes><draw:frame><draw:image>${picture}</draw:image></draw:frame></table:shapes>` + row(cell(`<draw:frame><draw:image>${picture}</draw:image></draw:frame><text:p>a</text:p>`))
    await expectRows(buildOds('', { content: odsContent(odsTable('A', rows), styles) }), [[1, ['a']]])
})

test('many table styles', async () => {
    let styles = ''
    for (let index = 0; index < 200000; index++) styles += `<style:style style:name="s${index}" style:family="table"><style:table-properties table:display="true"/></style:style>`
    await expectRows(buildOds('', { content: odsContent(odsTable('A', row(word('a'))), styles) }), [[1, ['a']]])
})

test('an element with many attributes leaves nothing for the next element', async () => {
    let many = ''
    for (let index = 0; index < 1000; index++) many += ` table:x${index}="1"`
    const cells = cell('', `${many} office:value-type="float" office:value="5"`) + cell('<text:p>t</text:p>') + cell('<text:p>u</text:p>', ' office:value="9"') +
        cell('', `${many} office:value-type="float" office:value="6"`)
    await expectRows(sheet(row(cells)), [[1, [5, 't', 'u', 6]]])
    await expectCode(sheet(row(cell('', many + many.replace(/table:x/g, 'table:y')))), 'BAD_XML')
})

test('an encrypted file with a damaged manifest ends in an error', async () => {
    const options: OdsOptions = { content: randomBytes(100000), stored: true, manifest: '<manifest:manifest><broken' }
    const outcome = await attack(buildOds('', options))
    assert.ok(outcome.code === 'BAD_XML' || outcome.code === 'BAD_ZIP' || outcome.code === 'UNSUPPORTED', outcome.code)
})

test('a missing temporary folder gives IO, and sheets that need no temporary file still read', () => {
    const child = spawnSync(process.execPath, ['-r', 'ts-node/register/transpile-only', path.join(__dirname, 'support', 'ods-memory-child.ts'), 'no-temp'],
        { cwd: path.join(__dirname, '..'), encoding: 'utf8', timeout: 60000 })
    assert.equal(child.status, 0, child.stderr)
    assert.deepEqual(JSON.parse(child.stdout), { first: 1, failed: ['IO', 'IO'], after: 1, retried: 2000, left: 0 })
})

test('a break in the middle of a repeated row, and a new read after it', async () => {
    const workbook = await open(sheet(row(word('a'), repeatedRows(1000000))))
    for (let pass = 0; pass < 2; pass++) {
        let last = 0
        for await (const { number } of workbook.rows()) {
            last = number
            if (number === 500) break
        }
        assert.equal(last, 500)
    }
    await workbook.close()
})

function twoLargeSheets(): Buffer {
    let tables = ''
    for (const name of ['A', 'B']) {
        let rows = ''
        for (let index = 0; index < 5000; index++) rows += row(word(`${name} text number ${index}`))
        tables += odsTable(name, rows)
    }
    return buildOds(tables)
}

test('two rows() loops at the same time on one workbook', async () => {
    const workbook = await open(twoLargeSheets())
    const names = ['A', 'B', 'A']
    const loops = [workbook.rows('A'), workbook.rows('B'), workbook.rows('A')]
    for (let index = 0; index < 5000; index++) {
        for (let loop = 0; loop < loops.length; loop++) {
            const next = await loops[loop].next()
            assert.ok(next.done !== true)
            assert.equal(next.value.values[0], `${names[loop]} text number ${index}`)
        }
    }
    for (const loop of loops) assert.equal((await loop.next()).done, true)
    await workbook.close()
})

test('close() while a loop runs stops it with CLOSED', async () => {
    const workbook = await open(twoLargeSheets())
    let count = 0
    await assert.rejects(async () => {
        for await (const _ of workbook.rows('B')) {
            if (++count === 10) await workbook.close()
        }
    }, (error: unknown) => error instanceof XlsxReadError && error.code === 'CLOSED')
    assert.ok(count < 5000)
    await assert.rejects(collect(workbook.rows('A')), /The workbook is closed/)
})

/** Reads the first sheet as `rows()` does, but with blocks of one size. */
async function readInBlocks(content: string, size: number): Promise<{ code: string, rows: [number, unknown[]][] }> {
    const registry: StreamRegistry = { streams: new Set(), closed: false }
    const archive = await ZipArchive.open(new BufferByteSource(buildOds('', { content })))
    const rows: [number, unknown[]][] = []
    try {
        const entry = await findOdsContent(archive, registry)
        assert.ok(entry !== undefined)
        const index = await readOdsIndex(archive, entry, registry)
        const { start, end } = index.sheets[0]
        const handler = new OdsRowsHandler({ dates: true, dateTimeZone: 'utc', blankRows: true, durationStyles: durationStyles(index.styles, new OdsStyleTable()) })
        const scanner = new NamespaceScanner(handler, CONTENT_PART, { namespaces: ODS_NAMESPACES, rawDecoder: decodeOdsText, baseOffset: start, scope: index.scope })
        handler.scanner = scanner
        const bytes = Buffer.from(content).subarray(start, end)
        for (let at = 0; at < bytes.length; at += size) {
            scanner.write(odsView(bytes.subarray(at, at + size)))
            for (;;) {
                for await (const { number, values } of yieldOdsRows(handler.queue, undefined, undefined)) rows.push([number, values])
                handler.drained()
                if (!scanner.paused) break
                scanner.resume()
            }
        }
        scanner.end()
    } catch (error) {
        if (!(error instanceof XlsxReadError)) throw error
        return { code: error.code, rows: [] }
    }
    return { code: 'OK', rows }
}

async function sameForAllBlockSizes(content: string, expected: string): Promise<void> {
    const whole = await readInBlocks(content, 65536)
    assert.equal(whole.code, expected)
    for (const size of [1, 7, 100]) assert.deepEqual(await readInBlocks(content, size), whole, `blocks of ${size} bytes`)
}

test('blocks of 1, 7, 100 and 65,536 bytes give the same rows or the same error', async () => {
    const rows = '<!-- é --><table:table-column/>' + row(word('é日&amp;&#x1F600;  <text:s text:c="3"/>x<![CDATA[<]]>') + cell('', columns(3)) +
        cell('<text:p>d</text:p>', ' office:value-type="date" office:date-value="2026-12-25"'), repeatedRows(3)) + row('', repeatedRows(2)) +
        row(cell('<office:annotation><text:p>n</text:p></office:annotation><text:p>a</text:p><text:p>b</text:p>') + '<table:covered-table-cell/>' + word('z'))
    await sameForAllBlockSizes(odsContent(odsTable('é', rows)), 'OK')
    await sameForAllBlockSizes(odsContent(odsTable('A', rows + row(word('&no;')))), 'BAD_XML')
    await sameForAllBlockSizes(odsContent(odsTable('A', rows + row(word('a', columns(20000))))), 'LIMIT')
})

test('a paragraph over the cell limit gives the same code for blocks of 1,000 and 65,536 bytes', async () => {
    const content = odsContent(odsTable('A', row(cell(`<text:p>${'a'.repeat(OVER_TOKEN_LIMIT)}</text:p>`))))
    assert.equal((await readInBlocks(content, 1000)).code, (await readInBlocks(content, 65536)).code)
})

test('office:string-value over the cell limit of 1,048,576 characters is LIMIT', async () => {
    await expectCode(sheet(row(stringValue(OVER_CELL_LIMIT))), 'LIMIT')
})

test('office:string-value over the cell limit gives the same code for blocks of 1,000 and 65,536 bytes', async () => {
    const content = odsContent(odsTable('A', row(stringValue(OVER_TOKEN_LIMIT))))
    assert.equal((await readInBlocks(content, 1000)).code, (await readInBlocks(content, 65536)).code)
})

test('a tag over the token limit stops the open, also when a comment moves it to another block', async () => {
    for (const padding of [0, 30000, 59000]) {
        const file = buildOds(odsTable('A', `<!--${' '.repeat(padding)}-->` + row(stringValue(OVER_TOKEN_LIMIT))))
        await assert.rejects(open(file), error => error instanceof XlsxReadError && error.code === 'LIMIT', `${padding}`)
    }
})
