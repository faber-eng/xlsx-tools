import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { isDeepStrictEqual } from 'util'
import { budgetOf } from '../src/limits'
import { NamespaceScanner } from '../src/namespace-scanner'
import { ODS_SPOOL } from '../src/ods-content'
import { CONTENT_PART } from '../src/ods-index'
import { ODS_NAMESPACES } from '../src/ods-spaces'
import { decodeOdsText, findOdsContent, OdsContent, odsView, readOdsDurationStyles, readOdsIndex } from '../src/ods-package'
import { OdsWorkbookReader } from '../src/ods-reader'
import { OdsRowsHandler, yieldOdsRows } from '../src/ods-rows'
import { ReadRow } from '../src/xlsx-reader'
import { XlsxReadError } from '../src/xlsx-read-error'
import { BufferByteSource, StreamRegistry, ZipArchive } from '../src/zip-reader'
import { ODS_DECLARATIONS, buildOds, odsContent, odsTable } from './support/build-ods'

const ITERATIONS = Number(process.env.ODS_FUZZ_ITERATIONS ?? 1200)
const SEED = Number(process.env.ODS_FUZZ_SEED ?? 0x0d5f022)
const MUTANT_PROCESSOR_LIMIT_MS = 5000
const MAX_CELLS = 5000
const MAX_UNCOMPRESSED_BYTES = 20000000
const MAX_SHEETS_READ = 6
const SMALL_BLOCKS = [1, 7, 100]
const SHOWN_FAILURES = 5

class Prng {
    constructor(private state: number) {}

    next(): number {
        this.state = (this.state + 0x6d2b79f5) >>> 0
        let t = this.state
        t = Math.imul(t ^ (t >>> 15), t | 1)
        t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
        return ((t ^ (t >>> 14)) >>> 0) / 4294967296
    }

    below(limit: number): number {
        return Math.floor(this.next() * limit)
    }

    pick<T>(items: readonly T[]): T {
        return items[this.below(items.length)]
    }
}

const ODF = 'urn:oasis:names:tc:opendocument:xmlns'
const STYLES = '<style:style style:name="h" style:family="table"><style:table-properties table:display="false"/></style:style>'

const row = (cells: string, attributes = ''): string => `<table:table-row${attributes}>${cells}</table:table-row>`
const cell = (content: string, attributes = ''): string => `<table:table-cell${attributes}>${content}</table:table-cell>`
const typed = (type: string, name: string, value: string, more = ''): string => cell('<text:p>shown</text:p>', ` office:value-type="${type}" office:${name}="${value}"${more}`)

const NUMBER = `xmlns:number="${ODF}:datastyle:1.0"`
const FORMATS = '<number:time-style style:name="D" number:truncate-on-overflow="false"><number:hours/></number:time-style><number:time-style style:name="T"><number:hours/>' +
    '<style:map style:condition="value()&lt;1" style:apply-style-name="D"/></number:time-style><number:time-style style:name="H"><number:hours/></number:time-style>' +
    '<number:date-style style:name="Y"><number:year/></number:date-style>'
const cellStyle = (name: string, more: string): string => `<style:style style:name="${name}" style:family="table-cell" ${more}/>`
const CELL_STYLES = cellStyle('d', 'style:data-style-name="D"') + cellStyle('t', 'style:data-style-name="T"') + cellStyle('n', 'style:data-style-name="H"') + cellStyle('p', 'style:parent-style-name="d"') +
    cellStyle('c', 'style:parent-style-name="q"') + cellStyle('q', 'style:parent-style-name="c"')

interface Seed {
    content: string
    styles?: string
}

function durationSeeds(): Seed[] {
    const time = (attributes = ''): string => typed('time', 'time-value', 'PT36H', attributes)
    const named = ['d', 't', 'n', 'p', 'c', 'x'].map(name => time(` table:style-name="${name}"`)).join('')
    const columns = '<table:table-column table:default-cell-style-name="d" table:number-columns-repeated="2"/><table:table-column-group><table:table-column/><table:table-header-columns>' +
        '<table:table-column table:default-cell-style-name="p" table:number-columns-repeated="16380"/></table:table-header-columns></table:table-column-group>'
    const table = columns + row(time() + time() + time() + time(' table:number-columns-repeated="3"')) + row(time() + named, ' table:default-cell-style-name="n" table:number-rows-repeated="2"')
    const inContent = odsContent(odsTable('A', table), FORMATS + CELL_STYLES).replace('<office:document-content ', `<office:document-content ${NUMBER} `)
    const styles = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${ODS_DECLARATIONS} ${NUMBER}><office:font-face-decls/><office:styles>${FORMATS}${CELL_STYLES}</office:styles>` +
        '<office:automatic-styles/><office:master-styles/></office:document-styles>'
    return [{ content: inContent }, { content: odsContent(odsTable('A', table)), styles }]
}

function seeds(): Seed[] {
    const values = row(typed('float', 'value', '1.5') + typed('date', 'date-value', '2026-12-25T10:30:00.5+01:00') + typed('time', 'time-value', 'PT36H15M1.25S') +
        typed('boolean', 'boolean-value', 'true') + typed('string', 'string-value', 'a &amp; &#x41; value') + typed('percentage', 'value', '0.5') +
        typed('float', 'value', '0', ' table:formula="of:=1/0"') + typed('string', 'string-value', '', ' calcext:value-type="error"'))
    const text = row(cell('<text:p> a <text:span>b</text:span><text:s text:c="3"/><text:tab/><text:line-break/><!-- c --><![CDATA[<d>]]> é日 </text:p><text:p>second</text:p>') +
        cell('<office:annotation><text:p>note</text:p></office:annotation><text:list><text:list-item><text:p>x</text:p></text:list-item></text:list>') +
        '<table:covered-table-cell/>' + cell('<table:table><table:table-row><table:table-cell><text:p>in</text:p></table:table-cell></table:table-row></table:table><draw:frame><text:p>no</text:p></draw:frame>'))
    const repeats = row(typed('float', 'value', '2', ' table:number-columns-repeated="3"') + cell('', ' table:number-columns-repeated="16000"'), ' table:number-rows-repeated="4"') +
        row(cell(''), ' table:number-rows-repeated="1048000"') + row(cell('<text:p>end</text:p>'))
    const groups = '<table:table-column table:number-columns-repeated="3"/><table:table-header-rows>' + values + '</table:table-header-rows><table:table-row-group><table:table-row-group>' +
        text + '</table:table-row-group></table:table-row-group>'
    const other = `<t:table xmlns:t="${ODF}:table:1.0" t:name="P" xmlns="${ODF}:text:1.0"><t:table-row><t:table-cell><p>default<s c="2"/>space</p></t:table-cell></t:table-row></t:table>`
    return [
        odsContent(odsTable('A', values + text) + odsTable('B', repeats, ' table:style-name="h"') + odsTable('é', ''), STYLES),
        odsContent(odsTable('G', groups) + other + '<table:table table:name="S"/>' + odsTable(`'file:///C:/x.ods'#S`, values) + odsTable('R', repeats)),
        odsContent(odsTable('A', values) + odsTable('B', text) + odsTable('C', repeats))
    ].map((content): Seed => ({ content })).concat(durationSeeds())
}

const INSERTIONS = [
    '<table:table>', '</table:table>', '<table:table table:name="x">', '<table:table-row>', '</table:table-row>', '<table:table-cell>', '</table:table-cell>',
    '<table:table-row table:number-rows-repeated="1048576">', '<table:table-cell table:number-columns-repeated="16385" office:value-type="float" office:value="1"/>',
    '<text:p>', '</text:p>', '<text:s text:c="2000000000"/>', '<office:spreadsheet>', '</office:spreadsheet>', '<office:body>', '</office:body>',
    '<!--', '-->', '<![CDATA[', ']]>', '<?x ', '?>', '<!DOCTYPE x [<!ENTITY a "b">]>', '&a;', '&#0;', '&#xD800;', '&#xD83D;&#xDE00;', '&amp', '&', '<', '>', '"', "'", '=', '/', ':', ' ', '\r\n', '\t', '\u0000', 'é',
    `<a xmlns:table="urn:x">`, ' xmlns:table="urn:x"', ` xmlns="${ODF}:table:1.0"`, ' xmlns=""', ' xmlns:text=""', '<a=">">', '</>', '<>', '<q:a/>', '<table:table-row-group>', '</table:table-row-group>'
]
const STYLE_NAMES = ['d', 't', 'n', 'p', 'c', 'q', 'D', 'T', 'H', 'Y', 'x', '', 'Default']
const REPEATS = ['0', '-1', '1', '2', '16384', '16385', '1048576', '1048577', '2147483647', '99999999999999999999', '1e9', ' 3 ', '+4', 'x', '']
const TYPES = ['float', 'currency', 'percentage', 'date', 'time', 'boolean', 'string', 'error', 'void', '']
const VALUES = ['', '0', '-0', '1e999', '1.', '.5', 'abc', '2026-02-30', '1899-12-30T08:00:00', '1899-01-01', '9999-12-31T24:00:00', '0000-01-01', '24:00:00', 'P1D', '-PT0S', 'PT999999999H', 'P9999999D', 'true', 'Err:502', '#REF!']
const PREFIXES = ['table', 'text', 'office', 'style', 'calcext', 'draw', 'number', 'xml', 'q', '']
const ENTITIES = ['&amp;', '&lt;', '&quot;', '&apos;', '&#65;', '&#x10FFFF;', '&#x110000;', '&#xFFFF;', '&nbsp;', '&#;', '&#x;', '&;']

function replaceOne(text: string, pattern: RegExp, rng: Prng, make: (match: RegExpExecArray) => string): string {
    const matches: RegExpExecArray[] = []
    pattern.lastIndex = 0
    for (let match = pattern.exec(text); match !== null; match = pattern.exec(text)) matches.push(match)
    if (matches.length === 0) return text
    const match = rng.pick(matches)
    return text.substring(0, match.index) + make(match) + text.substring(match.index + match[0].length)
}

function mutateTokens(text: string, rng: Prng): string {
    const tokens = text.match(/<[^<>]*>|[^<>]+|[<>]/g) as string[]
    const at = rng.below(tokens.length)
    const other = rng.below(tokens.length)
    switch (rng.below(5)) {
        case 0: [tokens[at], tokens[other]] = [tokens[other], tokens[at]]; break
        case 1: tokens.splice(at, 1 + rng.below(3)); break
        case 2: tokens.splice(at, 0, ...tokens.slice(other, other + 1 + rng.below(6))); break
        case 3: tokens.splice(at, 0, rng.pick(INSERTIONS)); break
        default: tokens[at] = tokens[at].substring(0, rng.below(tokens[at].length + 1)) + rng.pick(INSERTIONS) + tokens[at].substring(rng.below(tokens[at].length + 1))
    }
    return tokens.join('')
}

function mutateText(text: string, rng: Prng): string {
    switch (rng.below(13)) {
        case 0: return replaceOne(text, /(repeated|text:c)="[^"]*"/g, rng, match => `${match[1]}="${rng.pick(REPEATS)}"`)
        case 1: return replaceOne(text, /<table:table-(row|cell)\b/g, rng, match => `${match[0]} table:number-${match[1] === 'row' ? 'rows' : 'columns'}-repeated="${rng.pick(REPEATS)}"`)
        case 2: return replaceOne(text, /xmlns:(\w+)="[^"]*"/g, rng, match => rng.below(2) === 0 ? '' : `xmlns:${match[1]}="urn:other"`)
        case 3: return replaceOne(text, /(<\/?|\s)(table|text|office|style|calcext|number|t):/g, rng, match => {
            const prefix = rng.pick(PREFIXES)
            return prefix === '' ? match[1] : `${match[1]}${prefix}:`
        })
        case 4: return replaceOne(text, /value-type="[^"]*"/g, rng, () => `value-type="${rng.pick(TYPES)}"`)
        case 5: return replaceOne(text, /(office:[a-z-]*value)="[^"]*"/g, rng, match => `${match[1]}="${rng.pick(VALUES)}"`)
        case 6: return replaceOne(text, /&[#\w]+;|>/g, rng, match => (match[0] === '>' ? '>' : '') + rng.pick(ENTITIES))
        case 7: return replaceOne(text, /["']/g, rng, () => rng.pick(['', '"', "'", '""', '>"']))
        case 8: return replaceOne(text, />/g, rng, () => rng.pick(['><!--', '>-->', '><!---->', '><!-- </table:table> -->', '/>']))
        case 9: return replaceOne(text, />/g, rng, () => rng.pick(['><![CDATA[', '>]]>', '><![CDATA[</table:table>]]>', '><![CDATA[x]]>']))
        case 10: return replaceOne(text, /(style-name|style:name)="[^"]*"/g, rng, match => `${match[1]}="${rng.pick(STYLE_NAMES)}"`)
        case 11: return replaceOne(text, /number:truncate-on-overflow="[^"]*"/g, rng, () => rng.pick(['', 'number:truncate-on-overflow="true"', 'number:truncate-on-overflow=""', 'truncate-on-overflow="false"']))
        default: return mutateTokens(text, rng)
    }
}

function mutateZip(file: Buffer, rng: Prng): Buffer {
    const copy = Buffer.from(file)
    if (rng.below(8) === 0) return copy.subarray(0, rng.below(copy.length))
    const count = 1 + rng.below(8)
    for (let index = 0; index < count; index++) {
        const from = rng.below(3) === 0 ? Math.max(0, copy.length - 300) : 0
        copy[from + rng.below(copy.length - from)] = rng.below(256)
    }
    return copy
}

function build(seed: Seed, stored = false): Buffer {
    return buildOds('', { content: seed.content, stored, extraParts: seed.styles === undefined ? {} : { 'styles.xml': seed.styles } })
}

function mutate(contents: readonly Seed[], rng: Prng): Buffer {
    const seed = rng.pick(contents)
    if (rng.below(8) === 0) return mutateZip(build(seed, rng.below(2) === 0), rng)
    const inStyles = seed.styles !== undefined && rng.below(2) === 0
    let text = inStyles ? seed.styles as string : seed.content
    const count = 1 + rng.below(rng.below(4) === 0 ? 6 : 2)
    for (let index = 0; index < count; index++) text = mutateText(text, rng)
    return build(inStyles ? { content: seed.content, styles: text } : { content: text, styles: seed.styles })
}

interface SheetResult {
    code: string
    message: string
    rows: ReadRow[]
}

interface Result {
    code: string
    sheets: SheetResult[]
}

interface Options {
    dates: boolean
    blankRows: boolean
    dateTimeZone: 'utc' | 'local'
}

const stats = { rows: 0, spooled: 0, codes: new Map<string, number>() }

function failed(error: unknown): SheetResult {
    if (!(error instanceof XlsxReadError)) throw error
    return { code: error.code, message: error.message, rows: [] }
}

function checkRow(row: ReadRow, previous: number): void {
    assert.ok(row.number > previous && row.number <= 1048576, `row number ${row.number} after ${previous}`)
    assert.ok(row.values.length <= 16384, `${row.values.length} values`)
    if (row.values.length > 0) assert.ok(row.values[row.values.length - 1] !== null && row.values[row.values.length - 1] !== undefined, `row ${row.number} ends with null`)
}

async function openArchive(file: Buffer): Promise<{ archive: ZipArchive, registry: StreamRegistry }> {
    const registry: StreamRegistry = { streams: new Set(), closed: false }
    const archive = await ZipArchive.open(new BufferByteSource(file))
    archive.limitInflatedBytes(MAX_UNCOMPRESSED_BYTES)
    return { archive, registry }
}

async function readWorkbook(file: Buffer, options: Options, useSpool: boolean): Promise<Result> {
    let workbook: OdsWorkbookReader
    try {
        const { archive, registry } = await openArchive(file)
        const entry = await findOdsContent(archive, registry)
        if (entry === undefined) return { code: 'NOT_ODS', sheets: [] }
        workbook = await OdsWorkbookReader.open(archive, entry, registry, undefined, undefined)
    } catch (error) {
        return { code: failed(error).code, sheets: [] }
    }
    const ranges = (workbook as unknown as { ranges: { dropped: number, spool?: Promise<{ directory: string }> } }).ranges
    if (useSpool) ranges.dropped = Number.MAX_SAFE_INTEGER
    const result: Result = { code: 'OK', sheets: [] }
    let directory: string | undefined
    try {
        for (let sheet = 0; sheet < workbook.sheets.length && sheet < MAX_SHEETS_READ; sheet++) {
            workbook.cellBudget = budgetOf(MAX_CELLS, 'maxCells')
            const read: SheetResult = { code: 'OK', message: '', rows: [] }
            try {
                let previous = 0
                for await (const row of workbook.rows(sheet, options)) {
                    checkRow(row, previous)
                    previous = row.number
                    read.rows.push(row)
                }
                result.sheets.push(read)
            } catch (error) {
                result.sheets.push(failed(error))
            }
        }
        if (ranges.spool !== undefined) {
            directory = (await ranges.spool).directory
            stats.spooled++
        }
    } finally {
        await workbook.close()
    }
    if (directory !== undefined) assert.ok(!fs.existsSync(directory), `${directory} stays after close()`)
    return result
}

async function readSheetInBlocks(content: Buffer, index: OdsContent, sheet: number, options: Options, size: number, durationStyles: ReadonlySet<string> | undefined): Promise<SheetResult> {
    const { start, end } = index.sheets[sheet]
    const handler = new OdsRowsHandler({ ...options, durationStyles })
    const scanner = new NamespaceScanner(handler, CONTENT_PART, { namespaces: ODS_NAMESPACES, rawDecoder: decodeOdsText, baseOffset: start, scope: index.scope })
    handler.scanner = scanner
    const cells = budgetOf(MAX_CELLS, 'maxCells')
    const rows: ReadRow[] = []
    try {
        for (let at = start; at < end; at += size) {
            scanner.write(odsView(content.subarray(at, Math.min(at + size, end))))
            for (;;) {
                for await (const row of yieldOdsRows(handler.queue, cells, undefined)) rows.push(row)
                handler.drained()
                if (!scanner.paused) break
                scanner.resume()
            }
        }
        scanner.end()
    } catch (error) {
        return failed(error)
    }
    return { code: 'OK', message: '', rows }
}

async function compareBlocks(file: Buffer, expected: Result, options: Options, size: number): Promise<void> {
    const { archive, registry } = await openArchive(file)
    const entry = await findOdsContent(archive, registry)
    assert.ok(entry !== undefined)
    const blocks: Buffer[] = []
    for await (const block of archive.chunks(entry, registry)) blocks.push(block)
    const content = Buffer.concat(blocks)
    const index = await readOdsIndex(archive, entry, registry)
    if (options.dates && expected.sheets.some(sheet => sheet.message.includes('styles.xml'))) return
    const durationStyles = options.dates ? await readOdsDurationStyles(archive, registry, index.styles).catch(() => null) : undefined
    if (durationStyles === null) return
    for (let sheet = 0; sheet < expected.sheets.length; sheet++) {
        const whole = expected.sheets[sheet]
        const split = await readSheetInBlocks(content, index, sheet, options, size, durationStyles)
        const label = `sheet ${sheet} in blocks of ${size}: ${split.code} ${split.message}, rows(): ${whole.code} ${whole.message}`
        // A block gives its rows after its parse, so the block size decides if the cell budget or a later error comes first.
        if (whole.code !== split.code && (whole.message.includes('cell slots') || split.message.includes('cell slots'))) continue
        assert.equal(split.code, whole.code, label)
        if (whole.code === 'OK') assert.ok(isDeepStrictEqual(split.rows, whole.rows), label)
    }
}

async function exercise(file: Buffer, rng: Prng): Promise<void> {
    const options: Options = { dates: rng.below(3) > 0, blankRows: rng.below(3) === 0, dateTimeZone: rng.below(2) === 0 ? 'utc' : 'local' }
    const fromZip = await readWorkbook(file, options, false)
    stats.codes.set(fromZip.code, (stats.codes.get(fromZip.code) ?? 0) + 1)
    for (const sheet of fromZip.sheets) {
        stats.codes.set(`sheet ${sheet.code}`, (stats.codes.get(`sheet ${sheet.code}`) ?? 0) + 1)
        stats.rows += sheet.rows.length
    }
    const saved = ODS_SPOOL.minimumDroppedBytes
    ODS_SPOOL.minimumDroppedBytes = 0
    let fromSpool: Result
    try {
        fromSpool = await readWorkbook(file, options, true)
    } finally {
        ODS_SPOOL.minimumDroppedBytes = saved
    }
    assert.equal(fromSpool.code, fromZip.code, 'open from the zip and from the temporary file')
    assert.equal(fromSpool.sheets.length, fromZip.sheets.length)
    for (let sheet = 0; sheet < fromZip.sheets.length; sheet++) {
        const zip = fromZip.sheets[sheet]
        const spool = fromSpool.sheets[sheet]
        assert.equal(spool.code, zip.code, `sheet ${sheet}: temporary file ${spool.message}, zip ${zip.message}`)
        assert.ok(isDeepStrictEqual(spool.rows, zip.rows), `sheet ${sheet}: other rows from the temporary file`)
    }
    if (fromZip.code === 'OK') await compareBlocks(file, fromZip, options, rng.pick(SMALL_BLOCKS))
}

function dump(iteration: number, file: Buffer): void {
    const directory = process.env.ODS_FUZZ_DUMP
    if (!directory) return
    fs.mkdirSync(directory, { recursive: true })
    fs.writeFileSync(path.join(directory, `mutant-${SEED}-${iteration}.ods`), file)
}

test(`mutated .ods files end in XlsxReadError or a clean read (${ITERATIONS} mutants, seed ${SEED})`, { timeout: 7200000 }, async () => {
    const contents = seeds()
    for (const content of contents) {
        const clean = await readWorkbook(build(content), { dates: true, blankRows: false, dateTimeZone: 'utc' }, false)
        assert.equal(clean.code, 'OK')
        for (const sheet of clean.sheets) assert.equal(sheet.code, 'OK', sheet.message)
    }
    const rng = new Prng(SEED)
    const failures: string[] = []
    let count = 0
    let slowest = 0
    for (let iteration = 0; iteration < ITERATIONS; iteration++) {
        const file = mutate(contents, rng)
        const started = process.cpuUsage()
        try {
            await exercise(file, rng)
            const used = process.cpuUsage(started)
            const milliseconds = Math.round((used.user + used.system) / 1000)
            slowest = Math.max(slowest, milliseconds)
            assert.ok(milliseconds < MUTANT_PROCESSOR_LIMIT_MS, `${milliseconds} ms of processor time`)
        } catch (error) {
            count++
            dump(iteration, file)
            if (failures.length < SHOWN_FAILURES) failures.push(`mutant ${iteration}: ${(error as Error).stack?.substring(0, 1200)}`)
        }
    }
    if (process.env.ODS_FUZZ_REPORT) console.log(JSON.stringify({ seed: SEED, mutants: ITERATIONS, failures: count, slowest, rows: stats.rows, spooled: stats.spooled, codes: Object.fromEntries(stats.codes) }))
    assert.equal(count, 0, `${count} of ${ITERATIONS} mutants failed\n${failures.join('\n')}`)
    assert.ok(stats.spooled > ITERATIONS / 10, `only ${stats.spooled} reads from a temporary file`)
})
