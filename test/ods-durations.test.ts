import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as path from 'path'
import { CellValue, ReadOptions, openWorkbook, readRows } from '../index'
import { OdsWorkbookReader } from '../src/ods-reader'
import { findOdsContent } from '../src/ods-package'
import { BufferByteSource, StreamRegistry, ZipArchive } from '../src/zip-reader'
import { MAX_ODS_CELL_STYLES, MAX_ODS_FORMATS, MAX_ODS_STYLE_CHARS, MAX_ODS_STYLE_NAME_CHARS, MAX_ODS_STYLE_PARENTS, OdsStyleTable } from '../src/ods-styles'
import { ODS_DECLARATIONS, buildOds } from './support/build-ods'

const NUMBER = 'xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"'
const DURATION = '<number:time-style style:name="D" number:truncate-on-overflow="false"><number:hours/></number:time-style>'
const TIME = '<number:time-style style:name="T"><number:hours/></number:time-style>'
const cellStyle = (name: string, format?: string, parent?: string): string =>
    `<style:style style:name="${name}" style:family="table-cell"${format === undefined ? '' : ` style:data-style-name="${format}"`}${parent === undefined ? '' : ` style:parent-style-name="${parent}"`}/>`
const STYLES = DURATION + TIME + cellStyle('d', 'D') + cellStyle('t', 'T')
const time = (attributes = '', value = 'PT36H'): string => `<table:table-cell ${attributes} office:value-type="time" office:time-value="${value}"/>`
const styled = (name: string): string => `table:style-name="${name}"`
const defaults = (name: string): string => `table:default-cell-style-name="${name}"`
const row = (cells: string, attributes = ''): string => `<table:table-row ${attributes}>${cells}</table:table-row>`

function stylesPart(styles: string): string {
    return `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${ODS_DECLARATIONS} ${NUMBER}><office:font-face-decls/>`
        + `<office:styles>${styles}</office:styles><office:automatic-styles>${DURATION.replace('"D"', '"P"')}</office:automatic-styles><office:master-styles/></office:document-styles>`
}

function file(content: string, table: string, common?: string): Buffer {
    const part = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${ODS_DECLARATIONS} ${NUMBER}><office:automatic-styles>${content}</office:automatic-styles>`
        + `<office:body><office:spreadsheet><table:table table:name="A">${table}</table:table></office:spreadsheet></office:body></office:document-content>`
    return buildOds('', { content: part, extraParts: common === undefined ? {} : { 'styles.xml': common } })
}

async function rowsOf(source: Buffer, options: ReadOptions = {}): Promise<CellValue[][]> {
    const rows = await readRows(source, { dateTimeZone: 'utc', ...options }).toArray()
    return rows.map(item => item.values)
}

/** `true` for the number of days, `false` for a date. */
async function kinds(source: Buffer): Promise<boolean[]> {
    const kinds: boolean[] = []
    for (const values of await rowsOf(source)) {
        for (const value of values) {
            assert.ok(value === 1.5 || (value instanceof Date && value.toISOString() === '1900-01-01T12:00:00.000Z'), String(value))
            kinds.push(value === 1.5)
        }
    }
    return kinds
}

test('a file of LibreOffice gives the number of days for each duration format', async () => {
    const workbook = await openWorkbook(path.join(__dirname, 'fixtures', 'read', 'ods', 'libreoffice-durations.ods'))
    const rows = await workbook.rows('Sheet1', { dateTimeZone: 'utc' }).toArray()
    const formats = rows[0].values.map(value => String(value).trim())
    assert.deepEqual(formats, ['[h]:mm', '[hh]:mm:ss', '[mm]:ss', '[ss].00', '[h]:mm;-[h]:mm', '[<1]h:mm;[h]:mm', 'h:mm', 'yyyy-mm-dd [h]:mm', 'yyyy-mm-dd', '[h]" hours"'])
    const days = [0, 0.5, 1, 1.5, 60.5]
    for (let index = 0; index < days.length; index++) {
        const values = rows[index + 1].values
        for (const column of [0, 1, 2, 3, 4, 5, 9]) assert.equal(values[column], days[index], formats[column])
        for (const column of [6, 7, 8]) assert.ok(values[column] instanceof Date, formats[column])
    }
    const repeated = await workbook.rows('Repeat').toArray()
    assert.equal(repeated.length, 20)
    for (const item of repeated) assert.deepEqual(item.values, [1.5, 1.5, 1.5, 1.5])
    await workbook.close()
})

test('the style of a cell wins over the style of the row, and that wins over the style of the column', async () => {
    const columns = `<table:table-column/><table:table-column ${defaults('d')} table:number-columns-repeated="2"/><table:table-column ${defaults('t')}/>`
    const cells = time() + time() + time(styled('t')) + time() + time(styled('d'))
    assert.deepEqual(await kinds(file(STYLES, columns + row(cells))), [false, true, false, false, true])
    assert.deepEqual(await kinds(file(STYLES, columns + row(cells, defaults('d')))), [true, true, false, true, true])
    assert.deepEqual(await kinds(file(STYLES, columns + row(cells, defaults('t')))), [false, false, false, false, true])
    assert.deepEqual(await kinds(file(STYLES, columns + row(time(styled('unknown')) + time(styled('unknown'))))), [false, false])
})

test('columns in groups and header columns count, and repeated cells and rows keep the type', async () => {
    const columns = `<table:table-header-columns><table:table-column/></table:table-header-columns><table:table-column-group><table:table-column-group><table:table-column ${defaults('d')}/>`
        + `</table:table-column-group><table:table-column/></table:table-column-group><table:table-columns><table:table-column ${defaults('d')} table:number-columns-repeated="1000000"/></table:table-columns>`
    const cells = time() + time() + time() + time('table:number-columns-repeated="3"')
    assert.deepEqual(await kinds(file(STYLES, columns + row(cells))), [false, true, false, true, true, true])
    assert.deepEqual(await kinds(file(STYLES, columns + row(cells, 'table:number-rows-repeated="2"'))), [false, true, false, true, true, true, false, true, false, true, true, true])
})

test('the format of a cell style comes from content.xml, from styles.xml and from its parents', async () => {
    const table = row(['auto', 'viaParent', 'viaCommonFormat', 'named', 'ownFormatWins', 'none'].map(name => time(styled(name))).join(''))
    const content = DURATION + TIME + cellStyle('auto', 'D') + cellStyle('viaParent', undefined, 'child') + cellStyle('viaCommonFormat', 'C') + cellStyle('ownFormatWins', 'T', 'named')
        + cellStyle('none', undefined, 'Default')
    const common = stylesPart(DURATION.replace('"D"', '"C"') + cellStyle('Default') + cellStyle('named', 'C') + cellStyle('child', undefined, 'named'))
    assert.deepEqual(await kinds(file(content, table, common)), [true, true, true, true, false, false])
    assert.deepEqual(await kinds(file(content, table)), [true, false, false, false, false, false])
})

test('a name in both parts: content.xml wins, and a common style uses the format of styles.xml', async () => {
    const content = TIME.replace('"T"', '"N"') + cellStyle('own', 'N') + cellStyle('both', 'N')
    const common = stylesPart(DURATION.replace('"D"', '"N"') + cellStyle('both', 'N') + cellStyle('named', 'N'))
    assert.deepEqual(await kinds(file(content, row(['own', 'both', 'named'].map(name => time(styled(name))).join('')), common)), [false, false, true])
})

test('a format with sections, a date style with hours, and a wrong value of the attribute', async () => {
    const map = (name: string): string => `<style:map style:condition="value()&lt;1" style:apply-style-name="${name}"/>`
    const section = (name: string, target: string): string => `<number:time-style style:name="${name}"><number:hours/>${map(target)}</number:time-style>`
    const content = section('S4', 'D') + STYLES + section('S', 'D') + section('S2', 'T') + section('S3', 'missing')
        + '<number:date-style style:name="Y" number:truncate-on-overflow="false"><number:year/></number:date-style>'
        + '<number:time-style style:name="W" number:truncate-on-overflow="true"/>'
        + ['S', 'S2', 'S3', 'S4', 'Y', 'W'].map(name => cellStyle(name.toLowerCase(), name)).join('')
    assert.deepEqual(await kinds(file(content, row(['s', 's2', 's3', 's4', 'y', 'w'].map(name => time(styled(name))).join('')))), [true, false, false, true, false, false])
})

test('dates false, other cell types and other values do not change', async () => {
    const source = file(STYLES, row(time(styled('d')) + time(styled('t')) + time(styled('d'), '-PT6H') + time(styled('d'), 'x') + `<table:table-cell ${styled('d')} office:value-type="date" office:date-value="2024-01-02"/>`))
    assert.deepEqual(await rowsOf(source), [[1.5, new Date(Date.UTC(1900, 0, 1, 12)), -0.25, 'x', new Date(Date.UTC(2024, 0, 2))]])
    assert.deepEqual(await rowsOf(source, { dates: false }), [[1.5, 1.5, -0.25, 'x', 45293]])
})

test('a circle of parents and a long line of parents end', async () => {
    let common = cellStyle('a', undefined, 'b') + cellStyle('b', undefined, 'a') + cellStyle('self', undefined, 'self') + DURATION + cellStyle('p0', 'D')
    for (let step = 1; step <= MAX_ODS_STYLE_PARENTS + 1; step++) common += cellStyle(`p${step}`, undefined, `p${step - 1}`)
    const names = ['a', 'self', `p${MAX_ODS_STYLE_PARENTS}`, `p${MAX_ODS_STYLE_PARENTS + 1}`]
    assert.deepEqual(await kinds(file('', row(names.map(name => time(styled(name))).join('')), stylesPart(common))), [false, false, true, false])
})

test('the number of styles and the characters of their names have a limit, in both parts', async () => {
    const limit = { name: 'XlsxReadError', code: 'LIMIT' }
    const table = row(time(styled('d')))
    const read = (content: string, common?: string): Promise<unknown> => rowsOf(file(content, table, common))
    const refused = async (content: string, common?: string): Promise<void> => {
        const workbook = await openWorkbook(file(content, table, common))
        await assert.rejects(workbook.rows().toArray(), limit)
        assert.deepEqual((await workbook.rows(0, { dates: false }).toArray())[0].values, [1.5])
        await workbook.close()
    }
    const many = (count: number): string => {
        let text = ''
        for (let index = 0; index < count; index++) text += cellStyle(`s${index}`)
        return text
    }
    const manyFormats = (count: number): string => {
        let text = ''
        for (let index = 0; index < count; index++) text += `<number:number-style style:name="N${index}"/>`
        return text
    }
    assert.deepEqual(await kinds(file(many(65490) + manyFormats(65490) + STYLES, table)), [true])
    await read(many(MAX_ODS_CELL_STYLES - 2) + STYLES)
    await refused(many(MAX_ODS_CELL_STYLES - 1) + STYLES)
    await refused('', stylesPart(many(MAX_ODS_CELL_STYLES + 1)))
    await read(manyFormats(MAX_ODS_FORMATS - 2) + STYLES)
    await refused(manyFormats(MAX_ODS_FORMATS - 1) + STYLES)
    await refused(`<number:time-style style:name="M">${'<style:map style:apply-style-name="D"/>'.repeat(MAX_ODS_FORMATS)}</number:time-style>`)
    const long = 'n'.repeat(MAX_ODS_STYLE_NAME_CHARS - 5)
    let names = ''
    for (let index = 0; index <= MAX_ODS_STYLE_CHARS / long.length; index++) names += cellStyle(long + String(10000 + index))
    await refused(names)
    const nameOf = (length: number): string => 'n'.repeat(length)
    const lengths = [MAX_ODS_STYLE_NAME_CHARS, MAX_ODS_STYLE_NAME_CHARS + 1]
    assert.deepEqual(await kinds(file(DURATION + lengths.map(length => cellStyle(nameOf(length), 'D')).join(''), row(lengths.map(length => time(styled(nameOf(length)))).join('')))), [true, false])
})

test('a damaged styles.xml gives an error with its name, and only when the reader needs it', async () => {
    const source = file(STYLES, row(time(styled('d'))), '<office:document-styles')
    await assert.rejects(rowsOf(source), { name: 'XlsxReadError', code: 'BAD_XML', message: /styles\.xml/ })
    assert.deepEqual(await rowsOf(source, { dates: false }), [[1.5]])
})

test('the names of the styles leave the memory after the first read with dates, also when styles.xml is damaged', async () => {
    for (const common of [stylesPart(''), '<office:document-styles']) {
        const registry: StreamRegistry = { streams: new Set(), closed: false }
        const archive = await ZipArchive.open(new BufferByteSource(file(STYLES, row(time(styled('d'))), common)))
        const entry = await findOdsContent(archive, registry)
        assert.ok(entry !== undefined)
        const workbook = await OdsWorkbookReader.open(archive, entry, registry, undefined, undefined)
        const styles = (workbook as unknown as { content: { styles: OdsStyleTable } }).content.styles
        const read = async (dates: boolean): Promise<unknown[]> => {
            const values: unknown[] = []
            for await (const item of workbook.rows(0, { dates })) values.push(...item.values)
            return values
        }
        assert.deepEqual(await read(false), [1.5])
        assert.deepEqual([styles.cells.size, styles.formats.size], [2, 2])
        if (common.endsWith('>')) assert.deepEqual([await read(true), await read(true)], [[1.5], [1.5]])
        else for (let turn = 0; turn < 2; turn++) await assert.rejects(read(true), { code: 'BAD_XML' })
        assert.deepEqual([styles.cells.size, styles.formats.size], [0, 0])
        await workbook.close()
    }
})

test('two reads at the same time and a second read use the same styles', async () => {
    const workbook = await openWorkbook(file('', row(time(styled('named'))), stylesPart(DURATION + cellStyle('named', 'D'))))
    const [first, second] = await Promise.all([workbook.rows().toArray(), workbook.rows().toArray()])
    assert.deepEqual([first[0].values, second[0].values, (await workbook.rows().toArray())[0].values], [[1.5], [1.5], [1.5]])
    await workbook.close()
})
