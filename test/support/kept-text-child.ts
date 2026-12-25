import * as zlib from 'zlib'
import { Writable } from 'stream'
import { createXlsxWriter, openTemplate, openWorkbook } from '../../index'
import { findOdsContent, readOdsIndex } from '../../src/ods-package'
import { OdsWorkbookReader } from '../../src/ods-reader'
import { BufferByteSource, StreamRegistry, ZipArchive } from '../../src/zip-reader'
import { ODS_DECLARATIONS } from './build-ods'

const ITEMS = 1200
const PADDING = ' '.repeat(65536)
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PACKAGE_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
const EXCEL_2003 = 'urn:schemas-microsoft-com:office:spreadsheet'

type Pieces = string | Iterable<string>

function* spread(before: string, item: (index: number) => string, after: string, padding = PADDING): Iterable<string> {
    yield before
    for (let index = 0; index < ITEMS; index++) yield item(index) + padding
    yield after
}

async function deflated(pieces: Pieces): Promise<{ data: Buffer, crc: number, size: number }> {
    const stream = zlib.createDeflateRaw({ level: 1 })
    const output: Buffer[] = []
    let crc = 0
    let size = 0
    stream.on('data', (chunk: Buffer) => output.push(chunk))
    const ended = new Promise(resolve => stream.on('end', resolve))
    for (const piece of typeof pieces === 'string' ? [pieces] : pieces) {
        const bytes = Buffer.from(piece)
        crc = zlib.crc32(bytes, crc)
        size += bytes.length
        if (!stream.write(bytes)) await new Promise(resolve => stream.once('drain', resolve))
    }
    stream.end()
    await ended
    return { data: Buffer.concat(output), crc, size }
}

/** Makes a zip without the full text of a part in memory, so the heap limit of this process tests the reader only. */
async function zip(parts: Record<string, Pieces>): Promise<Buffer> {
    const body: Buffer[] = []
    const directory: Buffer[] = []
    let offset = 0
    for (const name of Object.keys(parts)) {
        const { data, crc, size } = await deflated(parts[name])
        const nameBytes = Buffer.from(name)
        const local = Buffer.alloc(30)
        local.writeUInt32LE(0x04034b50, 0)
        local.writeUInt16LE(20, 4)
        local.writeUInt16LE(8, 8)
        local.writeUInt32LE(crc, 14)
        local.writeUInt32LE(data.length, 18)
        local.writeUInt32LE(size, 22)
        local.writeUInt16LE(nameBytes.length, 26)
        const central = Buffer.alloc(46)
        central.writeUInt32LE(0x02014b50, 0)
        central.writeUInt16LE(20, 4)
        central.writeUInt16LE(20, 6)
        central.writeUInt16LE(8, 10)
        central.writeUInt32LE(crc, 16)
        central.writeUInt32LE(data.length, 20)
        central.writeUInt32LE(size, 24)
        central.writeUInt16LE(nameBytes.length, 28)
        central.writeUInt32LE(offset, 42)
        body.push(local, nameBytes, data)
        directory.push(central, nameBytes)
        offset += 30 + nameBytes.length + data.length
    }
    const directoryBytes = Buffer.concat(directory)
    const end = Buffer.alloc(22)
    end.writeUInt32LE(0x06054b50, 0)
    end.writeUInt16LE(Object.keys(parts).length, 8)
    end.writeUInt16LE(Object.keys(parts).length, 10)
    end.writeUInt32LE(directoryBytes.length, 12)
    end.writeUInt32LE(offset, 16)
    return Buffer.concat([...body, directoryBytes, end])
}

const sheetStart = `<worksheet xmlns="${MAIN}"><sheetData>`
const sheetEnd = '</sheetData></worksheet>'
const typesStart = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
const relationshipsStart = `<Relationships xmlns="${PACKAGE_REL}"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>`
    + `<Relationship Id="rId2" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="${REL}/styles" Target="styles.xml"/>`

function workbook(parts: Record<string, Pieces>): Promise<Buffer> {
    return zip({
        '[Content_Types].xml': typesStart + '</Types>',
        '_rels/.rels': `<Relationships xmlns="${PACKAGE_REL}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
        'xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        'xl/_rels/workbook.xml.rels': relationshipsStart + '</Relationships>',
        'xl/worksheets/sheet1.xml': `${sheetStart}<row r="1"><c r="A1" t="s"><v>0</v></c></row>${sheetEnd}`,
        'xl/sharedStrings.xml': `<sst xmlns="${MAIN}"><si><t>one shared text value</t></si></sst>`,
        'xl/styles.xml': `<styleSheet xmlns="${MAIN}"><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>`,
        ...parts
    })
}

function sheet(before: string, item: (index: number) => string, after = ''): Promise<Buffer> {
    return workbook({ 'xl/worksheets/sheet1.xml': spread(`${sheetStart}<row r="1">${before}`, item, `${after}</row>${sheetEnd}`) })
}

function plain(pieces: Iterable<string>): Promise<Buffer> {
    const bytes: Buffer[] = []
    for (const piece of pieces) bytes.push(Buffer.from(piece))
    return Promise.resolve(Buffer.concat(bytes))
}

function excel2003(before: string, item: (index: number) => string, after: string, padding = PADDING): Promise<Buffer> {
    return plain(spread(`<?xml version="1.0"?><Workbook xmlns="${EXCEL_2003}" xmlns:ss="${EXCEL_2003}">${before}`, item, `${after}</Workbook>`, padding))
}

function columnOf(index: number): string {
    let name = ''
    for (let rest = index + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) name = String.fromCharCode(65 + (rest - 1) % 26) + name
    return name
}

const text = (index: number): string => `A long text value number ${index}`
const inline = (value: string, reference = ''): string => `<c${reference} t="inlineStr"><is><t>${value}</t></is></c>`
const oneRow = '<Worksheet ss:Name="a"><Table><Row>'
const oneRowEnd = '</Row></Table></Worksheet>'
const numberCell = '<Cell><Data ss:Type="Number">1</Data></Cell>'

/** Each element has one attribute less than the element before it, and its tag is close to the longest token. */
function* fallingAttributes(): Iterable<string> {
    const wide = ' '.repeat(900000)
    yield `<worksheet xmlns="${MAIN}">`
    for (let count = 120; count > 0; count--) {
        let tag = '<ext'
        for (let index = 0; index < count; index++) tag += ` a${index}="attribute value ${1000 + index}"`
        yield tag + wide + '></ext>'
    }
    yield `<sheetData><row r="1">${inline('value')}</row></sheetData></worksheet>`
}

const ODS_ROW = '<table:table table:name="A"><table:table-row>'
const ODS_ROW_END = '</table:table-row></table:table>'

function odsFile(before: string, item: (index: number) => string, after?: string): Promise<Buffer> {
    const body = '<office:body><office:spreadsheet>'
    const start = `<office:document-content ${ODS_DECLARATIONS}>`
    const end = '</office:spreadsheet></office:body></office:document-content>'
    if (after !== undefined) return zip({ 'content.xml': spread(start + body + before, item, after + end) })
    return zip({ 'content.xml': before === '' ? spread(start + body, item, end) : spread(start + before, item, `</office:automatic-styles>${body}${end}`) })
}

type Kind = 'open' | 'row' | 'formulas' | 'objects' | 'template' | 'fill' | 'ods-index' | 'ods-row' | 'html-write'

const cases: Record<string, [Kind, () => Promise<Buffer>]> = {
    'xlsx sheet names': ['open', () => workbook({
        'xl/workbook.xml': spread(`<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>`, index => `<sheet name="${text(index)}" sheetId="${index + 1}" r:id="rId1"/>`, '</sheets></workbook>')
    })],
    'xlsx relationships': ['open', () => workbook({
        'xl/_rels/workbook.xml.rels': spread(relationshipsStart, index => `<Relationship Id="relationship-id-${index}" Type="${REL}/worksheet" Target="worksheets/sheet-${index}.xml"/>`, '</Relationships>')
    })],
    'xlsx shared strings': ['row', () => workbook({ 'xl/sharedStrings.xml': spread(`<sst xmlns="${MAIN}">`, index => `<si><t>${text(index)}</t></si>`, '</sst>') })],
    'xlsx one shared string of many pieces': ['row', () => workbook({ 'xl/sharedStrings.xml': spread(`<sst xmlns="${MAIN}"><si>`, index => `<r><t>${text(index)}</t></r>`, '</si></sst>') })],
    'xlsx formula results': ['row', () => sheet('', index => `<c t="str"><v>${text(index)}</v></c>`)],
    'xlsx inline strings': ['row', () => sheet('', index => inline(text(index)))],
    'xlsx one inline string of many pieces': ['row', () => sheet('<c t="inlineStr"><is>', index => `<r><t>${text(index)}</t></r>`, '</is></c>')],
    'xlsx cells that later cells replace': ['row', () => sheet('', index => inline('a text that goes away', ' r="A1"').repeat(70) + inline(text(index), ` r="${columnOf(index + 1)}1"`))],
    'xlsx formulas': ['formulas', () => sheet('', index => `<c><f>SUM(Z100000:Z${200000 + index})</f><v>1</v></c>`)],
    'xlsx elements with fewer and fewer attributes': ['row', () => workbook({ 'xl/worksheets/sheet1.xml': fallingAttributes() })],
    'xlsx object keys': ['objects', () => workbook({
        'xl/worksheets/sheet1.xml': spread(`${sheetStart}<row r="1">`, index => inline(text(index)), `</row><row r="2">${inline('value')}</row>${sheetEnd}`)
    })],
    'SpreadsheetML sheet names': ['open', () => excel2003('', index => `<Worksheet ss:Name="${text(index)}"><Table/></Worksheet>`, '')],
    'SpreadsheetML styles': ['open', () => excel2003('<Styles>', index => `<Style ss:ID="style-with-long-id-${index}" ss:Parent="parent-with-long-id-${index}"><NumberFormat ss:Format="Short Date"/></Style>`, `</Styles>${oneRow}${numberCell}${oneRowEnd}`)],
    'SpreadsheetML cells': ['row', () => excel2003(oneRow, index => `<Cell><Data ss:Type="String">${text(index)}</Data></Cell>`, oneRowEnd)],
    'SpreadsheetML one cell of many pieces': ['row', () => excel2003(`${oneRow}<Cell><Data ss:Type="String">`, text, `</Data></Cell>${oneRowEnd}`, `<!--${PADDING}-->`)],
    'HTML style classes': ['row', () => plain(spread('<html><head>', index => `<style>.a-long-class-name-${index}{mso-number-format:"yyyy\\-mm\\-dd"}</style>`, '</head><body><table><tr><td>1</td></tr></table></body></html>'))],
    'HTML cells': ['row', () => plain(spread('<html><body><table><tr>', index => `<td>${text(index)}</td>`, '</tr></table></body></html>'))],
    'HTML one cell of many pieces': ['row', () => plain(spread('<html><body><table><tr><td>', index => `<b>a-long-word-without-spaces-${index}</b>`, '</td></tr></table></body></html>'))],
    'ods cells': ['ods-row', () => odsFile(ODS_ROW, index => `<table:table-cell><text:p>${text(index)}</text:p></table:table-cell>`, ODS_ROW_END)],
    'ods string values and dates that stay text': ['ods-row', () => odsFile(ODS_ROW, index => index % 2 === 0
        ? `<table:table-cell office:value-type="string" office:string-value="${text(index)}"/>` : `<table:table-cell office:value-type="date" office:date-value="${text(index)}"/>`, ODS_ROW_END)],
    'ods one cell of many pieces': ['ods-row', () => odsFile(`${ODS_ROW}<table:table-cell><text:p>`, index => `<text:span>a-long-word-without-spaces-${index}</text:span>\n`, `</text:p></table:table-cell>${ODS_ROW_END}`)],
    'ods sheet names': ['ods-index', () => odsFile('', index => `<table:table table:name="${text(index)}"/>`)],
    'ods hidden styles': ['ods-index', () => odsFile('<office:automatic-styles>', index => `<style:style style:name="${text(index)}" style:family="table"><style:table-properties table:display="false"/></style:style>`)],
    'template content types': ['template', () => workbook({
        'xl/worksheets/sheet1.xml': `${sheetStart}<row r="1">${inline('{{key}}')}</row>${sheetEnd}`,
        '[Content_Types].xml': spread(typesStart, index => `<Override PartName="/xl/lowercase/part${index}.xml" ContentType="application/x-lowercase-type-${index}"/>`, '</Types>')
    })],
    'template cell styles': ['template', () => workbook({
        'xl/worksheets/sheet1.xml': `${sheetStart}<row r="1">${inline('{{key}}')}</row>${sheetEnd}`,
        'xl/styles.xml': spread(`<styleSheet xmlns="${MAIN}"><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0">`, index => `<alignment horizontal="a long value ${index}"/>`, '</xf></cellXfs></styleSheet>')
    })],
    'template shared formulas': ['template', () => sheet(inline('{{key}}'), index => `<c><f t="shared" si="${index}" ref="A1">SUM(1,2,3,4,${200000 + index})</f><v>1</v></c>`)],
    'template formulas that need hidden names': ['fill', () => workbook({
        'xl/worksheets/sheet1.xml': spread(sheetStart, index => `<row r="${index + 1}"><c r="A${index + 1}"><f>SUM(Data_with_a_long_name!$A$${2000 + index})</f><v>1</v></c></row>`, `<row r="1600">${inline('{{key}}')}</row>${sheetEnd}`),
        'xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Data_with_a_long_name" sheetId="1" r:id="rId1"/></sheets></workbook>`
    })],
    'writer HTML styles and links': ['html-write', async () => Buffer.alloc(0)],
    'template fill that drops most of the text': ['fill', () => workbook({
        'xl/worksheets/sheet1.xml': spread(`${sheetStart}<row r="1">${inline('{{key}}')}</row><row r="2">`, index => `<c t="str"><f>SUM(1,2,3,4,${200000 + index})</f><v>${PADDING}</v></c>`, `</row>${sheetEnd}`, '')
    })],
    'template markers': ['template', () => sheet('', index => inline(`{{a_long_key_name_${index}}}`))],
    'template cells': ['template', () => sheet(inline('{{key}}'), index => inline(text(index)))],
    'template formulas': ['template', () => sheet(inline('{{key}}'), index => `<c><f>SUM(1,2,3,4,${200000 + index})</f><v>1</v></c>`)],
    'template one cell of many pieces': ['template', () => sheet(`${inline('{{key}}')}<c t="inlineStr"><is>`, index => `<r><t>${text(index)}</t></r>`, '</is></c>')]
}

function keptMegabytes(): number {
    const collect = (global as { gc?: () => void }).gc as () => void
    collect()
    collect()
    return process.memoryUsage().heapUsed / 1048576
}

async function read(kind: Kind, file: Buffer): Promise<unknown> {
    if (kind === 'template') return openTemplate(file)
    if (kind === 'ods-index' || kind === 'ods-row') {
        const registry: StreamRegistry = { streams: new Set(), closed: false }
        const archive = await ZipArchive.open(new BufferByteSource(file))
        const entry = await findOdsContent(archive, registry)
        if (entry === undefined) throw new Error('not an .ods file')
        if (kind === 'ods-index') return readOdsIndex(archive, entry, registry)
        const workbook = await OdsWorkbookReader.open(archive, entry, registry, undefined, undefined)
        for await (const row of workbook.rows(0)) return [workbook, row]
        throw new Error('The file has no row')
    }
    if (kind === 'fill') {
        const template = await openTemplate(file, { maxUncompressedBytes: 1073741824 })
        const writer = template.createWriter(new Writable({ write(_chunk, _encoding, done) { done() } }))
        await writer.writeObjects([{ key: 'a' }, { key: 'b' }])
        await writer.end()
        return template
    }
    if (kind === 'html-write') {
        const writer = createXlsxWriter(new Writable({ write(_chunk, _encoding, done) { done() } }))
        for (let index = 0; index < ITEMS; index++) {
            await writer.writeChunk(`<tr><td style="font-family: A long font name ${index}"><a href="https://example.com/${index}">${text(index)}</a></td></tr>${PADDING}`)
        }
        return writer
    }
    const opened = await openWorkbook(file)
    if (kind === 'open') return opened
    const rows = kind === 'objects' ? opened.objects(0) : opened.rows(0, { formulas: kind === 'formulas' } as { formulas: false })
    for await (const row of rows) return [opened, row]
    throw new Error('The file has no row')
}

async function main(): Promise<void> {
    const name = process.argv[2]
    if (name === undefined) {
        console.log(JSON.stringify(Object.keys(cases)))
        return
    }
    const [kind, make] = cases[name]
    const file = await make()
    const before = keptMegabytes()
    const kept = await read(kind, file)
    const megabytes = keptMegabytes() - before
    console.log(JSON.stringify({ megabytes, kept: kept !== undefined }))
    process.exit(0)
}

main().catch(error => { console.error(error); process.exit(1) })
