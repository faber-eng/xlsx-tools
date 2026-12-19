import * as fs from 'fs'
import { strToU8, Zip, ZipDeflate, ZipPassThrough } from 'fflate'
import { CT, MAIN_NS, REL_NS } from './build-template'

export type HostileKind = 'strings' | 'rowsAbove' | 'parts' | 'names' | 'masters' | 'wideRow' | 'heldComments' | 'smallComments'

export const HOSTILE_SIZES: Record<HostileKind, number> = {
    strings: 1000000,
    rowsAbove: 500000,
    parts: 19990,
    names: 100000,
    masters: 60000,
    wideRow: 16384,
    heldComments: 30 * 1048576,
    smallComments: 100000
}

interface Part {
    name: string
    chunks: () => Iterable<string>
    stored?: boolean
}

interface PackageOptions {
    shared?: boolean
    extraDefault?: string
    sheet: () => Iterable<string>
    names?: () => Iterable<string>
}

const SHEET_HEAD = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>`
const SHEET_TAIL = '</sheetData></worksheet>'
const WIDE_FORMULA = 'A1+'.repeat(2000) + 'A1'

function areaRow(row: number): string {
    return `<row r="${row}"><c r="A${row}" t="inlineStr"><is><t>{{item}}</t></is></c><c r="B${row}" t="inlineStr"><is><t>{{qty}}</t></is></c></row>`
}

function once(text: string): () => Iterable<string> {
    return () => [text]
}

function* workbook(names: () => Iterable<string>): Iterable<string> {
    yield `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>`
    let opened = false
    for (const chunk of names()) {
        if (!opened) yield '<definedNames>'
        opened = true
        yield chunk
    }
    if (opened) yield '</definedNames>'
    yield '<calcPr calcId="191029"/></workbook>'
}

function basePackage(options: PackageOptions): Part[] {
    const sharedOverride = options.shared ? `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.spreadsheetml.sharedStrings+xml"/>` : ''
    const sharedRelationship = options.shared ? `<Relationship Id="rId2" Type="${REL_NS}/sharedStrings" Target="sharedStrings.xml"/>` : ''
    return [
        {
            name: '[Content_Types].xml',
            chunks: once(`<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${options.extraDefault ?? ''}<Override PartName="/xl/workbook.xml" ContentType="${CT}.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT}.spreadsheetml.worksheet+xml"/>${sharedOverride}</Types>`)
        },
        { name: '_rels/.rels', chunks: once(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`) },
        { name: 'xl/workbook.xml', chunks: () => workbook(options.names ?? (() => [])) },
        { name: 'xl/_rels/workbook.xml.rels', chunks: once(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>${sharedRelationship}</Relationships>`) },
        { name: 'xl/worksheets/sheet1.xml', chunks: options.sheet }
    ]
}

function* sharedStrings(count: number): Iterable<string> {
    yield `<?xml version="1.0"?><sst xmlns="${MAIN_NS}" count="${count}" uniqueCount="${count}"><si><t>{{item}}</t></si><si><t>{{qty}}</t></si>`
    let text = ''
    for (let index = 2; index < count; index++) {
        text += `<si><t>text ${index}</t></si>`
        if (index % 2000 === 0) {
            yield text
            text = ''
        }
    }
    yield text + '</sst>'
}

function* stringsSheet(): Iterable<string> {
    yield SHEET_HEAD
    yield '<row r="1"><c r="A1" t="s"><v>999999</v></c><c r="B1" t="s"><v>500000</v></c></row>'
    yield '<row r="5"><c r="A5" t="s"><v>0</v></c><c r="B5" t="s"><v>1</v></c></row>'
    yield '<row r="6"><c r="A6" t="s"><v>777777</v></c></row>'
    yield SHEET_TAIL
}

function* rowsAboveSheet(rowsAbove: number): Iterable<string> {
    yield SHEET_HEAD
    let text = ''
    for (let row = 1; row <= rowsAbove; row++) {
        text += `<row r="${row}"><c r="A${row}"><v>${row}</v></c></row>`
        if (row % 1000 === 0) {
            yield text
            text = ''
        }
    }
    yield text
    yield areaRow(rowsAbove + 1)
    yield `<row r="${rowsAbove + 2}"><c r="A${rowsAbove + 2}"><f>SUM(A1:A${rowsAbove})</f></c></row>`
    yield SHEET_TAIL
}

function* extraParts(count: number): Iterable<Part> {
    for (let index = 0; index < count; index++) yield { name: `xl/extra/part${index}.dat`, chunks: once(`p${index}`), stored: true }
}

function* names(count: number): Iterable<string> {
    let text = ''
    for (let index = 0; index < count; index++) {
        text += `<definedName name="name${index}">Data!$A$${(index % 3) + 1}</definedName>`
        if (index % 2000 === 0) {
            yield text
            text = ''
        }
    }
    yield '<definedName name="Below">Data!$B$7:$B$8</definedName>'
    yield text
}

/** The masters sit above the area and their children below it. Every `ref` reaches the last child, so all masters are open at one time. */
function* mastersSheet(masterCount: number): Iterable<string> {
    const area = masterCount + 1
    const lastRow = area + masterCount
    yield SHEET_HEAD
    let text = ''
    for (let row = 1; row <= masterCount; row++) {
        text += `<row r="${row}"><c r="B${row}"><f t="shared" ref="B${row}:B${lastRow}" si="${row - 1}">A${row}*2+SUM(A1:A${row})</f><v>1</v></c></row>`
        if (row % 1000 === 0) {
            yield text
            text = ''
        }
    }
    yield text
    yield areaRow(area)
    text = ''
    for (let index = 0; index < masterCount; index++) {
        const row = area + 1 + index
        text += `<row r="${row}"><c r="B${row}"><f t="shared" si="${index}"/><v>1</v></c></row>`
        if (index % 1000 === 999) {
            yield text
            text = ''
        }
    }
    yield text
    yield SHEET_TAIL
}

function* heldCommentsSheet(commentChars: number): Iterable<string> {
    const comment = '<!--' + 'x'.repeat(1000) + '-->'
    yield SHEET_HEAD
    yield '<row r="1"><c r="B1" t="str">'
    for (let written = 0; written < commentChars; written += comment.length * 100) yield comment.repeat(100)
    yield '<f>A5</f><v>old</v></c></row>'
    yield areaRow(5)
    yield SHEET_TAIL
}

function* smallCommentsSheet(rowCount: number): Iterable<string> {
    yield SHEET_HEAD
    let text = ''
    for (let row = 1; row <= rowCount; row++) {
        text += `<row r="${row}"><c r="B${row}" t="str"><!--note ${row}--><?p x?> <f>A${row}</f><v>old</v></c></row>`
        if (row % 1000 === 0) {
            yield text
            text = ''
        }
    }
    yield text
    yield areaRow(rowCount + 1)
    yield SHEET_TAIL
}

function columnLetters(column: number): string {
    let name = ''
    for (let number = column; number > 0; number = Math.floor((number - 1) / 26)) name = String.fromCharCode(65 + ((number - 1) % 26)) + name
    return name
}

function* wideRowSheet(): Iterable<string> {
    yield SHEET_HEAD
    yield '<row r="5"><c r="A5" t="inlineStr"><is><t>{{item}}</t></is></c>'
    for (let column = 2; column <= 16384; column++) yield `<c r="${columnLetters(column)}5"><f>${WIDE_FORMULA}</f></c>`
    yield '</row>'
    yield SHEET_TAIL
}

function partsOf(kind: HostileKind, size: number): Part[] {
    const smallSheet = () => [SHEET_HEAD, areaRow(5), SHEET_TAIL]
    switch (kind) {
        case 'strings': return [...basePackage({ shared: true, sheet: stringsSheet }), { name: 'xl/sharedStrings.xml', chunks: () => sharedStrings(size) }]
        case 'rowsAbove': return basePackage({ sheet: () => rowsAboveSheet(size) })
        case 'parts': return [...basePackage({ extraDefault: '<Default Extension="dat" ContentType="application/octet-stream"/>', sheet: smallSheet }), ...extraParts(size)]
        case 'names': return basePackage({ names: () => names(size), sheet: smallSheet })
        case 'masters': return basePackage({ sheet: () => mastersSheet(size) })
        case 'wideRow': return basePackage({ sheet: wideRowSheet })
        case 'heldComments': return basePackage({ sheet: () => heldCommentsSheet(size) })
        case 'smallComments': return basePackage({ sheet: () => smallCommentsSheet(size) })
    }
}

/** Writes a hostile template part by part, so the memory use of the writer does not depend on the size of the template. */
export function writeHostileTemplate(kind: HostileKind, file: string, size = HOSTILE_SIZES[kind]): void {
    const descriptor = fs.openSync(file, 'w')
    try {
        const zip = new Zip((error, data) => {
            if (error) throw error
            fs.writeSync(descriptor, data)
        })
        for (const part of partsOf(kind, size)) {
            const entry = part.stored ? new ZipPassThrough(part.name) : new ZipDeflate(part.name, { level: 1 })
            zip.add(entry)
            for (const chunk of part.chunks()) entry.push(strToU8(chunk), false)
            entry.push(new Uint8Array(0), true)
        }
        zip.end()
    } finally {
        fs.closeSync(descriptor)
    }
}
