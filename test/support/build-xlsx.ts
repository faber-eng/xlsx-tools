import { strToU8, zipSync } from 'fflate'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PACKAGE_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'

export interface BuildOptions {
    sharedStrings?: string
    styles?: string
    extraParts?: Record<string, string>
    /** Parts to leave out of the zip. Their relationships stay. */
    omitParts?: string[]
    date1904?: boolean
    level?: 0 | 6
}

export function sheetXml(rows: string): string {
    return `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="${MAIN}"><sheetData>${rows}</sheetData></worksheet>`
}

export function sharedStringsXml(strings: string[]): string {
    let items = ''
    for (const text of strings) items += `<si><t>${text}</t></si>`
    return `<?xml version="1.0" encoding="UTF-8"?><sst xmlns="${MAIN}" count="${strings.length}" uniqueCount="${strings.length}">${items}</sst>`
}

/** Builds a small valid .xlsx file around one sheet XML text. */
export function buildXlsx(sheet: string, options: BuildOptions = {}): Buffer {
    let relationships = `<Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>`
    const parts: Record<string, Uint8Array> = {
        '[Content_Types].xml': strToU8(`<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`),
        '_rels/.rels': strToU8(`<?xml version="1.0"?><Relationships xmlns="${PACKAGE_REL}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
        'xl/workbook.xml': strToU8(`<?xml version="1.0"?><workbook xmlns="${MAIN}" xmlns:r="${REL}">${options.date1904 ? '<workbookPr date1904="1"/>' : ''}<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`),
        'xl/worksheets/sheet1.xml': strToU8(sheet)
    }
    if (options.sharedStrings !== undefined) {
        relationships += `<Relationship Id="rId2" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`
        parts['xl/sharedStrings.xml'] = strToU8(options.sharedStrings)
    }
    if (options.styles !== undefined) {
        relationships += `<Relationship Id="rId3" Type="${REL}/styles" Target="styles.xml"/>`
        parts['xl/styles.xml'] = strToU8(options.styles)
    }
    parts['xl/_rels/workbook.xml.rels'] = strToU8(`<?xml version="1.0"?><Relationships xmlns="${PACKAGE_REL}">${relationships}</Relationships>`)
    for (const name of Object.keys(options.extraParts ?? {})) parts[name] = strToU8((options.extraParts as Record<string, string>)[name])
    for (const name of options.omitParts ?? []) delete parts[name]
    return Buffer.from(zipSync(parts, { level: options.level ?? 6 }))
}

/** Changes a field of the central directory entry of one part. `offset` is the field position inside the entry. */
export function patchCentralEntry(file: Buffer, partName: string, offset: number, bytes: number, value: number): Buffer {
    const copy = Buffer.from(file)
    const name = Buffer.from(partName)
    for (let index = 0; index + 46 < copy.length; index++) {
        if (copy.readUInt32LE(index) !== 0x02014b50) continue
        const nameLength = copy.readUInt16LE(index + 28)
        if (copy.subarray(index + 46, index + 46 + nameLength).equals(name)) {
            if (bytes === 2) copy.writeUInt16LE(value, index + offset)
            else copy.writeUInt32LE(value, index + offset)
            return copy
        }
    }
    throw new Error(`${partName} is not in the central directory`)
}
