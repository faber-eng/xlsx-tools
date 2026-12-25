import { strToU8, Zippable, zipSync } from 'fflate'

export const ODS_TYPE = 'application/vnd.oasis.opendocument.spreadsheet'
const ODF = 'urn:oasis:names:tc:opendocument:xmlns'
export const ODS_DECLARATIONS = `xmlns:office="${ODF}:office:1.0" xmlns:style="${ODF}:style:1.0" xmlns:table="${ODF}:table:1.0" xmlns:text="${ODF}:text:1.0" ` +
    `xmlns:draw="${ODF}:drawing:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"`

export interface OdsOptions {
    /** `null` leaves the entry out. */
    mimetype?: string | null
    manifest?: string | null
    /** `null` leaves the entry out. A `Uint8Array` goes in as it is. */
    content?: string | Uint8Array | null
    stored?: boolean
    extraParts?: Record<string, string>
}

/** The text of `content.xml` around the children of `office:spreadsheet`. */
export function odsContent(tables: string, styles = ''): string {
    return `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${ODS_DECLARATIONS} office:version="1.3">` +
        `<office:automatic-styles>${styles}</office:automatic-styles><office:body><office:spreadsheet>${tables}</office:spreadsheet></office:body></office:document-content>`
}

export function odsTable(name: string, rows = '', attributes = ''): string {
    return `<table:table table:name="${name}"${attributes}>${rows}</table:table>`
}

export function buildOds(tables: string, options: OdsOptions = {}): Buffer {
    const parts: Zippable = {}
    if (options.mimetype !== null) parts.mimetype = [strToU8(options.mimetype ?? ODS_TYPE), { level: 0 }]
    const content = options.content === undefined ? odsContent(tables) : options.content
    if (content !== null) parts['content.xml'] = [typeof content === 'string' ? strToU8(content) : content, { level: options.stored === true ? 0 : 6 }]
    if (options.manifest !== null) {
        const manifest = options.manifest ?? `<?xml version="1.0"?><manifest:manifest xmlns:manifest="${ODF}:manifest:1.0"><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>`
        parts['META-INF/manifest.xml'] = strToU8(manifest)
    }
    for (const name of Object.keys(options.extraParts ?? {})) parts[name] = strToU8((options.extraParts as Record<string, string>)[name])
    return Buffer.from(zipSync(parts, { level: 6 }))
}
