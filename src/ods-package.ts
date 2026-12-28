import { preferDamage } from './entry-damage'
import { NamespaceScanner, NamespaceScope } from './namespace-scanner'
import { CONTENT_PART, OdsIndexHandler, OdsSheet } from './ods-index'
import { ODS_NAMESPACES } from './ods-spaces'
import { OdsCommonStylesHandler, OdsStyleTable, durationStyles } from './ods-styles'
import { decodeLatin1View } from './latin1-view'
import { XlsxReadError } from './xlsx-read-error'
import { XmlAttributes, XmlHandler, XmlScanner } from './xml-scanner'
import { StreamRegistry, ZipArchive, ZipEntry } from './zip-reader'

const MAX_MEDIA_TYPE_BYTES = 1024
const DECLARATION_BYTES = 1024
const STYLES_PART = 'styles.xml'
const SPREADSHEET_TYPES: ReadonlySet<string> = new Set([
    'application/vnd.oasis.opendocument.spreadsheet',
    'application/vnd.oasis.opendocument.spreadsheet-template',
    'application/x-vnd.oasis.opendocument.spreadsheet',
    'application/x-vnd.oasis.opendocument.spreadsheet-template'
])
const OPEN_DOCUMENT_TYPE = /^application\/(?:x-)?vnd\.oasis\.opendocument\./
const OLD_OPEN_OFFICE_TYPE = 'application/vnd.sun.xml.'
const DECLARED_ENCODING = /^<\?xml[ \t\r\n][^>]*?[ \t\r\n]encoding[ \t\r\n]*=[ \t\r\n]*(?:"([^">]*)"|'([^'>]*)')/

export interface OdsContent {
    readonly entry: ZipEntry
    readonly sheets: readonly OdsSheet[]
    readonly scope: NamespaceScope | undefined
    readonly styles: OdsStyleTable
}

export function decodeOdsText(view: string): string {
    return decodeLatin1View(view, 'utf8')
}

export function odsView(block: Buffer, part: string = CONTENT_PART): string {
    const view = block.toString('latin1')
    if (view.indexOf('\u0000') !== -1) throw new XlsxReadError('BAD_XML', `${part} is not valid XML: it has a NUL character.`)
    return view
}

function refuseEncrypted(): never {
    throw new XlsxReadError('ENCRYPTED', 'The .ods file is encrypted. The reader cannot open it, with or without a password.')
}

/** The `content.xml` entry of an OpenDocument spreadsheet, or `undefined` when the zip file is not OpenDocument. Another OpenDocument type is an error. */
export async function findOdsContent(archive: ZipArchive, registry: StreamRegistry): Promise<ZipEntry | undefined> {
    const type = await mediaType(archive, registry)
    const isSpreadsheet = SPREADSHEET_TYPES.has(type)
    if (!isSpreadsheet) {
        if (OPEN_DOCUMENT_TYPE.test(type)) {
            throw new XlsxReadError('UNSUPPORTED', `The file is an OpenDocument file of the type "${type.substring(0, 100)}", not a spreadsheet.`)
        }
        if (type.startsWith(OLD_OPEN_OFFICE_TYPE)) {
            throw new XlsxReadError('UNSUPPORTED', 'The file is an OpenOffice.org 1.x file. Open it in LibreOffice and save it as .ods.')
        }
        if (archive.find('_rels/.rels') !== undefined) return undefined
    }
    const content = archive.find(CONTENT_PART)
    if (content === undefined) {
        if (!isSpreadsheet) return undefined
        if (archive.find('encrypted-package') !== undefined) refuseEncrypted()
        throw new XlsxReadError('MISSING_PART', `The .ods file has no ${CONTENT_PART} part`)
    }
    if (content.encrypted || (content.method === 0 && await manifestSaysEncrypted(archive, registry))) refuseEncrypted()
    return content
}

/** A `mimetype` entry that the reader cannot read gives an empty text, so a damaged extra entry does not stop an `.xlsx` file. */
async function mediaType(archive: ZipArchive, registry: StreamRegistry): Promise<string> {
    const entry = archive.find('mimetype')
    if (entry === undefined || entry.size > MAX_MEDIA_TYPE_BYTES) return ''
    const blocks: Buffer[] = []
    try {
        for await (const block of archive.chunks(entry, registry)) blocks.push(block)
    } catch (error) {
        if (error instanceof XlsxReadError) return ''
        throw error
    }
    const text = Buffer.concat(blocks).toString('latin1').replace(/^\xef\xbb\xbf/, '')
    return text.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '').toLowerCase()
}

class ManifestHandler implements XmlHandler {
    wantsText = false
    scanner!: XmlScanner
    isEncrypted = false
    isDone = false
    private inContent = false

    open(name: string, attributes: XmlAttributes): void {
        if (name === 'file-entry') {
            this.inContent = attributes.get('full-path') === CONTENT_PART
        } else if (name === 'encryption-data' && this.inContent) {
            this.isEncrypted = true
            this.stop()
        }
    }

    text(): void {}

    close(name: string): void {
        if (name === 'file-entry' && this.inContent) this.stop()
    }

    private stop(): void {
        this.isDone = true
        this.scanner.stop()
    }
}

/** An encrypted entry must be stored, so the reader needs the manifest only for a stored `content.xml`. A bad manifest gives no information. */
async function manifestSaysEncrypted(archive: ZipArchive, registry: StreamRegistry): Promise<boolean> {
    const entry = archive.find('META-INF/manifest.xml')
    if (entry === undefined) return false
    const handler = new ManifestHandler()
    const scanner = new XmlScanner(handler, entry.name, { rawDecoder: decodeOdsText })
    handler.scanner = scanner
    try {
        for await (const block of archive.chunks(entry, registry)) {
            scanner.write(block.toString('latin1'))
            if (handler.isDone) break
        }
    } catch (error) {
        if (!(error instanceof XlsxReadError)) throw error
    }
    return handler.isEncrypted
}

function refuseEncoding(label: string, part: string): never {
    throw new XlsxReadError('UNSUPPORTED', `${part} uses the encoding "${label}". The reader opens .ods files in UTF-8.`)
}

/** Gives the length of the UTF-8 byte order mark, 0 or 3. The scanner skips the XML declaration, so this function checks its encoding. */
function checkEncoding(head: Buffer, part: string): number {
    if (head.length >= 2 && ((head[0] === 0xff && head[1] === 0xfe) || (head[0] === 0xfe && head[1] === 0xff))) refuseEncoding('UTF-16', part)
    const markBytes = head.length >= 3 && head[0] === 0xef && head[1] === 0xbb && head[2] === 0xbf ? 3 : 0
    const match = DECLARED_ENCODING.exec(head.toString('latin1', markBytes, DECLARATION_BYTES))
    const label = match === null ? undefined : match[1] ?? match[2]
    if (label !== undefined && !/^(?:utf-8|us-ascii)$/i.test(label)) refuseEncoding(label.substring(0, 100), part)
    return markBytes
}

/** Reads a part one time to its end. So the CRC-32 and the size are checked before the first row. */
async function scanPart(archive: ZipArchive, entry: ZipEntry, registry: StreamRegistry, part: string, handler: OdsIndexHandler | OdsCommonStylesHandler): Promise<void> {
    const chunks = archive.chunks(entry, registry)
    let scanner: NamespaceScanner | undefined
    let head: Buffer = Buffer.alloc(0)
    const start = (): NamespaceScanner => {
        const markBytes = checkEncoding(head, part)
        const created = new NamespaceScanner(handler, part, { namespaces: ODS_NAMESPACES, rawDecoder: decodeOdsText, baseOffset: markBytes })
        handler.scanner = created
        created.write(odsView(head.subarray(markBytes), part))
        return created
    }
    try {
        for (;;) {
            const next = await chunks.next()
            if (next.done === true) break
            if (scanner !== undefined) {
                scanner.write(odsView(next.value, part))
                continue
            }
            head = head.length === 0 ? next.value : Buffer.concat([head, next.value])
            if (head.length >= DECLARATION_BYTES) scanner = start()
        }
        if (scanner === undefined) scanner = start()
        scanner.end()
        if (handler instanceof OdsIndexHandler) handler.finish()
    } catch (error) {
        await preferDamage(chunks, error)
    } finally {
        await chunks.return(undefined)
    }
}

export async function readOdsIndex(archive: ZipArchive, entry: ZipEntry, registry: StreamRegistry): Promise<OdsContent> {
    const handler = new OdsIndexHandler()
    await scanPart(archive, entry, registry, CONTENT_PART, handler)
    return { entry, sheets: handler.sheets, scope: handler.scope, styles: handler.styles }
}

/** The cell styles that show a duration. It clears `content`, so call it one time for a workbook. Most of the number formats of a file from LibreOffice are in `styles.xml`. */
export async function readOdsDurationStyles(archive: ZipArchive, registry: StreamRegistry, content: OdsStyleTable): Promise<ReadonlySet<string> | undefined> {
    const handler = new OdsCommonStylesHandler()
    const entry = archive.find(STYLES_PART)
    try {
        if (entry !== undefined) await scanPart(archive, entry, registry, STYLES_PART, handler)
        return durationStyles(content, handler.table)
    } finally {
        content.clear()
    }
}
