import { NamespaceAttributes, NamespaceHandler, NamespaceScanner, NamespaceScope } from './namespace-scanner'
import { ownText } from './own-text'
import { XlsxReadError } from './xlsx-read-error'
import { MAX_SHEET_NAME_CHARS } from './xlsx-reader'
import type { SheetState } from './xlsx-reader'

export const OFFICE_SPACE = 1
export const STYLE_SPACE = 2
export const TABLE_SPACE = 3
export const TEXT_SPACE = 4
export const CALCEXT_SPACE = 5
/** The order gives the numbers above. */
export const ODS_NAMESPACES: readonly string[] = [
    'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
    'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
    'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
    'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
    'urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0'
]
export const CONTENT_PART = 'content.xml'

const MAX_ODS_SHEETS = 4096
const MAX_HIDDEN_STYLES = 65536
const MAX_HIDDEN_STYLE_CHARS = 4194304
const MAX_STYLE_NAME_CHARS = 1024
/** LibreOffice stores the saved cells of a linked file as a table with a name such as `'file:///C:/data/book.ods'#Sheet1`. */
const EXTERNAL_LINK_TABLE = /^'[A-Za-z][A-Za-z0-9+.-]*:[^#]*'#[^]/

const BEFORE_ROOT = 0
const IN_DOCUMENT = 1
const IN_STYLES = 2
const IN_STYLE = 3
const IN_BODY = 4
const IN_SPREADSHEET = 5

export interface OdsSheet {
    readonly name: string
    readonly state: SheetState
    /** The offset of the `<` of the start tag, in the inflated bytes of the part. */
    readonly start: number
    /** The offset after the `>` of the end tag. */
    end: number
}

/** The pre-pass over `content.xml`: the name, the state and the byte range of each sheet. It skips the content of each table. */
export class OdsIndexHandler implements NamespaceHandler {
    wantsText = false
    scanner!: NamespaceScanner
    readonly sheets: OdsSheet[] = []
    /** The namespaces around the tables. All tables have the same parent. */
    scope: NamespaceScope | undefined

    private place = BEFORE_ROOT
    private inSkipped = false
    private styleName: string | undefined
    private readonly hiddenStyles = new Set<string>()
    private hiddenStyleChars = 0
    private sawRoot = false
    private sawBody = false
    private sawSpreadsheet = false
    private openSheet: OdsSheet | undefined

    open(name: string, attributes: NamespaceAttributes): void {
        const space = this.scanner.elementSpace
        switch (this.place) {
            case BEFORE_ROOT:
                this.openRoot(space, name)
                return
            case IN_DOCUMENT:
                if (space === OFFICE_SPACE && name === 'automatic-styles') this.place = IN_STYLES
                else if (space === OFFICE_SPACE && name === 'body') this.openBody()
                else this.skip()
                return
            case IN_STYLES:
                if (space === STYLE_SPACE && name === 'style' && attributes.getIn(STYLE_SPACE, 'family') === 'table') {
                    this.styleName = attributes.getIn(STYLE_SPACE, 'name')
                    this.place = IN_STYLE
                } else {
                    this.skip()
                }
                return
            case IN_STYLE:
                if (space === STYLE_SPACE && name === 'table-properties' && attributes.getIn(TABLE_SPACE, 'display') === 'false') this.hideStyle()
                this.skip()
                return
            case IN_BODY:
                this.openBodyChild(space, name)
                return
            case IN_SPREADSHEET:
                if (space === TABLE_SPACE && name === 'table') this.openTable(attributes)
                this.skip()
        }
    }

    text(): void {}

    close(): void {
        if (this.inSkipped) {
            this.inSkipped = false
            if (this.openSheet !== undefined) this.openSheet.end = this.scanner.tokenEnd
            this.openSheet = undefined
            return
        }
        switch (this.place) {
            case IN_SPREADSHEET: this.place = IN_BODY; break
            case IN_STYLE: this.place = IN_STYLES; break
            case IN_STYLES:
            case IN_BODY: this.place = IN_DOCUMENT; break
            case IN_DOCUMENT: this.place = BEFORE_ROOT; break
        }
    }

    finish(): void {
        if (!this.sawSpreadsheet) throw new XlsxReadError('BAD_XML', `${CONTENT_PART} is not a valid OpenDocument part: it has no office:spreadsheet element.`)
    }

    private skip(): void {
        this.inSkipped = true
        this.scanner.skipElement()
    }

    private openRoot(space: number, name: string): void {
        if (this.sawRoot) throw new XlsxReadError('BAD_XML', `${CONTENT_PART} is not valid XML: the part has more than one root element`)
        this.sawRoot = true
        if (space !== OFFICE_SPACE || name !== 'document-content') {
            throw new XlsxReadError('BAD_XML', `${CONTENT_PART} is not a valid OpenDocument part: the root element is "${name.substring(0, 100)}", not "office:document-content".`)
        }
        this.place = IN_DOCUMENT
    }

    private openBody(): void {
        if (this.sawBody) this.refuseSecond('office:body')
        this.sawBody = true
        this.place = IN_BODY
    }

    private openBodyChild(space: number, name: string): void {
        if (space !== OFFICE_SPACE || name !== 'spreadsheet') {
            throw new XlsxReadError('UNSUPPORTED', `The file is an OpenDocument file of the type "${name.substring(0, 100)}", not a spreadsheet.`)
        }
        if (this.sawSpreadsheet) this.refuseSecond('office:spreadsheet')
        this.sawSpreadsheet = true
        this.place = IN_SPREADSHEET
    }

    private refuseSecond(name: string): never {
        throw new XlsxReadError('BAD_XML', `${CONTENT_PART} is not a valid OpenDocument part: it has more than one ${name} element.`)
    }

    private hideStyle(): void {
        const name = this.styleName
        const hidden = this.hiddenStyles
        if (name === undefined || name.length > MAX_STYLE_NAME_CHARS || hidden.has(name)) return
        if (hidden.size >= MAX_HIDDEN_STYLES) throw new XlsxReadError('LIMIT', `The .ods file has more than ${MAX_HIDDEN_STYLES} hidden table styles`)
        this.hiddenStyleChars += name.length
        if (this.hiddenStyleChars > MAX_HIDDEN_STYLE_CHARS) {
            throw new XlsxReadError('LIMIT', `The .ods file has more than ${MAX_HIDDEN_STYLE_CHARS} characters in the names of its hidden table styles`)
        }
        hidden.add(ownText(name))
    }

    private openTable(attributes: NamespaceAttributes): void {
        const name = attributes.getIn(TABLE_SPACE, 'name') ?? `Sheet${this.sheets.length + 1}`
        if (EXTERNAL_LINK_TABLE.test(name)) return
        if (this.sheets.length >= MAX_ODS_SHEETS) throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_ODS_SHEETS} sheets`)
        if (name.length > MAX_SHEET_NAME_CHARS) throw new XlsxReadError('LIMIT', `A sheet name is longer than ${MAX_SHEET_NAME_CHARS} characters`)
        if (this.scope === undefined) this.scope = this.scanner.outerScope()
        const style = attributes.getIn(TABLE_SPACE, 'style-name')
        const state = style !== undefined && this.hiddenStyles.has(style) ? 'hidden' : 'visible'
        this.openSheet = { name: ownText(name), state, start: this.scanner.tokenStart, end: this.scanner.tokenEnd }
        this.sheets.push(this.openSheet)
    }
}
