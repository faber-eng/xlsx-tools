import { NamespaceAttributes, NamespaceHandler, NamespaceScanner } from './namespace-scanner'
import { NUMBER_SPACE, OFFICE_SPACE, STYLE_SPACE } from './ods-spaces'
import { ownText } from './own-text'
import { XlsxReadError } from './xlsx-read-error'

/** Excel has 65,490 cell styles at most. LibreOffice adds named styles to them. */
export const MAX_ODS_CELL_STYLES = 131072
export const MAX_ODS_FORMATS = 65536
export const MAX_ODS_STYLE_CHARS = 4194304
export const MAX_ODS_STYLE_NAME_CHARS = 1024
export const MAX_ODS_STYLE_PARENTS = 16

interface CellStyle {
    parent: string | undefined
    format: string | undefined
}

/** The cell styles and the number formats of one part. It keeps only what tells a duration from a time of day. */
export class OdsStyleTable {
    readonly cells = new Map<string, CellStyle>()
    /** The value is true for a time format that does not start again after 24 hours, such as `[h]:mm`. */
    readonly formats = new Map<string, boolean>()
    /** A file past a limit fails when a read needs the styles, not when it opens. */
    failure: XlsxReadError | undefined
    private readonly sections: [format: string, section: string][] = []
    private chars = 0
    private openFormat = ''

    /** Takes one element of a list of styles. It gives true when the caller must also give the children of the element to `openChild`. */
    open(space: number, name: string, attributes: NamespaceAttributes): boolean {
        if (this.failure !== undefined) return false
        if (space === STYLE_SPACE && name === 'style') {
            if (attributes.getIn(STYLE_SPACE, 'family') === 'table-cell') this.addCell(attributes)
            return false
        }
        if (space !== NUMBER_SPACE) return false
        const format = this.own(attributes.getIn(STYLE_SPACE, 'name'))
        if (format === undefined) return false
        const isTime = name === 'time-style'
        const isDuration = isTime && attributes.getIn(NUMBER_SPACE, 'truncate-on-overflow') === 'false'
        if (!this.hasRoom(this.formats.size + this.sections.length, MAX_ODS_FORMATS, 'number formats', format.length)) return false
        this.formats.set(format, isDuration)
        this.openFormat = format
        return isTime && !isDuration
    }

    /** A format with sections names the format of each other section. One section with a duration is enough. */
    openChild(space: number, name: string, attributes: NamespaceAttributes): void {
        if (space !== STYLE_SPACE || name !== 'map') return
        const section = this.own(attributes.getIn(STYLE_SPACE, 'apply-style-name'))
        if (section === undefined || this.failure !== undefined) return
        if (this.hasRoom(this.formats.size + this.sections.length, MAX_ODS_FORMATS, 'number formats', section.length)) this.sections.push([this.openFormat, section])
    }

    /** A section can come after the format that names it, so this is the last step of a part. */
    finish(): void {
        if (this.failure !== undefined) throw this.failure
        for (const [format, section] of this.sections) {
            if (this.formats.get(section) === true) this.formats.set(format, true)
        }
        this.sections.length = 0
    }

    private addCell(attributes: NamespaceAttributes): void {
        const name = this.own(attributes.getIn(STYLE_SPACE, 'name'))
        if (name === undefined) return
        const parent = this.own(attributes.getIn(STYLE_SPACE, 'parent-style-name'))
        const format = this.own(attributes.getIn(STYLE_SPACE, 'data-style-name'))
        if (this.hasRoom(this.cells.size, MAX_ODS_CELL_STYLES, 'cell styles', name.length + (parent?.length ?? 0) + (format?.length ?? 0))) this.cells.set(name, { parent, format })
    }

    private own(name: string | undefined): string | undefined {
        return name === undefined || name === '' || name.length > MAX_ODS_STYLE_NAME_CHARS ? undefined : ownText(name)
    }

    private hasRoom(used: number, limit: number, kind: string, chars: number): boolean {
        this.chars += chars
        if (used < limit && this.chars <= MAX_ODS_STYLE_CHARS) return true
        const reason = used >= limit ? `${limit} ${kind}` : `${MAX_ODS_STYLE_CHARS} characters in the names of its cell styles and number formats`
        this.failure = new XlsxReadError('LIMIT', `The .ods file has more than ${reason}. With dates: false, the reader does not use them.`)
        this.clear()
        return false
    }

    clear(): void {
        this.cells.clear()
        this.formats.clear()
        this.sections.length = 0
    }
}

function isDuration(style: CellStyle, own: OdsStyleTable, common: OdsStyleTable): boolean {
    let current: CellStyle | undefined = style
    let table = own
    for (let step = 0; step <= MAX_ODS_STYLE_PARENTS && current !== undefined; step++) {
        if (current.format !== undefined) return table.formats.get(current.format) ?? common.formats.get(current.format) ?? false
        current = current.parent === undefined ? undefined : common.cells.get(current.parent)
        table = common
    }
    return false
}

/** The names of the cell styles that show a duration, or `undefined` when the file has none. A style of `content.xml` wins over a style of `styles.xml`. */
export function durationStyles(content: OdsStyleTable, common: OdsStyleTable): ReadonlySet<string> | undefined {
    content.finish()
    common.finish()
    const names = new Set<string>()
    for (const [name, style] of common.cells) {
        if (!content.cells.has(name) && isDuration(style, common, common)) names.add(name)
    }
    for (const [name, style] of content.cells) {
        if (isDuration(style, content, common)) names.add(name)
    }
    return names.size === 0 ? undefined : names
}

const BEFORE_ROOT = 0
const IN_DOCUMENT = 1
const IN_STYLES = 2
const IN_FORMAT = 3

/** Reads `office:styles` of `styles.xml`. The other parts of the file are for pages, not for cells. */
export class OdsCommonStylesHandler implements NamespaceHandler {
    wantsText = false
    scanner!: NamespaceScanner
    readonly table = new OdsStyleTable()
    private place = BEFORE_ROOT
    private inSkipped = false

    open(name: string, attributes: NamespaceAttributes): void {
        const space = this.scanner.elementSpace
        if (this.place === BEFORE_ROOT) {
            this.place = IN_DOCUMENT
            return
        }
        if (this.place === IN_DOCUMENT && space === OFFICE_SPACE && name === 'styles') {
            this.place = IN_STYLES
            return
        }
        if (this.place === IN_STYLES && this.table.open(space, name, attributes)) {
            this.place = IN_FORMAT
            return
        }
        if (this.place === IN_FORMAT) this.table.openChild(space, name, attributes)
        this.inSkipped = true
        this.scanner.skipElement()
    }

    text(): void {}

    close(): void {
        if (this.inSkipped) this.inSkipped = false
        else if (this.place !== BEFORE_ROOT) this.place--
    }
}
