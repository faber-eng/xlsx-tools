import { parseRunStyle } from './css-style'
import { MAX_RUNS_PER_CELL, PLAIN_FORMAT, RunFormat, RunList, RunProperties, runFormat } from './rich-text'

export const MAX_OPEN_INLINE_TAGS = 256

const TAG_PROPERTIES: ReadonlyMap<string, RunProperties> = new Map<string, RunProperties>([
    ['b', { bold: true }],
    ['strong', { bold: true }],
    ['i', { italic: true }],
    ['em', { italic: true }],
    ['u', { underline: true }],
    ['ins', { underline: true }],
    ['s', { strike: true }],
    ['strike', { strike: true }],
    ['del', { strike: true }],
    ['sub', { verticalAlign: 'subscript' }],
    ['sup', { verticalAlign: 'superscript' }],
    ['span', {}]
])

export const INLINE_TAGS: readonly string[] = Array.from(TAG_PROPERTIES.keys())

/** Set when the input can have rich text. */
export interface HtmlRichText {
    onRunLimit(): void
}

export function htmlRichText(enabled: boolean | undefined, log?: (message: string) => void): HtmlRichText | undefined {
    if (enabled !== true) return undefined
    let reported = false
    return {
        onRunLimit() {
            if (reported) return
            reported = true
            log?.(`A cell has more than ${MAX_RUNS_PER_CELL} parts with a format. The rest of its text has the format of the cell.`)
        }
    }
}

interface OpenTag {
    /** The entry of `INLINE_TAGS`, so that no tag keeps a piece of the input. */
    name: string
    own: RunProperties
    total: RunProperties
    format: RunFormat
}

/** The inline tags that are open in one cell, and the runs that they give. */
export class CellFormats {
    private readonly open: OpenTag[] = []
    private readonly ignored = new Map<string, number>()
    private readonly list = new RunList()

    constructor(private readonly richText: HtmlRichText) {}

    openTag(tag: string, style: string | undefined): void {
        const name = INLINE_TAGS[INLINE_TAGS.indexOf(tag)]
        if (name === undefined) return
        if (this.open.length >= MAX_OPEN_INLINE_TAGS) {
            this.ignored.set(name, (this.ignored.get(name) ?? 0) + 1)
            return
        }
        const tagProperties = TAG_PROPERTIES.get(name) as RunProperties
        const own = style === undefined ? tagProperties : { ...tagProperties, ...parseRunStyle(style) }
        const total = { ...this.open[this.open.length - 1]?.total, ...own }
        this.open.push({ name, own, total, format: runFormat(total) })
    }

    /** Closes the nearest open tag with the name. */
    closeTag(name: string): void {
        const ignored = this.ignored.get(name)
        if (ignored !== undefined && ignored > 0) {
            this.ignored.set(name, ignored - 1)
            return
        }
        const open = this.open
        let position = open.length - 1
        while (position >= 0 && open[position].name !== name) position--
        if (position < 0) return
        open.splice(position, 1)
        for (let index = position; index < open.length; index++) {
            open[index].total = { ...open[index - 1]?.total, ...open[index].own }
            open[index].format = runFormat(open[index].total)
        }
    }

    /** The cell text got characters from `start`. */
    mark(start: number): void {
        const format = this.open.length === 0 ? PLAIN_FORMAT : this.open[this.open.length - 1].format
        if (!this.list.add(start, format)) this.richText.onRunLimit()
    }

    /** The cell text lost its characters from `length`. */
    cut(length: number): void {
        this.list.cut(length)
    }

    runs(text: string): Uint32Array | undefined {
        return this.list.finish(text)
    }
}
