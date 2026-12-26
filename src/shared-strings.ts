import { appendText, BlockTexts } from './own-text'
import { XlsxReadError } from './xlsx-read-error'
import { decodeEscapes } from './read-values'
import { MAX_XML_TOKEN_CHARS, XmlAttributes, XmlHandler } from './xml-scanner'

export const DEFAULT_MAX_SHARED_STRING_BYTES = 268435456
const CHUNK_CHARS = 65536
const INDEX_BYTES_PER_STRING = 6
const MAX_TOTAL_CHARS = 0xfffffff0
const INITIAL_CAPACITY = 1024

/**
 * The shared strings of a workbook in a compact form. The text is in joined chunks of about 65,536
 * characters. Each string has a 4 byte start offset and a 2 byte chunk number. The size is the
 * text (2 bytes for each character) plus 6 bytes for each string. `add` stops with an error past the limit.
 */
export class SharedStringTable {
    private chunks: string[] = []
    private chunkBase: number[] = []
    private parts: string[] = []
    private partChars = 0
    private totalChars = 0
    private starts = new Uint32Array(INITIAL_CAPACITY + 1)
    private chunkOf = new Uint16Array(INITIAL_CAPACITY)
    private stringCount = 0

    constructor(private readonly maxBytes: number) {}

    get count(): number {
        return this.stringCount
    }

    get bytes(): number {
        return this.totalChars * 2 + this.stringCount * INDEX_BYTES_PER_STRING
    }

    exceeds(limit: number): boolean {
        return this.bytes > limit
    }

    add(text: string): void {
        const nextBytes = (this.totalChars + text.length) * 2 + (this.stringCount + 1) * INDEX_BYTES_PER_STRING
        if (nextBytes > this.maxBytes || this.totalChars + text.length > MAX_TOTAL_CHARS) {
            throw new XlsxReadError('LIMIT',
                `The shared string table is larger than ${this.maxBytes} bytes. Set the maxSharedStringBytes option to a higher value.`)
        }
        if (this.stringCount === this.chunkOf.length) this.grow()
        if (this.parts.length === 0) this.chunkBase[this.chunks.length] = this.totalChars
        this.starts[this.stringCount] = this.totalChars
        this.chunkOf[this.stringCount] = this.chunks.length
        this.parts.push(text)
        this.partChars += text.length
        this.totalChars += text.length
        this.stringCount++
        this.starts[this.stringCount] = this.totalChars
        if (this.partChars >= CHUNK_CHARS) this.sealChunk()
    }

    finish(): void {
        if (this.parts.length > 0) this.sealChunk()
    }

    get(index: number): string | undefined {
        if (index >= this.stringCount) return undefined
        const chunk = this.chunkOf[index]
        const base = this.chunkBase[chunk]
        return this.chunks[chunk].substring(this.starts[index] - base, this.starts[index + 1] - base)
    }

    private sealChunk(): void {
        this.chunks.push(this.parts.join(''))
        this.parts = []
        this.partChars = 0
    }

    private grow(): void {
        const capacity = this.chunkOf.length * 2
        const starts = new Uint32Array(capacity + 1)
        starts.set(this.starts)
        const chunkOf = new Uint16Array(capacity)
        chunkOf.set(this.chunkOf)
        this.starts = starts
        this.chunkOf = chunkOf
    }
}

export class SharedStringsHandler implements XmlHandler {
    wantsText = false
    private phoneticDepth = 0
    private readonly blockTexts = new BlockTexts()
    private current = ''
    private earlierRuns = ''

    constructor(private readonly table: SharedStringTable) {}

    startBlock(chars: number): void {
        this.blockTexts.startBlock(chars)
    }

    open(name: string, _attributes: XmlAttributes): void {
        if (name === 't') {
            if (this.phoneticDepth === 0) {
                if (this.current !== '') this.endRun()
                this.wantsText = true
            }
        } else if (name === 'rPh') {
            this.phoneticDepth++
        } else if (name === 'si') {
            this.current = ''
            this.earlierRuns = ''
        }
    }

    text(text: string): void {
        this.current = appendText(this.current, text)
        if (this.earlierRuns.length + this.current.length > MAX_XML_TOKEN_CHARS) {
            throw new XlsxReadError('LIMIT', `A shared string is longer than ${MAX_XML_TOKEN_CHARS} characters`)
        }
    }

    close(name: string): void {
        if (name === 't') {
            this.wantsText = false
        } else if (name === 'rPh') {
            this.phoneticDepth--
        } else if (name === 'si') {
            const last = decodeEscapes(this.current)
            this.table.add(this.blockTexts.keep(appendText(this.earlierRuns, last)))
            this.current = ''
            this.earlierRuns = ''
        }
    }

    /** Excel decodes `_xHHHH_` in each run alone. */
    private endRun(): void {
        this.earlierRuns = appendText(this.earlierRuns, decodeEscapes(this.current))
        this.current = ''
    }
}
