import { htmlNamedReferences } from './html-entities'
import { decodeLatin1View, EightBitEncoding, WINDOWS_1252_HIGH } from './text-encoding'
import { XlsxReadError } from './xlsx-read-error'

export const MAX_HTML_TAG_CHARS = 1048576
export const MAX_HTML_ATTRIBUTES = 256
export const MAX_HTML_REFERENCE_CHARS = 32
export const MAX_HTML_STYLE_CHARS = 1048576
const MAX_TAG_NAME_CHARS = 256

/** `text` means that the input is a decoded string, not a latin1 view of bytes. */
export type HtmlTokenizerEncoding = EightBitEncoding | 'text'

const MODE_TEXT = 0
const MODE_COMMENT = 1
const MODE_DECLARATION = 2
const MODE_RAW = 3
const MODE_PLAINTEXT = 4
const MODE_TAG = 5
const MODE_END_TAG = 6

const TAG_BEFORE_NAME = 0
const TAG_NAME = 1
const TAG_AFTER_NAME = 2
const TAG_BEFORE_VALUE = 3
const TAG_QUOTED = 4
const TAG_UNQUOTED = 5

const RAW_TEXT_ELEMENTS: ReadonlySet<string> = new Set(['script', 'style', 'textarea', 'title', 'xmp', 'iframe', 'noembed', 'noframes', 'noscript'])

export class HtmlAttributes {
    count = 0
    readonly names: string[] = []
    readonly values: string[] = []

    get(name: string): string | undefined {
        for (let index = 0; index < this.count; index++) {
            if (this.names[index] === name) return this.values[index]
        }
        return undefined
    }
}

export interface HtmlTokenHandler {
    /** The tokenizer calls `text` only while this is true. */
    wantsText: boolean
    /** The tokenizer stops after the token that sets this. `resume()` continues. */
    readonly pauseRequested: boolean
    /** `name` is lower-case, with its prefix. `attributes` is set only for the names in `attributeTags`. `offset` is the offset of the `<`. */
    startTag(name: string, attributes: HtmlAttributes | undefined, offset: number): void
    endTag(name: string, offset: number, endOffset: number): void
    text(text: string): void
    /** The text of one style element. The file total is at most `MAX_HTML_STYLE_CHARS`. */
    styleText(text: string): void
    /** The tokenizer calls this before each block of `chars` characters. */
    startBlock?(chars: number): void
}

function isSpace(code: number): boolean {
    return code === 32 || code === 9 || code === 10 || code === 13 || code === 12
}

function isLetter(code: number): boolean {
    const lower = code | 32
    return lower >= 97 && lower <= 122
}

function isNameCharacter(code: number): boolean {
    return isLetter(code) || (code >= 48 && code <= 57) || code === 58 || code === 45 || code === 95
}

function utf8TailLength(view: string, end: number, start: number): number {
    const limit = Math.min(3, end - start)
    for (let back = 1; back <= limit; back++) {
        const code = view.charCodeAt(end - back)
        if (code < 0x80) return 0
        if (code >= 0xc0) {
            const needed = code >= 0xf0 ? 4 : code >= 0xe0 ? 3 : 2
            return needed > back ? back : 0
        }
    }
    return 0
}

function referenceTailLength(view: string, end: number, start: number): number {
    const from = Math.max(start, end - MAX_HTML_REFERENCE_CHARS - 1)
    const ampersand = view.lastIndexOf('&', end - 1)
    if (ampersand < from) return 0
    return view.indexOf(';', ampersand) === -1 ? end - ampersand : 0
}

/**
 * A forgiving HTML tokenizer for the table reader. It is not an HTML5 tree builder. It keeps no unfinished token beyond
 * one tag that the handler reads (1,048,576 characters at most), a name, or a few characters of a reference. It works on a latin1
 * view of the bytes, so each character index is a byte offset. It never loads a file and it knows no DTD.
 */
export class HtmlTokenizer {
    private pending = ''
    private bufferOffset: number
    private isPaused = false
    private blocked = false
    private mode = MODE_TEXT
    private tagName = ''
    private tagStart = 0
    private tagState = TAG_BEFORE_NAME
    private tagQuote = 0
    private tagCollect = false
    private tagText = ''
    private rawName = ''
    private endName = ''
    private endStart = 0
    private styleText = ''
    private styleChars = 0
    private styleDropped = false

    constructor(
        private readonly handler: HtmlTokenHandler,
        private readonly encoding: HtmlTokenizerEncoding,
        private readonly attributeTags: ReadonlySet<string>,
        baseOffset: number,
        private readonly maxTagChars = MAX_HTML_TAG_CHARS
    ) {
        this.bufferOffset = baseOffset
    }

    get paused(): boolean {
        return this.isPaused
    }

    write(view: string): void {
        if (this.isPaused) throw new Error('The HTML tokenizer is paused. Call resume() before write().')
        const buffer = this.pending.length > 0 ? this.pending + view : view
        this.handler.startBlock?.(buffer.length)
        this.process(buffer)
    }

    resume(): void {
        if (!this.isPaused) return
        this.isPaused = false
        const buffer = this.pending
        this.pending = ''
        this.process(buffer)
    }

    /**
     * Gives the text that the tokenizer held back for a reference at the end of the file. It gives no event for an unfinished tag.
     * It fails when the file ends inside a comment, a declaration, a script or style, a plaintext element or a quoted attribute value,
     * because the reader would drop the rest of the file without a sign.
     */
    end(): void {
        const unclosed = this.unclosedConstruct()
        if (unclosed !== undefined) {
            throw new XlsxReadError('BAD_XML', `The HTML file ends inside ${unclosed}. The reader does not drop the rest of the file in silence.`)
        }
        if (this.mode === MODE_TEXT && this.pending.length > 0 && (this.pending.charCodeAt(0) !== 60 || this.pending.length === 1) && this.handler.wantsText) {
            this.emitText(this.pending)
        }
        this.pending = ''
    }

    private unclosedConstruct(): string | undefined {
        switch (this.mode) {
            case MODE_COMMENT: return 'a comment that has no end'
            case MODE_DECLARATION: return 'a declaration that has no end'
            case MODE_RAW: return `a <${this.rawName}> element that has no end tag`
            case MODE_PLAINTEXT: return 'a <plaintext> element, which has no end'
            case MODE_TAG: return this.tagState === TAG_QUOTED ? `an attribute value of a <${this.tagName}> tag that has no closing quote` : undefined
            default: return undefined
        }
    }

    private process(buffer: string): void {
        const length = buffer.length
        let position = 0
        this.blocked = false
        while (position < length && !this.blocked) {
            switch (this.mode) {
                case MODE_TEXT: position = this.scanText(buffer, position, length); break
                case MODE_TAG: position = this.scanTag(buffer, position, length); break
                case MODE_END_TAG: position = this.scanEndTag(buffer, position, length); break
                case MODE_COMMENT: position = this.scanComment(buffer, position, length); break
                case MODE_DECLARATION: position = this.scanDeclaration(buffer, position, length); break
                case MODE_RAW: position = this.scanRaw(buffer, position, length); break
                default:
                    position = length
                    this.blocked = true
            }
            if (this.handler.pauseRequested && !this.blocked) {
                this.bufferOffset += position
                this.pending = buffer.substring(position)
                this.isPaused = true
                return
            }
        }
        this.bufferOffset += position
        this.pending = position < length ? buffer.substring(position) : ''
    }

    private scanText(buffer: string, position: number, length: number): number {
        const handler = this.handler
        const lt = buffer.indexOf('<', position)
        if (lt === -1) {
            if (!handler.wantsText) return length
            let emitEnd = length
            if (this.encoding === 'utf8') emitEnd -= utf8TailLength(buffer, length, position)
            emitEnd = Math.min(emitEnd, length - referenceTailLength(buffer, length, position))
            if (emitEnd > position) this.emitText(buffer.substring(position, emitEnd))
            this.blocked = true
            return Math.max(position, emitEnd)
        }
        if (lt > position && handler.wantsText) this.emitText(buffer.substring(position, lt))
        if (lt + 1 >= length) {
            this.blocked = true
            return lt
        }
        const next = buffer.charCodeAt(lt + 1)
        if (next === 33) {
            if (length - lt < 4) {
                this.blocked = true
                return lt
            }
            if (buffer.startsWith('<!--', lt)) {
                this.mode = MODE_COMMENT
                return lt + 2
            }
            this.mode = MODE_DECLARATION
            return lt + 2
        }
        if (next === 63) {
            this.mode = MODE_DECLARATION
            return lt + 2
        }
        const closing = next === 47
        const nameStart = closing ? lt + 2 : lt + 1
        if (nameStart >= length) {
            this.blocked = true
            return lt
        }
        if (!isLetter(buffer.charCodeAt(nameStart))) {
            if (handler.wantsText) handler.text('<')
            return lt + 1
        }
        let nameEnd = nameStart
        const limit = Math.min(length, nameStart + MAX_TAG_NAME_CHARS)
        while (nameEnd < limit && isNameCharacter(buffer.charCodeAt(nameEnd))) nameEnd++
        if (nameEnd === length && length - nameStart < MAX_TAG_NAME_CHARS) {
            this.blocked = true
            return lt
        }
        const name = buffer.substring(nameStart, nameEnd).toLowerCase()
        if (closing) {
            this.mode = MODE_END_TAG
            this.endName = name
            this.endStart = this.bufferOffset + lt
            return nameEnd
        }
        const collect = this.attributeTags.has(name)
        this.tagName = name
        this.tagStart = this.bufferOffset + lt
        this.tagState = TAG_BEFORE_NAME
        this.tagCollect = collect
        this.tagText = ''
        this.mode = MODE_TAG
        if (!collect) handler.startTag(name, undefined, this.tagStart)
        return nameEnd
    }

    private scanTag(buffer: string, position: number, length: number): number {
        let state = this.tagState
        let quote = this.tagQuote
        let index = position
        let done = false
        while (index < length) {
            const code = buffer.charCodeAt(index)
            if (state === TAG_QUOTED) {
                const close = buffer.indexOf(quote === 34 ? '"' : "'", index)
                if (close === -1) {
                    index = length
                    break
                }
                index = close + 1
                state = TAG_BEFORE_NAME
                continue
            }
            if (code === 62) {
                done = true
                break
            }
            switch (state) {
                case TAG_BEFORE_NAME:
                    if (!isSpace(code) && code !== 47) state = TAG_NAME
                    break
                case TAG_NAME:
                    if (isSpace(code)) state = TAG_AFTER_NAME
                    else if (code === 61) state = TAG_BEFORE_VALUE
                    else if (code === 47) state = TAG_BEFORE_NAME
                    break
                case TAG_AFTER_NAME:
                    if (code === 61) state = TAG_BEFORE_VALUE
                    else if (code === 47) state = TAG_BEFORE_NAME
                    else if (!isSpace(code)) state = TAG_NAME
                    break
                case TAG_BEFORE_VALUE:
                    if (code === 34 || code === 39) {
                        state = TAG_QUOTED
                        quote = code
                    } else if (!isSpace(code)) {
                        state = TAG_UNQUOTED
                    }
                    break
                default:
                    if (isSpace(code)) state = TAG_BEFORE_NAME
            }
            index++
        }
        if (this.tagCollect) {
            this.tagText += buffer.substring(position, index)
            if (this.tagText.length > this.maxTagChars) {
                throw new XlsxReadError('LIMIT', `An HTML <${this.tagName}> tag is longer than ${this.maxTagChars} characters.`)
            }
        }
        if (!done) {
            this.tagState = state
            this.tagQuote = quote
            this.blocked = true
            return length
        }
        if (this.tagCollect) {
            const attributes = this.parseAttributes(this.tagText)
            this.tagText = ''
            this.handler.startTag(this.tagName, attributes, this.tagStart)
        }
        const name = this.tagName
        if (RAW_TEXT_ELEMENTS.has(name)) {
            this.mode = MODE_RAW
            this.rawName = name
            this.styleText = ''
            this.styleDropped = false
        } else if (name === 'plaintext') {
            this.mode = MODE_PLAINTEXT
        } else {
            this.mode = MODE_TEXT
        }
        return index + 1
    }

    private scanEndTag(buffer: string, position: number, length: number): number {
        const close = buffer.indexOf('>', position)
        if (close === -1) {
            this.blocked = true
            return length
        }
        this.mode = MODE_TEXT
        this.handler.endTag(this.endName, this.endStart, this.bufferOffset + close + 1)
        return close + 1
    }

    private scanComment(buffer: string, position: number, length: number): number {
        const end = buffer.indexOf('-->', position)
        if (end !== -1) {
            this.mode = MODE_TEXT
            return end + 3
        }
        this.blocked = true
        return Math.max(position, length - 2)
    }

    private scanDeclaration(buffer: string, position: number, length: number): number {
        const end = buffer.indexOf('>', position)
        if (end !== -1) {
            this.mode = MODE_TEXT
            return end + 1
        }
        this.blocked = true
        return length
    }

    private scanRaw(buffer: string, position: number, length: number): number {
        const name = this.rawName
        const nameLength = name.length
        const isStyle = name === 'style'
        let search = position
        for (;;) {
            const candidate = buffer.indexOf('</', search)
            if (candidate === -1) {
                const keep = Math.max(position, length - (nameLength + 2))
                if (isStyle) this.appendStyle(buffer.substring(position, keep))
                this.blocked = true
                return keep
            }
            if (candidate + 2 + nameLength >= length) {
                if (isStyle) this.appendStyle(buffer.substring(position, candidate))
                this.blocked = true
                return candidate
            }
            let matches = true
            for (let offset = 0; offset < nameLength; offset++) {
                if ((buffer.charCodeAt(candidate + 2 + offset) | 32) !== name.charCodeAt(offset)) {
                    matches = false
                    break
                }
            }
            if (matches) {
                const after = buffer.charCodeAt(candidate + 2 + nameLength)
                matches = isSpace(after) || after === 47 || after === 62
            }
            if (matches) {
                if (isStyle) {
                    this.appendStyle(buffer.substring(position, candidate))
                    this.flushStyle()
                }
                this.mode = MODE_TEXT
                return candidate
            }
            search = candidate + 2
        }
    }

    private appendStyle(content: string): void {
        if (this.styleDropped || content.length === 0) return
        if (this.styleChars + content.length > MAX_HTML_STYLE_CHARS) {
            this.styleDropped = true
            this.styleText = ''
            return
        }
        this.styleChars += content.length
        this.styleText += content
    }

    private flushStyle(): void {
        if (!this.styleDropped && this.styleText.length > 0) this.handler.styleText(this.encoding === 'text' ? this.styleText : decodeLatin1View(this.styleText, this.encoding))
        this.styleText = ''
    }

    private emitText(raw: string): void {
        this.handler.text(this.decode(raw))
    }

    private decode(raw: string, inAttribute = false): string {
        let text = this.encoding === 'text' ? raw : decodeLatin1View(raw, this.encoding)
        if (text.indexOf('&') !== -1) text = resolveReferences(text, inAttribute)
        if (text.indexOf('\u0000') !== -1) text = text.replace(/\u0000/g, '�')
        return text
    }

    private parseAttributes(text: string): HtmlAttributes {
        const attributes = new HtmlAttributes()
        const length = text.length
        let index = 0
        let count = 0
        for (;;) {
            while (index < length && (isSpace(text.charCodeAt(index)) || text.charCodeAt(index) === 47)) index++
            if (index >= length) break
            const nameStart = index
            index++
            for (;;) {
                if (index >= length) break
                const code = text.charCodeAt(index)
                if (isSpace(code) || code === 61 || code === 47) break
                index++
            }
            const name = text.substring(nameStart, index).toLowerCase()
            while (index < length && isSpace(text.charCodeAt(index))) index++
            let value = ''
            if (index < length && text.charCodeAt(index) === 61) {
                index++
                while (index < length && isSpace(text.charCodeAt(index))) index++
                if (index < length) {
                    const first = text.charCodeAt(index)
                    if (first === 34 || first === 39) {
                        const close = text.indexOf(first === 34 ? '"' : "'", index + 1)
                        value = text.substring(index + 1, close === -1 ? length : close)
                        index = close === -1 ? length : close + 1
                    } else {
                        const valueStart = index
                        while (index < length && !isSpace(text.charCodeAt(index))) index++
                        value = text.substring(valueStart, index)
                    }
                }
            }
            if (count >= MAX_HTML_ATTRIBUTES) {
                throw new XlsxReadError('LIMIT', `An HTML <${this.tagName}> tag has more than ${MAX_HTML_ATTRIBUTES} attributes.`)
            }
            attributes.names[count] = name
            attributes.values[count] = this.decode(value, true)
            count++
            attributes.count = count
        }
        return attributes
    }
}

const MAX_LEGACY_NAME_CHARS = 6
const BASIC_REFERENCES: ReadonlyMap<string, string> = new Map([['amp;', '&'], ['lt;', '<'], ['gt;', '>'], ['quot;', '"'], ['apos;', "'"]])

let referenceReplacement = ''

function isAlphanumeric(code: number): boolean {
    return (code >= 48 && code <= 57) || (code >= 65 && code <= 90) || (code >= 97 && code <= 122)
}

/**
 * Resolves the references in decoded text with the rules of the HTML standard. Each reference expands once.
 * A reference that the standard does not know stays as written. In an attribute value, a name without a semicolon
 * that a letter, a digit or `=` follows stays as written.
 */
export function resolveReferences(text: string, inAttribute = false): string {
    let result = ''
    let last = 0
    let ampersand = text.indexOf('&')
    while (ampersand !== -1) {
        const end = matchReference(text, ampersand + 1, inAttribute)
        if (end !== -1) {
            result += text.substring(last, ampersand) + referenceReplacement
            last = end
            ampersand = text.indexOf('&', last)
        } else {
            ampersand = text.indexOf('&', ampersand + 1)
        }
    }
    return last === 0 ? text : result + text.substring(last)
}

function matchReference(text: string, start: number, inAttribute: boolean): number {
    const first = text.charCodeAt(start)
    if (first === 35) return matchNumericReference(text, start)
    if (!isAlphanumeric(first)) return -1
    const limit = Math.min(text.length, start + MAX_HTML_REFERENCE_CHARS)
    let nameEnd = start + 1
    while (nameEnd < limit && isAlphanumeric(text.charCodeAt(nameEnd))) nameEnd++
    if (nameEnd - start < 2) return -1
    if (nameEnd < text.length && text.charCodeAt(nameEnd) === 59) {
        const name = text.substring(start, nameEnd + 1)
        const basic = BASIC_REFERENCES.get(name)
        const replacement = basic !== undefined ? basic : htmlNamedReferences().get(name)
        if (replacement !== undefined) {
            referenceReplacement = replacement
            return nameEnd + 1
        }
    }
    const table = htmlNamedReferences()
    for (let length = Math.min(MAX_LEGACY_NAME_CHARS, nameEnd - start); length >= 2; length--) {
        const replacement = table.get(text.substring(start, start + length))
        if (replacement === undefined) continue
        if (inAttribute) {
            const after = text.charCodeAt(start + length)
            if (after === 61 || isAlphanumeric(after)) return -1
        }
        referenceReplacement = replacement
        return start + length
    }
    return -1
}

function matchNumericReference(text: string, start: number): number {
    const hex = (text.charCodeAt(start + 1) | 32) === 120
    const digitsStart = hex ? start + 2 : start + 1
    const limit = Math.min(text.length, start + MAX_HTML_REFERENCE_CHARS)
    let value = 0
    let index = digitsStart
    for (; index < limit; index++) {
        const code = text.charCodeAt(index)
        let digit: number
        if (code >= 48 && code <= 57) digit = code - 48
        else if (hex && (code | 32) >= 97 && (code | 32) <= 102) digit = (code | 32) - 87
        else break
        value = value * (hex ? 16 : 10) + digit
        if (value > 0x10ffff) value = 0x110000
    }
    if (index === digitsStart) return -1
    if (index === limit && limit < text.length && isHexOrDecimalDigit(text.charCodeAt(index), hex)) return -1
    if (value === 0 || value > 0x10ffff || (value >= 0xd800 && value <= 0xdfff)) referenceReplacement = '\uFFFD'
    else if (value >= 0x80 && value <= 0x9f) referenceReplacement = String.fromCharCode(WINDOWS_1252_HIGH[value - 0x80])
    else referenceReplacement = String.fromCodePoint(value)
    return index < text.length && text.charCodeAt(index) === 59 ? index + 1 : index
}

function isHexOrDecimalDigit(code: number, hex: boolean): boolean {
    return (code >= 48 && code <= 57) || (hex && (code | 32) >= 97 && (code | 32) <= 102)
}
