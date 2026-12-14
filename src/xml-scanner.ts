import { XlsxReadError } from './xlsx-read-error'

export const MAX_XML_TOKEN_CHARS = 1048576
export const MAX_XML_DEPTH = 256
const MAX_ATTRIBUTES = 1024
const MAX_PREFIX_CHARS = 64

export class XmlAttributes {
    readonly names: string[] = []
    readonly values: string[] = []
    count = 0

    get(name: string): string | undefined {
        for (let index = 0; index < this.count; index++) {
            if (this.names[index] === name) return this.values[index]
        }
        return undefined
    }
}

export interface XmlHandler {
    /** The scanner calls `text` only while this is true. This skips the cost of text that the handler ignores. */
    wantsText: boolean
    /** The scanner stops after the event that sets this. `resume()` continues. */
    pauseRequested?: boolean
    open(name: string, attributes: XmlAttributes): void
    text(text: string): void
    close(name: string): void
}

export interface XmlScannerOptions {
    /** Decodes raw text before the references are resolved. Used with a latin1 view of the bytes. */
    rawDecoder?: (view: string) => string
    /** The offset of the first character that `write` gets. */
    baseOffset?: number
}

function isSpace(code: number): boolean {
    return code === 32 || code === 10 || code === 13 || code === 9
}

function localName(name: string): string {
    const colon = name.indexOf(':')
    return colon === -1 ? name : name.substring(colon + 1)
}

/**
 * A pull-fed XML scanner. The caller feeds decoded text blocks with `write`. The scanner keeps only
 * the part of a token that is not complete at the end of a block. A token over 1,048,576 characters
 * is an error. The scanner makes no tree and has no DTD or custom entities. A handler can pause the scanner,
 * so a block that makes many rows does not fill the row queue.
 */
export class XmlScanner {
    private pending = ''
    private pendingOffset = 0
    private depth = 0
    private started = false
    private stopped = false
    private isPaused = false
    private skipName: string | undefined
    private skipDepth = 0
    private start = 0
    private finish = 0
    private readonly attributes = new XmlAttributes()
    private readonly rawDecoder: ((view: string) => string) | undefined

    constructor(private readonly handler: XmlHandler, private readonly partName: string, options: XmlScannerOptions = {}) {
        this.rawDecoder = options.rawDecoder
        this.pendingOffset = options.baseOffset ?? 0
    }

    get paused(): boolean {
        return this.isPaused
    }

    /** Valid inside `open` and `close`: the offset of the `<` of the tag. */
    get tokenStart(): number {
        return this.start
    }

    /** Valid inside `open` and `close`: the offset after the `>` of the tag. */
    get tokenEnd(): number {
        return this.finish
    }

    stop(): void {
        this.stopped = true
    }

    /** Valid inside `open` of an element that has content: skips to the end tag with the same local name. */
    skipToClose(localName: string): void {
        this.skipName = localName
        this.skipDepth = this.depth - 1
    }

    private fail(message: string): never {
        throw new XlsxReadError('BAD_XML', `${this.partName} is not valid XML: ${message}`)
    }

    private tooDeep(): never {
        throw new XlsxReadError('LIMIT', `${this.partName} has elements nested more than ${MAX_XML_DEPTH} levels deep.`)
    }

    write(block: string): void {
        if (this.isPaused) throw new Error('The XML scanner is paused. Call resume() before write().')
        if (this.stopped) return
        let buffer = this.pending.length > 0 ? this.pending + block : block
        if (!this.started) {
            this.started = true
            if (buffer.charCodeAt(0) === 0xfeff) {
                buffer = buffer.substring(1)
                this.pendingOffset++
            }
        }
        this.process(buffer)
    }

    resume(): void {
        if (!this.isPaused) return
        this.isPaused = false
        const buffer = this.pending
        this.pending = ''
        this.process(buffer)
    }

    end(): void {
        if (this.stopped) return
        if (this.pending.trim().length > 0) this.fail('the file ends inside a token')
        if (this.depth !== 0) this.fail('the file ends before all elements close')
    }

    private process(buffer: string): void {
        const handler = this.handler
        const length = buffer.length
        let position = 0
        while (position < length && !this.stopped) {
            if (this.skipName !== undefined) {
                position = this.skipScan(buffer, position, length)
                if (this.skipName !== undefined) break
            } else if (buffer.charCodeAt(position) !== 60) {
                const next = buffer.indexOf('<', position)
                if (next === -1) break
                if (handler.wantsText) handler.text(this.decode(this.raw(buffer.substring(position, next))))
                position = next
            } else {
                this.start = this.pendingOffset + position
                const next = this.scanMarkup(buffer, position, length)
                if (next === -1) break
                position = next
            }
            if (handler.pauseRequested === true) {
                this.pendingOffset += position
                this.pending = position < length ? buffer.substring(position) : ''
                this.isPaused = true
                return
            }
        }
        if (this.stopped) {
            this.pending = ''
            return
        }
        this.pendingOffset += position
        this.pending = position < length ? buffer.substring(position) : ''
        if (this.pending.length > MAX_XML_TOKEN_CHARS) {
            this.fail(`a token is longer than ${MAX_XML_TOKEN_CHARS} characters`)
        }
    }

    private raw(text: string): string {
        return this.rawDecoder === undefined ? text : this.rawDecoder(text)
    }

    private skipScan(buffer: string, from: number, length: number): number {
        const target = this.skipName as string
        let position = from
        for (;;) {
            const open = buffer.indexOf('<', position)
            if (open === -1) return length
            if (open + 1 >= length) return open
            const kind = buffer.charCodeAt(open + 1)
            if (kind === 33) {
                if (length - open < 9) return open
                const closer = buffer.startsWith('<!--', open) ? '-->' : buffer.startsWith('<![CDATA[', open) ? ']]>' : undefined
                const end = buffer.indexOf(closer ?? '>', open + (closer === '-->' ? 4 : closer === undefined ? 2 : 9))
                if (end === -1) return open
                position = end + (closer === undefined ? 1 : closer.length)
            } else if (kind === 63) {
                const end = buffer.indexOf('?>', open + 2)
                if (end === -1) return open
                position = end + 2
            } else if (kind === 47) {
                const end = buffer.indexOf('>', open + 2)
                if (end === -1) return open
                let nameStart = open + 2
                const limit = Math.min(end, nameStart + MAX_PREFIX_CHARS)
                for (let index = nameStart; index < limit; index++) {
                    if (buffer.charCodeAt(index) === 58) {
                        nameStart = index + 1
                        break
                    }
                }
                let nameEnd = end
                while (nameEnd > nameStart && isSpace(buffer.charCodeAt(nameEnd - 1))) nameEnd--
                position = end + 1
                if (nameEnd - nameStart === target.length && buffer.startsWith(target, nameStart)) {
                    this.skipName = undefined
                    this.depth = this.skipDepth
                    this.start = this.pendingOffset + open
                    this.finish = this.pendingOffset + position
                    this.handler.close(target)
                    return position
                }
            } else {
                position = open + 1
            }
        }
    }

    private scanMarkup(buffer: string, position: number, length: number): number {
        if (position + 1 >= length) return -1
        const kind = buffer.charCodeAt(position + 1)
        if (kind === 47) {
            const end = buffer.indexOf('>', position + 2)
            if (end === -1) return -1
            let nameEnd = end
            while (nameEnd > position + 2 && isSpace(buffer.charCodeAt(nameEnd - 1))) nameEnd--
            this.depth--
            this.finish = this.pendingOffset + end + 1
            this.handler.close(localName(buffer.substring(position + 2, nameEnd)))
            return end + 1
        }
        if (kind === 63) {
            const end = buffer.indexOf('?>', position + 2)
            return end === -1 ? -1 : end + 2
        }
        if (kind === 33) return this.scanDeclaration(buffer, position, length)
        return this.scanStartTag(buffer, position, length)
    }

    private scanDeclaration(buffer: string, position: number, length: number): number {
        if (length - position < 9) return -1
        if (buffer.startsWith('<!--', position)) {
            const end = buffer.indexOf('-->', position + 4)
            return end === -1 ? -1 : end + 3
        }
        if (buffer.startsWith('<![CDATA[', position)) {
            const end = buffer.indexOf(']]>', position + 9)
            if (end === -1) return -1
            if (this.handler.wantsText) this.handler.text(this.raw(buffer.substring(position + 9, end)))
            return end + 3
        }
        this.fail('a DOCTYPE or entity declaration is not allowed')
    }

    private scanStartTag(buffer: string, position: number, length: number): number {
        let index = position + 1
        while (index < length) {
            const code = buffer.charCodeAt(index)
            if (code === 62 || code === 47 || isSpace(code)) break
            index++
        }
        if (index >= length) return -1
        if (index === position + 1) this.fail('an element has no name')
        const name = localName(buffer.substring(position + 1, index))
        const attributes = this.attributes
        attributes.count = 0
        for (;;) {
            while (index < length && isSpace(buffer.charCodeAt(index))) index++
            if (index >= length) return -1
            const code = buffer.charCodeAt(index)
            if (code === 62) {
                this.depth++
                if (this.depth > MAX_XML_DEPTH) this.tooDeep()
                this.finish = this.pendingOffset + index + 1
                this.handler.open(name, attributes)
                return index + 1
            }
            if (code === 47) {
                if (index + 1 >= length) return -1
                if (buffer.charCodeAt(index + 1) !== 62) this.fail(`the element ${name} has a bad end`)
                if (this.depth + 1 > MAX_XML_DEPTH) this.tooDeep()
                this.finish = this.pendingOffset + index + 2
                this.handler.open(name, attributes)
                this.skipName = undefined
                this.handler.close(name)
                return index + 2
            }
            const nameStart = index
            while (index < length) {
                const current = buffer.charCodeAt(index)
                if (current === 61 || current === 62 || current === 47 || isSpace(current)) break
                index++
            }
            if (index >= length) return -1
            const attributeName = buffer.substring(nameStart, index)
            while (index < length && isSpace(buffer.charCodeAt(index))) index++
            if (index >= length) return -1
            if (buffer.charCodeAt(index) !== 61) this.fail(`the attribute ${attributeName} has no value`)
            index++
            while (index < length && isSpace(buffer.charCodeAt(index))) index++
            if (index >= length) return -1
            const quote = buffer.charCodeAt(index)
            if (quote !== 34 && quote !== 39) this.fail(`the attribute ${attributeName} has no quotes`)
            const close = buffer.indexOf(quote === 34 ? '"' : "'", index + 1)
            if (close === -1) return -1
            if (!attributeName.startsWith('xmlns')) {
                if (attributes.count >= MAX_ATTRIBUTES) this.fail(`the element ${name} has more than ${MAX_ATTRIBUTES} attributes`)
                attributes.names[attributes.count] = localName(attributeName)
                attributes.values[attributes.count] = this.decode(this.raw(buffer.substring(index + 1, close)))
                attributes.count++
            }
            index = close + 1
        }
    }

    private decode(text: string): string {
        if (text.indexOf('&') === -1) return text
        let result = ''
        let last = 0
        let ampersand = text.indexOf('&')
        while (ampersand !== -1) {
            const semicolon = text.indexOf(';', ampersand)
            if (semicolon === -1 || semicolon - ampersand > 10) this.fail('a character reference is not complete')
            result += text.substring(last, ampersand)
            const reference = text.substring(ampersand + 1, semicolon)
            switch (reference) {
                case 'amp': result += '&'; break
                case 'lt': result += '<'; break
                case 'gt': result += '>'; break
                case 'quot': result += '"'; break
                case 'apos': result += "'"; break
                default: result += this.numericReference(reference)
            }
            last = semicolon + 1
            ampersand = text.indexOf('&', last)
        }
        return result + text.substring(last)
    }

    private numericReference(reference: string): string {
        const hex = /^#x([0-9a-fA-F]{1,6})$/.exec(reference)
        const decimal = hex ? null : /^#([0-9]{1,7})$/.exec(reference)
        const codePoint = hex ? parseInt(hex[1], 16) : decimal ? parseInt(decimal[1], 10) : NaN
        if (Number.isNaN(codePoint) || codePoint === 0 || codePoint > 0x10ffff || (codePoint >= 0xd800 && codePoint <= 0xdfff)) {
            this.fail(`the reference &${reference}; is not allowed. Only 5 named references and numeric references work.`)
        }
        return String.fromCodePoint(codePoint)
    }
}
