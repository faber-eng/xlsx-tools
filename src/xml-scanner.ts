import { ownText } from './own-text'
import { XlsxReadError } from './xlsx-read-error'

export const MAX_XML_TOKEN_CHARS = 1048576
export const MAX_XML_DEPTH = 256
export const MAX_ATTRIBUTES = 1024
export const REUSED_ATTRIBUTE_SLOTS = 16
/** The most namespace declarations that all open elements together can have. Excel files have fewer than 50. */
export const MAX_NAMESPACE_BINDINGS = 1024
/** The most characters of the prefixes and addresses of these declarations together. */
export const MAX_NAMESPACE_CHARS = 1048576
/** The longest name of an element in `strict` mode, with its prefix. */
export const MAX_ELEMENT_NAME_CHARS = 1024
const LINEAR_ATTRIBUTE_NAMES = 8
const MAX_PREFIX_CHARS = 64
const XML_NAMESPACE = 'http://www.w3.org/XML/1998/namespace'
const XMLNS_NAMESPACE = 'http://www.w3.org/2000/xmlns/'
const XML_DECLARATION = /^[ \t\r\n]+version[ \t\r\n]*=[ \t\r\n]*(?:"1\.[0-9]+"|'1\.[0-9]+')(?:[ \t\r\n]+encoding[ \t\r\n]*=[ \t\r\n]*(?:"([A-Za-z][A-Za-z0-9._-]*)"|'([A-Za-z][A-Za-z0-9._-]*)'))?(?:[ \t\r\n]+standalone[ \t\r\n]*=[ \t\r\n]*(?:"(?:yes|no)"|'(?:yes|no)'))?[ \t\r\n]*$/

export class XmlAttributes {
    readonly names: string[] = []
    readonly values: string[] = []
    readonly prefixed: boolean[] = []
    count = 0

    /** The slots of an element with many attributes would keep the text of that element while later elements have fewer attributes. */
    reset(): void {
        if (this.count > REUSED_ATTRIBUTE_SLOTS) {
            this.names.length = REUSED_ATTRIBUTE_SLOTS
            this.values.length = REUSED_ATTRIBUTE_SLOTS
            this.prefixed.length = REUSED_ATTRIBUTE_SLOTS
        }
        this.count = 0
    }

    /** Names are local names. An attribute without a prefix wins over a prefixed one with the same local name, as in `r:id` and `id`. */
    get(name: string): string | undefined {
        let fallback: string | undefined
        for (let index = 0; index < this.count; index++) {
            if (this.names[index] !== name) continue
            if (!this.prefixed[index]) return this.values[index]
            if (fallback === undefined) fallback = this.values[index]
        }
        return fallback
    }

    /** For relationship attributes such as `r:id`: a prefixed attribute wins over an unprefixed one with the same local name. */
    getPrefixed(name: string): string | undefined {
        let fallback: string | undefined
        for (let index = 0; index < this.count; index++) {
            if (this.names[index] !== name) continue
            if (this.prefixed[index]) return this.values[index]
            if (fallback === undefined) fallback = this.values[index]
        }
        return fallback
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
    /** The scanner calls this before each block of `chars` characters. */
    startBlock?(chars: number): void
    /** The scanner calls this one time when it is made, so the handler can ask it for the namespace of the current element. */
    attach?(scanner: XmlScanner): void
}

export const SPREADSHEET_MAIN_NAMESPACE = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

interface NamespaceBinding {
    depth: number
    prefix: string
    uri: string
    isMain: boolean
}

export interface XmlScannerOptions {
    /** Decodes raw text before the references are resolved. Used with a latin1 view of the bytes. */
    rawDecoder?: (view: string) => string
    /** The offset of the first character that `write` gets. */
    baseOffset?: number
    /** Refuses a part that is not well formed: an end tag that does not name the open element, a bad name, no root or more than one root, text outside the root. */
    strict?: boolean
}

function isNameStart(code: number): boolean {
    if (code < 128) return (code >= 97 && code <= 122) || (code >= 65 && code <= 90) || code === 95 || code === 58
    return (code >= 0xc0 && code <= 0xd6) || (code >= 0xd8 && code <= 0xf6) || (code >= 0xf8 && code <= 0x2ff) ||
        (code >= 0x370 && code <= 0x37d) || (code >= 0x37f && code <= 0x1fff) || code === 0x200c || code === 0x200d ||
        (code >= 0x2070 && code <= 0x218f) || (code >= 0x2c00 && code <= 0x2fef) || (code >= 0x3001 && code <= 0xdb7f) ||
        (code >= 0xf900 && code <= 0xfdcf) || (code >= 0xfdf0 && code <= 0xfffd)
}

function isNameChar(code: number): boolean {
    if (code < 128) return isNameStart(code) || (code >= 48 && code <= 57) || code === 45 || code === 46
    return isNameStart(code) || code === 0xb7 || (code >= 0x300 && code <= 0x36f) || code === 0x203f || code === 0x2040 || (code >= 0xdc00 && code <= 0xdfff)
}

function isLocalStart(code: number): boolean {
    return code !== 58 && isNameStart(code)
}

function isXmlName(name: string): boolean {
    if (name.length === 0 || !isNameStart(name.charCodeAt(0)) || name.charCodeAt(0) === 58) return false
    let colons = 0
    for (let index = 1; index < name.length; index++) {
        const code = name.charCodeAt(index)
        if (!isNameChar(code)) return false
        if (code === 58 && (++colons > 1 || !isLocalStart(name.charCodeAt(index + 1)))) return false
    }
    return true
}

function isXmlChar(code: number): boolean {
    if (code >= 0x20) return code <= 0xd7ff || (code >= 0xe000 && code <= 0xfffd) || (code >= 0x10000 && code <= 0x10ffff)
    return code === 9 || code === 10 || code === 13
}

export function isSpace(code: number): boolean {
    return code === 32 || code === 10 || code === 13 || code === 9
}

function localName(name: string): string {
    const colon = name.indexOf(':')
    return colon === -1 ? name : name.substring(colon + 1)
}

/** The tag is from `from` to `end`, without its `<`. A self-closing tag opens nothing. */
function opensElement(buffer: string, from: number, end: number, localName: string): boolean {
    if (buffer.charCodeAt(end - 2) === 47) return false
    let nameEnd = from
    while (nameEnd < end - 1 && !isSpace(buffer.charCodeAt(nameEnd))) nameEnd++
    const name = buffer.substring(from, nameEnd)
    return name.substring(name.indexOf(':') + 1) === localName
}

/**
 * A pull-fed XML scanner. The caller feeds decoded text blocks with `write`. The scanner keeps only
 * the part of a token that is not complete at the end of a block. A token over 1,048,576 characters
 * is an error. The scanner makes no tree and has no DTD or custom entities. A handler can pause the scanner,
 * so a block that makes many rows does not fill the row queue.
 */
export class XmlScanner {
    protected pending = ''
    protected pendingOffset = 0
    protected depth = 0
    private started = false
    protected stopped = false
    private isPaused = false
    protected skipName: string | undefined
    private skipDepth = 0
    protected start = 0
    protected finish = 0
    private skipNested = false
    private nestedSkips = 0
    private markedDepth = -1
    private markedFinish = -1
    private readonly attributes = new XmlAttributes()
    private readonly rawDecoder: ((view: string) => string) | undefined
    private readonly strict: boolean
    private readonly openNames: string[] = []
    private rootSeen = false
    private readonly bindings: NamespaceBinding[] = []
    private bindingChars = 0
    private readonly declared: NamespaceBinding[] = []
    private readonly bound = new Map<string, NamespaceBinding[]>()
    private readonly mainPrefixes = new Set<string>()
    private readonly seenNames: string[] = []
    private readonly attributePrefixes: string[] = []
    private readonly prefixedAttributes: string[] = []
    private documentStart = 0
    private seenSet: Set<string> | undefined
    private tag = ''

    constructor(protected readonly handler: XmlHandler, protected readonly partName: string, options: XmlScannerOptions = {}) {
        this.rawDecoder = options.rawDecoder
        this.strict = options.strict === true
        this.pendingOffset = options.baseOffset ?? 0
        handler.attach?.(this)
    }

    /** In `strict` mode, valid inside `open` and `close`: the name of the element with its prefix. */
    get tagName(): string {
        return this.tag
    }

    /**
     * In `strict` mode, valid inside `open` and `close`: the prefix that an element written next to the element `qualified` (or inside it) needs,
     * so that it is in the SpreadsheetML main namespace. It is empty when the default namespace is the main namespace, or when the element has no prefix.
     * It fails with `BAD_XML` when no prefix in scope is bound to the main namespace.
     */
    mainPrefix(qualified: string): string {
        if (this.isMainBound('')) return ''
        const colon = qualified.indexOf(':')
        if (colon === -1) return ''
        const prefix = qualified.substring(0, colon)
        if (this.isMainBound(prefix)) return prefix
        for (const other of this.mainPrefixes) return other
        throw new XlsxReadError('BAD_XML', `${this.partName} has an element with a prefix that is not bound to the main namespace`)
    }

    /** In `strict` mode, valid inside `open`: true when the element itself is in the SpreadsheetML main namespace. */
    get inMainNamespace(): boolean {
        const colon = this.tag.indexOf(':')
        return this.isMainBound(colon === -1 ? '' : this.tag.substring(0, colon))
    }

    private isMainBound(prefix: string): boolean {
        const stack = this.bound.get(prefix)
        return stack !== undefined && stack[stack.length - 1].isMain
    }

    private pushBinding(binding: NamespaceBinding): void {
        this.bindings.push(binding)
        this.bindingChars += binding.prefix.length + binding.uri.length
        if (this.bindingChars > MAX_NAMESPACE_CHARS) {
            throw new XlsxReadError('LIMIT', `${this.partName} has more than ${MAX_NAMESPACE_CHARS} characters of namespace declarations in scope`)
        }
        let stack = this.bound.get(binding.prefix)
        if (stack === undefined) {
            stack = []
            this.bound.set(binding.prefix, stack)
        }
        stack.push(binding)
        if (binding.isMain) this.mainPrefixes.add(binding.prefix)
        else this.mainPrefixes.delete(binding.prefix)
    }

    private dropBindings(depth: number): void {
        const bindings = this.bindings
        while (bindings.length > 0 && bindings[bindings.length - 1].depth >= depth) {
            const { prefix, uri } = bindings.pop() as NamespaceBinding
            this.bindingChars -= prefix.length + uri.length
            const stack = this.bound.get(prefix) as NamespaceBinding[]
            stack.pop()
            if (stack.length === 0) {
                this.bound.delete(prefix)
                this.mainPrefixes.delete(prefix)
            } else if (stack[stack.length - 1].isMain) {
                this.mainPrefixes.add(prefix)
            } else {
                this.mainPrefixes.delete(prefix)
            }
        }
    }

    protected clearSeenNames(): void {
        this.seenNames.length = 0
        if (this.seenSet !== undefined && this.seenSet.size > 0) this.seenSet.clear()
    }

    protected checkAttributeTwice(name: string): void {
        const seen = this.seenNames
        if (seen.length < LINEAR_ATTRIBUTE_NAMES) {
            for (let index = 0; index < seen.length; index++) {
                if (seen[index] === name) this.fail('an element has the same attribute twice')
            }
            seen.push(name)
            return
        }
        let set = this.seenSet
        if (set === undefined) {
            set = new Set()
            this.seenSet = set
        }
        if (set.size === 0) {
            for (let index = 0; index < seen.length; index++) set.add(seen[index])
        }
        if (set.has(name)) this.fail('an element has the same attribute twice')
        set.add(name)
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

    /** A handler calls this for the start tag of an element whose end it checks with `endMarkedElement`. */
    markElement(): void {
        this.markedDepth = this.depth
        this.markedFinish = this.finish
    }

    /**
     * Fails when the end tag does not close the marked element. A start tag or an end tag is then missing before it, and a
     * row can be lost. A self-closing element does not change the depth, and its start and its end are the same token.
     */
    endMarkedElement(): void {
        const outside = this.finish === this.markedFinish ? this.markedDepth : this.markedDepth - 1
        if (this.depth !== outside) this.fail('an end tag does not close its element')
    }

    get pendingStart(): number {
        return this.pendingOffset
    }

    stop(): void {
        this.stopped = true
    }

    /** Valid inside `open` of an element that has content: skips to the end tag with the same local name. */
    skipToClose(localName: string): void {
        this.skipName = localName
        this.skipDepth = this.depth - 1
        this.skipNested = false
    }

    /** As `skipToClose`, for an element that can contain elements with the same local name. */
    skipElement(localName: string): void {
        this.skipToClose(localName)
        this.skipNested = true
        this.nestedSkips = 0
    }

    fail(message: string): never {
        throw new XlsxReadError('BAD_XML', `${this.partName} is not valid XML: ${message}`)
    }

    protected tooDeep(): never {
        throw new XlsxReadError('LIMIT', `${this.partName} has elements nested more than ${MAX_XML_DEPTH} levels deep.`)
    }

    write(block: string): void {
        if (this.isPaused) throw new Error('The XML scanner is paused. Call resume() before write().')
        if (this.stopped) return
        let buffer = this.pending.length > 0 ? this.pending + block : block
        if (!this.started && buffer.length > 0) {
            this.started = true
            if (buffer.charCodeAt(0) === 0xfeff) {
                buffer = buffer.substring(1)
                this.pendingOffset++
            }
            this.documentStart = this.pendingOffset
        }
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

    end(): void {
        if (this.stopped) return
        if (this.pending.trim().length > 0) {
            if (this.strict && this.depth === 0 && this.pending.charCodeAt(0) !== 60) this.fail('text is outside the root element')
            this.fail('the file ends inside a token')
        }
        if (this.depth !== 0) this.fail('the file ends before all elements close')
        if (this.strict && !this.rootSeen) this.fail('the part has no root element')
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
                this.checkToken(next - position)
                if (this.strict) {
                    if (this.depth === 0) this.checkOutsideRoot(buffer, position, next)
                    this.checkUntil(buffer.substring(position, next), ']]>', 'text has the characters ]]>')
                }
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
        if (this.pending.length > MAX_XML_TOKEN_CHARS) this.tokenTooLong()
    }

    private tokenTooLong(): never {
        throw new XlsxReadError('LIMIT', `${this.partName} has a tag, a text or a comment longer than ${MAX_XML_TOKEN_CHARS} characters`)
    }

    /** The result must not depend on the place where a block ends, so a complete token has the same limit as an open one. */
    protected checkToken(chars: number): void {
        if (chars > MAX_XML_TOKEN_CHARS) this.tokenTooLong()
    }

    protected raw(text: string): string {
        return this.rawDecoder === undefined ? text : this.rawDecoder(text)
    }

    protected skipScan(buffer: string, from: number, length: number): number {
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
                this.checkToken(position - open)
            } else if (kind === 63) {
                const end = buffer.indexOf('?>', open + 2)
                if (end === -1) return open
                position = end + 2
                this.checkToken(position - open)
            } else if (kind === 47) {
                const end = buffer.indexOf('>', open + 2)
                if (end === -1) return open
                this.checkToken(end + 1 - open)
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
                    if (this.skipNested && this.nestedSkips > 0) {
                        this.nestedSkips--
                        continue
                    }
                    this.skipName = undefined
                    this.depth = this.skipDepth
                    this.start = this.pendingOffset + open
                    this.finish = this.pendingOffset + position
                    this.handler.close(target)
                    return position
                }
            } else {
                const end = this.endOfStartTag(buffer, open + 1, length)
                if (end === -1) return open
                this.checkToken(end - open)
                position = end
                if (this.skipNested && opensElement(buffer, open + 1, end, target)) this.nestedSkips++
            }
        }
    }

    /** Finds the end of a start tag. A `>` inside a quoted attribute value does not end it, as in `scanStartTag`. Returns -1 when the tag is not complete. */
    protected endOfStartTag(buffer: string, from: number, length: number): number {
        let afterEquals = false
        for (let index = from; index < length; index++) {
            const code = buffer.charCodeAt(index)
            if (code === 62) return index + 1
            if (code === 61) {
                afterEquals = true
            } else if ((code === 34 || code === 39) && afterEquals) {
                const close = buffer.indexOf(code === 34 ? '"' : "'", index + 1)
                if (close === -1) return -1
                index = close
                afterEquals = false
            } else if (!isSpace(code)) {
                afterEquals = false
            }
        }
        return -1
    }

    protected scanMarkup(buffer: string, position: number, length: number): number {
        if (position + 1 >= length) return -1
        const kind = buffer.charCodeAt(position + 1)
        if (kind === 47) {
            const end = buffer.indexOf('>', position + 2)
            if (end === -1) return -1
            this.checkToken(end + 1 - position)
            if (this.depth === 0) this.fail('an end tag has no start tag')
            let nameEnd = end
            while (nameEnd > position + 2 && isSpace(buffer.charCodeAt(nameEnd - 1))) nameEnd--
            if (this.strict) this.checkEndTag(buffer, position + 2, nameEnd)
            const closing = this.depth
            this.depth--
            this.finish = this.pendingOffset + end + 1
            this.handler.close(localName(buffer.substring(position + 2, nameEnd)))
            if (this.strict && this.bindings.length > 0) this.dropBindings(closing)
            return end + 1
        }
        if (kind === 63) {
            const end = buffer.indexOf('?>', position + 2)
            if (end === -1) return -1
            this.checkToken(end + 2 - position)
            if (this.strict) this.checkInstruction(buffer, position, end)
            return end + 2
        }
        if (kind === 33) return this.scanDeclaration(buffer, position, length)
        return this.scanStartTag(buffer, position, length)
    }

    private checkOutsideRoot(buffer: string, from: number, to: number): void {
        for (let index = from; index < to; index++) {
            if (!isSpace(buffer.charCodeAt(index))) this.fail('text is outside the root element')
        }
    }

    private checkEndTag(buffer: string, from: number, to: number): void {
        const expected = this.openNames[this.openNames.length - 1]
        this.tag = expected
        if (to - from !== expected.length || !buffer.startsWith(expected, from)) this.fail('an end tag does not name the open element')
        this.openNames.pop()
    }

    private scanDeclaration(buffer: string, position: number, length: number): number {
        if (length - position < 9) return -1
        if (buffer.startsWith('<!--', position)) {
            const end = buffer.indexOf('-->', position + 4)
            if (end === -1) return -1
            this.checkToken(end + 3 - position)
            if (this.strict && buffer.indexOf('--', position + 4) < end) this.fail('a comment has two hyphens together')
            return end + 3
        }
        if (buffer.startsWith('<![CDATA[', position)) {
            const end = buffer.indexOf(']]>', position + 9)
            if (end === -1) return -1
            this.checkToken(end + 3 - position)
            if (this.strict && this.depth === 0) this.fail('text is outside the root element')
            if (this.handler.wantsText) this.handler.text(this.raw(buffer.substring(position + 9, end)))
            return end + 3
        }
        this.fail('a DOCTYPE or entity declaration is not allowed')
    }

    private scanStartTag(buffer: string, position: number, length: number): number {
        let index = position + 1
        let validName = buffer.charCodeAt(index) !== 58
        let colons = 0
        while (index < length) {
            const code = buffer.charCodeAt(index)
            if (code === 62 || code === 47 || isSpace(code)) break
            if (!isNameChar(code)) validName = false
            else if (code === 58 && (++colons > 1 || !isLocalStart(buffer.charCodeAt(index + 1)))) validName = false
            index++
        }
        if (buffer.charCodeAt(index - 1) === 58 || colons > 1) validName = false
        if (index >= length) return -1
        if (index === position + 1) this.fail('an element has no name')
        const qualified = buffer.substring(position + 1, index)
        const name = localName(qualified)
        if (this.strict) {
            if (!validName || !isNameStart(buffer.charCodeAt(position + 1))) this.fail('an element or attribute name is not valid')
            if (this.depth === 0 && this.rootSeen) this.fail('the part has more than one root element')
            if (this.declared.length > 0) this.declared.length = 0
            this.clearSeenNames()
            this.attributePrefixes.length = 0
            this.prefixedAttributes.length = 0
            if (qualified.length > MAX_ELEMENT_NAME_CHARS) {
                throw new XlsxReadError('LIMIT', `${this.partName} has an element name longer than ${MAX_ELEMENT_NAME_CHARS} characters`)
            }
            this.tag = qualified
        }
        const attributes = this.attributes
        attributes.reset()
        for (;;) {
            while (index < length && isSpace(buffer.charCodeAt(index))) index++
            if (index >= length) return -1
            const code = buffer.charCodeAt(index)
            if (code === 62) {
                this.checkToken(index + 1 - position)
                this.depth++
                if (this.depth > MAX_XML_DEPTH) this.tooDeep()
                if (this.strict) {
                    this.openNames.push(ownText(qualified))
                    this.rootSeen = true
                    this.commitBindings(this.depth)
                    this.checkPrefixes(qualified)
                    this.checkExpandedNames()
                }
                this.finish = this.pendingOffset + index + 1
                this.handler.open(name, attributes)
                return index + 1
            }
            if (code === 47) {
                if (index + 1 >= length) return -1
                if (buffer.charCodeAt(index + 1) !== 62) this.fail(`the element ${name} has a bad end`)
                this.checkToken(index + 2 - position)
                if (this.depth + 1 > MAX_XML_DEPTH) this.tooDeep()
                this.finish = this.pendingOffset + index + 2
                this.rootSeen = true
                if (this.strict) {
                    this.commitBindings(this.depth + 1)
                    this.checkPrefixes(qualified)
                    this.checkExpandedNames()
                }
                this.handler.open(name, attributes)
                this.skipName = undefined
                this.handler.close(name)
                if (this.strict) this.dropBindings(this.depth + 1)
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
            if (this.strict && !isXmlName(attributeName)) this.fail('an element or attribute name is not valid')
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
            if (this.strict) {
                this.checkAttributeTwice(attributeName)
                const rawValue = buffer.substring(index + 1, close)
                this.checkUntil(rawValue, '<', 'an attribute value has the character <')
                if (close + 1 >= length) return -1
                const after = buffer.charCodeAt(close + 1)
                if (after !== 62 && after !== 47 && !isSpace(after)) this.fail('attributes are not separated by white space')
                if (attributeName.startsWith('xmlns') && (attributeName.length === 5 || attributeName.charCodeAt(5) === 58)) {
                    if (this.declared.length >= MAX_ATTRIBUTES) {
                        throw new XlsxReadError('LIMIT', `${this.partName} has an element with more than ${MAX_ATTRIBUTES} namespace declarations`)
                    }
                    const prefix = attributeName.length === 5 ? '' : attributeName.substring(6)
                    const uri = this.decode(this.raw(rawValue))
                    this.checkDeclaration(prefix, uri)
                    this.declared.push({ depth: 0, prefix: ownText(prefix), uri: ownText(uri), isMain: uri === SPREADSHEET_MAIN_NAMESPACE })
                } else {
                    const colon = attributeName.indexOf(':')
                    if (colon !== -1) {
                        this.attributePrefixes.push(attributeName.substring(0, colon))
                        this.prefixedAttributes.push(attributeName)
                    }
                }
            }
            if (!attributeName.startsWith('xmlns')) {
                if (attributes.count >= MAX_ATTRIBUTES) this.fail(`the element ${name} has more than ${MAX_ATTRIBUTES} attributes`)
                const colon = attributeName.indexOf(':')
                attributes.names[attributes.count] = colon === -1 ? attributeName : attributeName.substring(colon + 1)
                attributes.prefixed[attributes.count] = colon !== -1
                attributes.values[attributes.count] = this.decode(this.raw(buffer.substring(index + 1, close)))
                attributes.count++
            }
            index = close + 1
        }
    }

    private checkPrefixes(qualified: string): void {
        const colon = qualified.indexOf(':')
        if (colon !== -1 && !this.isBound(qualified.substring(0, colon))) this.unbound()
        const prefixes = this.attributePrefixes
        for (let index = 0; index < prefixes.length; index++) {
            if (!this.isBound(prefixes[index])) this.unbound()
        }
    }

    private checkExpandedNames(): void {
        const names = this.prefixedAttributes
        if (names.length < 2) return
        for (let index = 0; index < names.length; index++) {
            const colon = names[index].indexOf(':')
            this.checkAttributeTwice(`\u0000${this.uriOf(names[index].substring(0, colon))}\u0000${names[index].substring(colon + 1)}`)
        }
    }

    private uriOf(prefix: string): string {
        if (prefix === 'xml') return XML_NAMESPACE
        const stack = this.bound.get(prefix) as NamespaceBinding[]
        return stack[stack.length - 1].uri
    }

    protected checkDeclaration(prefix: string, uri: string): void {
        const valid = prefix === 'xml'
            ? uri === XML_NAMESPACE
            : prefix !== 'xmlns' && uri !== XML_NAMESPACE && uri !== XMLNS_NAMESPACE && (uri !== '' || prefix === '')
        if (!valid) this.fail('a namespace declaration is not valid')
    }

    /** Checks the references before the first `marker`, then refuses the marker, so the first problem in byte order wins. */
    private checkUntil(text: string, marker: string, problem: string): void {
        const at = text.indexOf(marker)
        const checked = at === -1 ? text : text.substring(0, at)
        if (checked.indexOf('&') !== -1) this.decode(this.raw(checked))
        if (at !== -1) this.fail(problem)
    }

    private checkInstruction(buffer: string, position: number, end: number): void {
        let index = position + 2
        while (index < end && isNameChar(buffer.charCodeAt(index)) && buffer.charCodeAt(index) !== 58) index++
        const target = buffer.substring(position + 2, index)
        if (target.length === 0 || !isNameStart(target.charCodeAt(0)) || (index < end && !isSpace(buffer.charCodeAt(index)))) {
            this.fail('a processing instruction has a name that is not valid')
        }
        if (target.length !== 3 || target.toLowerCase() !== 'xml') return
        if (target !== 'xml') this.fail('a processing instruction has a name that is not valid')
        if (this.pendingOffset + position !== this.documentStart) this.fail('the XML declaration is not at the start of the part')
        const match = XML_DECLARATION.exec(buffer.substring(index, end))
        if (match === null) this.fail('the XML declaration is not valid')
        const encoding = match[1] ?? match[2]
        if (encoding !== undefined && encoding.toLowerCase() !== 'utf-8') this.fail('the XML declaration names an encoding that is not UTF-8')
    }

    private isBound(prefix: string): boolean {
        return prefix === 'xml' || this.bound.has(prefix)
    }

    protected unbound(): never {
        throw new XlsxReadError('BAD_XML', `${this.partName} has an element or attribute with a prefix that is not bound`)
    }

    private commitBindings(depth: number): void {
        const declared = this.declared
        if (declared.length === 0) return
        if (this.bindings.length + declared.length > MAX_NAMESPACE_BINDINGS) {
            throw new XlsxReadError('LIMIT', `${this.partName} has more than ${MAX_NAMESPACE_BINDINGS} namespace declarations in scope`)
        }
        for (let index = 0; index < declared.length; index++) {
            declared[index].depth = depth
            this.pushBinding(declared[index])
        }
        declared.length = 0
    }

    protected decode(text: string): string {
        if (text.indexOf('&') === -1) return text
        let result = ''
        let last = 0
        let ampersand = text.indexOf('&')
        while (ampersand !== -1) {
            let semicolon = text.indexOf(';', ampersand)
            if (semicolon === -1 || semicolon - ampersand > 10) this.fail(this.strict ? 'a reference is not valid' : 'a character reference is not complete')
            result += text.substring(last, ampersand)
            const reference = text.substring(ampersand + 1, semicolon)
            switch (reference) {
                case 'amp': result += '&'; break
                case 'lt': result += '<'; break
                case 'gt': result += '>'; break
                case 'quot': result += '"'; break
                case 'apos': result += "'"; break
                default: {
                    const codePoint = this.codePointOf(reference)
                    if (this.strict && !isXmlChar(codePoint)) this.fail('a reference is not valid')
                    if (codePoint >= 0xd800 && codePoint <= 0xdbff) {
                        const next = this.lowSurrogateAfter(text, semicolon + 1)
                        if (next === -1) this.refuse(reference)
                        result += String.fromCharCode(codePoint, next)
                        semicolon = text.indexOf(';', semicolon + 1)
                    } else if (codePoint >= 0xdc00 && codePoint <= 0xdfff) {
                        this.refuse(reference)
                    } else {
                        result += String.fromCodePoint(codePoint)
                    }
                }
            }
            last = semicolon + 1
            ampersand = text.indexOf('&', last)
        }
        return result + text.substring(last)
    }

    private lowSurrogateAfter(text: string, from: number): number {
        if (text.charCodeAt(from) !== 38 || text.charCodeAt(from + 1) !== 35) return -1
        const semicolon = text.indexOf(';', from)
        if (semicolon === -1 || semicolon - from > 10) return -1
        const codePoint = this.codePointOf(text.substring(from + 1, semicolon))
        return codePoint >= 0xdc00 && codePoint <= 0xdfff ? codePoint : -1
    }

    private refuse(reference: string): never {
        if (this.strict) this.fail('a reference is not valid')
        this.fail(`the reference &${reference}; is not allowed. A surrogate must be a high and a low reference together, and only 5 named references and numeric references work.`)
    }

    private codePointOf(reference: string): number {
        const hex = /^#x([0-9a-fA-F]{1,6})$/.exec(reference)
        const decimal = hex ? null : /^#([0-9]{1,7})$/.exec(reference)
        const codePoint = hex ? parseInt(hex[1], 16) : decimal ? parseInt(decimal[1], 10) : NaN
        if (Number.isNaN(codePoint) || codePoint === 0 || codePoint > 0x10ffff) this.refuse(reference)
        return codePoint
    }
}
