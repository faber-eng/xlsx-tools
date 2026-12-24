import { ownText } from './own-text'
import { XlsxReadError } from './xlsx-read-error'
import { MAX_ATTRIBUTES, REUSED_ATTRIBUTE_SLOTS, MAX_ELEMENT_NAME_CHARS, MAX_NAMESPACE_BINDINGS, MAX_NAMESPACE_CHARS, MAX_XML_DEPTH, MAX_XML_TOKEN_CHARS, XmlAttributes, XmlHandler, XmlScanner, isSpace } from './xml-scanner'

/** The number of an address that is not in the list, and of a name without a namespace. */
export const NO_NAMESPACE = 0

export class NamespaceAttributes extends XmlAttributes {
    readonly spaces: number[] = []

    /** The first attribute with this expanded name. `space` is a number of the namespace list. */
    getIn(space: number, name: string): string | undefined {
        for (let index = 0; index < this.count; index++) {
            if (this.spaces[index] === space && this.names[index] === name) return this.values[index]
        }
        return undefined
    }
}

/** What a scanner needs to start at an element in the middle of a part. */
export interface NamespaceScope {
    readonly depth: number
    readonly prefixes: readonly string[]
    readonly spaces: readonly number[]
}

export interface NamespaceHandler extends XmlHandler {
    open(name: string, attributes: NamespaceAttributes): void
}

export interface NamespaceScannerOptions {
    /** The addresses that the handler compares. The number of an address is its position in the list plus 1. */
    namespaces: readonly string[]
    /** Decodes raw text before the references are resolved. Used with a latin1 view of the bytes. */
    rawDecoder?: (view: string) => string
    /** The offset of the first character that `write` gets. */
    baseOffset?: number
    scope?: NamespaceScope
}

/**
 * An `XmlScanner` that gives a number for the namespace of each element and attribute, so a handler never compares prefixes.
 * An end tag must name the open element. It is a subclass, so the scanner of the `.xlsx` reader has no extra work.
 */
export class NamespaceScanner extends XmlScanner {
    /** Valid inside `open` and `close`: the number of the namespace of the element. */
    elementSpace = NO_NAMESPACE
    private readonly spaceOfAddress = new Map<string, number>()
    private readonly baseDepth: number
    private readonly namespaceAttributes = new NamespaceAttributes()
    private readonly attributePrefix: string[] = []
    /** One name for each level. It stays after the end tag, because the next element on the same level often has the same name. */
    private readonly levelNames: string[] = []
    private readonly openSpaces: number[] = []
    private readonly scopePrefixes: string[] = []
    private readonly scopeSpaces: number[] = []
    private readonly scopeDepths: number[] = []
    private readonly spacesOfPrefix = new Map<string, number[]>()
    private readonly newPrefixes: string[] = []
    private readonly newSpaces: number[] = []
    private prefixChars = 0
    private skipLevel = 0

    constructor(handler: NamespaceHandler, partName: string, options: NamespaceScannerOptions) {
        super(handler as XmlHandler, partName, { rawDecoder: options.rawDecoder, baseOffset: options.baseOffset })
        for (let index = 0; index < options.namespaces.length; index++) this.spaceOfAddress.set(options.namespaces[index], index + 1)
        const scope = options.scope
        this.baseDepth = scope === undefined ? 0 : scope.depth
        this.depth = this.baseDepth
        if (scope === undefined) return
        for (let index = 0; index < scope.prefixes.length; index++) this.bind(scope.prefixes[index], scope.spaces[index], this.baseDepth)
    }

    /** Valid inside `open`: the scope around the element. A scanner with this scope can start at `tokenStart`. */
    outerScope(): NamespaceScope {
        const depth = this.depth - 1
        let count = this.scopePrefixes.length
        while (count > 0 && this.scopeDepths[count - 1] > depth) count--
        return { depth, prefixes: this.scopePrefixes.slice(0, count), spaces: this.scopeSpaces.slice(0, count) }
    }

    /**
     * Valid inside `open`: skips the content of the element. Elements with the same name inside it do not end the skip. The next event is
     * the `close` of the element. It has no effect on a self-closing element. The skip drops text at once, so a text of any length is not an error.
     */
    skipElement(): void {
        this.skipName = ''
        this.skipLevel = 1
    }

    end(): void {
        if (this.stopped) return
        if (this.pending.trim().length > 0) this.fail('the file ends inside a token')
        if (this.depth !== this.baseDepth) this.fail('the file ends before all elements close')
    }

    protected tokenTooLong(): never {
        throw new XlsxReadError('LIMIT', `${this.partName} has a tag, a text or a comment longer than ${MAX_XML_TOKEN_CHARS} characters`)
    }

    /** The result must not depend on the place where a block ends. */
    protected checkToken(chars: number): void {
        if (chars > MAX_XML_TOKEN_CHARS) this.tokenTooLong()
    }

    protected skipScan(buffer: string, from: number, length: number): number {
        let position = from
        for (;;) {
            const open = buffer.indexOf('<', position)
            if (open === -1) return length
            if (open + 1 >= length) return open
            const kind = buffer.charCodeAt(open + 1)
            let end: number
            if (kind === 33) {
                if (length - open < 9) return open
                const isComment = buffer.startsWith('<!--', open)
                if (!isComment && !buffer.startsWith('<![CDATA[', open)) this.fail('a DOCTYPE or entity declaration is not allowed')
                end = buffer.indexOf(isComment ? '-->' : ']]>', open + (isComment ? 4 : 9))
                if (end === -1) return open
                position = end + 3
                this.checkToken(position - open)
            } else if (kind === 63) {
                end = buffer.indexOf('?>', open + 2)
                if (end === -1) return open
                position = end + 2
                this.checkToken(position - open)
            } else if (kind === 47) {
                end = buffer.indexOf('>', open + 2)
                if (end === -1) return open
                position = end + 1
                this.checkToken(position - open)
                if (--this.skipLevel > 0) continue
                this.skipName = undefined
                this.start = this.pendingOffset + open
                this.closeElement(buffer, open + 2, end)
                return position
            } else {
                const nameEnd = this.elementNameEnd(buffer, open + 1, length)
                if (nameEnd === -1) return open
                end = this.endOfStartTag(buffer, nameEnd, length)
                if (end === -1) return open
                this.checkToken(end - open)
                if (this.depth + this.skipLevel > MAX_XML_DEPTH) this.tooDeep()
                if (buffer.charCodeAt(end - 2) !== 47) this.skipLevel++
                position = end
            }
        }
    }

    protected scanMarkup(buffer: string, position: number, length: number): number {
        if (position + 1 >= length) return -1
        const kind = buffer.charCodeAt(position + 1)
        if (kind === 47) {
            const end = buffer.indexOf('>', position + 2)
            if (end === -1) return -1
            this.checkToken(end + 1 - position)
            if (this.depth === this.baseDepth) this.fail('an end tag has no start tag')
            this.closeElement(buffer, position + 2, end)
            return end + 1
        }
        if (kind === 33 || kind === 63) {
            const next = super.scanMarkup(buffer, position, length)
            if (next !== -1) this.checkToken(next - position)
            return next
        }
        return this.scanNamespaceTag(buffer, position, length)
    }

    private closeElement(buffer: string, nameStart: number, end: number): void {
        let nameEnd = end
        while (nameEnd > nameStart && isSpace(buffer.charCodeAt(nameEnd - 1))) nameEnd--
        const qualified = this.levelNames[this.openSpaces.length - 1]
        if (nameEnd - nameStart !== qualified.length || !buffer.startsWith(qualified, nameStart)) this.fail('an end tag does not name the open element')
        this.elementSpace = this.openSpaces.pop() as number
        this.finish = this.pendingOffset + end + 1
        const closing = this.depth
        this.depth--
        this.handler.close(qualified.substring(qualified.indexOf(':') + 1))
        this.dropScope(closing)
    }

    /** The parser and the skip must find the same end of a tag, so both refuse a name with a character that can start or hold a quoted value. */
    private elementNameEnd(buffer: string, from: number, length: number): number {
        let index = from
        for (; index < length; index++) {
            const code = buffer.charCodeAt(index)
            if (code === 62 || code === 47 || isSpace(code)) break
            if (code === 61 || code === 34 || code === 39 || code === 60) this.fail('an element or attribute name is not valid')
        }
        if (index >= length) return -1
        if (index === from) this.fail('an element has no name')
        return index
    }

    private scanNamespaceTag(buffer: string, position: number, length: number): number {
        let index = this.elementNameEnd(buffer, position + 1, length)
        if (index === -1) return -1
        if (index - position - 1 > MAX_ELEMENT_NAME_CHARS) {
            throw new XlsxReadError('LIMIT', `${this.partName} has an element name longer than ${MAX_ELEMENT_NAME_CHARS} characters`)
        }
        const qualified = buffer.substring(position + 1, index)
        const attributes = this.namespaceAttributes
        attributes.reset()
        if (this.attributePrefix.length > REUSED_ATTRIBUTE_SLOTS) this.attributePrefix.length = REUSED_ATTRIBUTE_SLOTS
        if (this.newPrefixes.length > 0) {
            this.newPrefixes.length = 0
            this.newSpaces.length = 0
            this.clearSeenNames()
        }
        for (;;) {
            while (index < length && isSpace(buffer.charCodeAt(index))) index++
            if (index >= length) return -1
            const code = buffer.charCodeAt(index)
            if (code === 62) {
                this.checkToken(index + 1 - position)
                this.finish = this.pendingOffset + index + 1
                this.openElement(qualified, false)
                return index + 1
            }
            if (code === 47) {
                if (index + 1 >= length) return -1
                if (buffer.charCodeAt(index + 1) !== 62) this.fail(`the element ${qualified} has a bad end`)
                this.checkToken(index + 2 - position)
                this.finish = this.pendingOffset + index + 2
                this.openElement(qualified, true)
                return index + 2
            }
            const nameStart = index
            while (index < length) {
                const current = buffer.charCodeAt(index)
                if (current === 61 || current === 62 || current === 47 || isSpace(current)) break
                index++
            }
            if (index >= length) return -1
            const name = buffer.substring(nameStart, index)
            while (index < length && isSpace(buffer.charCodeAt(index))) index++
            if (index >= length) return -1
            if (buffer.charCodeAt(index) !== 61) this.fail(`the attribute ${name} has no value`)
            index++
            while (index < length && isSpace(buffer.charCodeAt(index))) index++
            if (index >= length) return -1
            const quote = buffer.charCodeAt(index)
            if (quote !== 34 && quote !== 39) this.fail(`the attribute ${name} has no quotes`)
            const close = buffer.indexOf(quote === 34 ? '"' : "'", index + 1)
            if (close === -1) return -1
            const value = this.attributeText(buffer.substring(index + 1, close))
            if (name.startsWith('xmlns') && (name.length === 5 || name.charCodeAt(5) === 58)) this.declare(name, value)
            else this.addAttribute(qualified, name, value)
            index = close + 1
        }
    }

    /** XML changes a raw line end or tab of an attribute value to one space. A reference such as `&#10;` stays, so this runs before `decode`. */
    private attributeText(raw: string): string {
        const isPlain = raw.indexOf('\n') === -1 && raw.indexOf('\r') === -1 && raw.indexOf('\t') === -1
        return this.decode(this.raw(isPlain ? raw : raw.replace(/\r\n|[\t\n\r]/g, ' ')))
    }

    private addAttribute(qualified: string, name: string, value: string): void {
        const attributes = this.namespaceAttributes
        const count = attributes.count
        if (count >= MAX_ATTRIBUTES) this.fail(`the element ${qualified} has more than ${MAX_ATTRIBUTES} attributes`)
        const colon = name.indexOf(':')
        if (colon === 0) this.unbound()
        this.attributePrefix[count] = colon === -1 ? '' : name.substring(0, colon)
        attributes.names[count] = colon === -1 ? name : name.substring(colon + 1)
        attributes.prefixed[count] = colon !== -1
        attributes.values[count] = value
        attributes.count = count + 1
    }

    private declare(name: string, address: string): void {
        this.checkAttributeTwice(name)
        if (this.newPrefixes.length >= MAX_ATTRIBUTES) {
            throw new XlsxReadError('LIMIT', `${this.partName} has an element with more than ${MAX_ATTRIBUTES} namespace declarations`)
        }
        const prefix = name.length === 5 ? '' : name.substring(6)
        if (name.length === 6) this.fail('a namespace declaration is not valid')
        this.checkDeclaration(prefix, address)
        this.newPrefixes.push(prefix)
        this.newSpaces.push(this.spaceOfAddress.get(address) ?? NO_NAMESPACE)
    }

    private openElement(qualified: string, isEmpty: boolean): void {
        this.depth++
        if (this.depth > MAX_XML_DEPTH) this.tooDeep()
        const attributes = this.namespaceAttributes
        if (this.scopePrefixes.length + this.newPrefixes.length > MAX_NAMESPACE_BINDINGS) {
            throw new XlsxReadError('LIMIT', `${this.partName} has more than ${MAX_NAMESPACE_BINDINGS} namespace declarations in scope`)
        }
        for (let index = 0; index < this.newPrefixes.length; index++) this.bind(ownText(this.newPrefixes[index]), this.newSpaces[index], this.depth)
        const colon = qualified.indexOf(':')
        if (colon === 0) this.unbound()
        const space = colon === -1 ? this.defaultSpace() : this.spaceOf(qualified.substring(0, colon))
        for (let index = 0; index < attributes.count; index++) {
            attributes.spaces[index] = attributes.prefixed[index] ? this.spaceOf(this.attributePrefix[index]) : NO_NAMESPACE
        }
        const name = colon === -1 ? qualified : qualified.substring(colon + 1)
        this.elementSpace = space
        if (!isEmpty) {
            const level = this.openSpaces.length
            if (this.levelNames[level] !== qualified) this.levelNames[level] = ownText(qualified)
            this.openSpaces.push(space)
            this.handler.open(name, attributes)
            return
        }
        this.handler.open(name, attributes)
        this.skipName = undefined
        const closing = this.depth
        this.depth--
        this.handler.close(name)
        this.dropScope(closing)
    }

    private defaultSpace(): number {
        const stack = this.spacesOfPrefix.get('')
        return stack === undefined ? NO_NAMESPACE : stack[stack.length - 1]
    }

    private spaceOf(prefix: string): number {
        const stack = this.spacesOfPrefix.get(prefix)
        if (stack !== undefined) return stack[stack.length - 1]
        if (prefix !== 'xml') this.unbound()
        return NO_NAMESPACE
    }

    private bind(prefix: string, space: number, depth: number): void {
        this.prefixChars += prefix.length
        if (this.prefixChars > MAX_NAMESPACE_CHARS) {
            throw new XlsxReadError('LIMIT', `${this.partName} has more than ${MAX_NAMESPACE_CHARS} characters of namespace declarations in scope`)
        }
        this.scopePrefixes.push(prefix)
        this.scopeSpaces.push(space)
        this.scopeDepths.push(depth)
        const stack = this.spacesOfPrefix.get(prefix)
        if (stack === undefined) this.spacesOfPrefix.set(prefix, [space])
        else stack.push(space)
    }

    private dropScope(depth: number): void {
        const depths = this.scopeDepths
        while (depths.length > 0 && depths[depths.length - 1] >= depth) {
            depths.pop()
            this.scopeSpaces.pop()
            const prefix = this.scopePrefixes.pop() as string
            this.prefixChars -= prefix.length
            const stack = this.spacesOfPrefix.get(prefix) as number[]
            if (stack.length === 1) this.spacesOfPrefix.delete(prefix)
            else stack.pop()
        }
    }
}
