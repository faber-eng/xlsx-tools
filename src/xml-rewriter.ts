import { StringDecoder } from 'string_decoder'
import { StrictUtf8Decoder } from './strict-utf8'
import { escapeXml } from './xml'
import { MAX_XML_TOKEN_CHARS, XmlAttributes, XmlScanner } from './xml-scanner'
import { appendText, ownText } from './own-text'
import { XlsxReadError } from './xlsx-read-error'

export const XML_OUTPUT_BUFFER_CHARS = 65536
export const MAX_HELD_CHARS = 4 * MAX_XML_TOKEN_CHARS

const SLASH = 47
const SPACE = 32
const TAB = 9
const LINE_FEED = 10
const CARRIAGE_RETURN = 13
const GREATER = 62
const EQUALS = 61
const QUOTE = 34
const APOSTROPHE = 39

const MODE_NONE = 0
const MODE_DROP = 1
const MODE_REPLACE = 2
const MODE_TRANSFORM = 3

/** Puts a prefix before the name of every element of XML that the library made. Text and attribute values are escaped there, so every `<` starts a tag. */
export function prefixElements(xml: string, prefix: string): string {
    if (prefix === '') return xml
    return xml.replace(/<(\/?)([A-Za-z_])/g, `<$1${prefix}:$2`)
}

function isSpace(code: number): boolean {
    return code === SPACE || code === LINE_FEED || code === CARRIAGE_RETURN || code === TAB
}

function localOf(name: string): string {
    const colon = name.indexOf(':')
    return colon === -1 ? name : name.substring(colon + 1)
}

export class XmlTagEdit {
    names: string[] = []
    values: (string | undefined)[] = []
    prefixedFirst: boolean[] = []
    before = ''
    after = ''
    mode = MODE_NONE
    content = ''
    transform: ((text: string) => string) | undefined
    maxChars = MAX_XML_TOKEN_CHARS
    isOpen = true
    holdTag = false
    holdChild = false
    keepHolding = false
    dropHeldContent = false
    heldRemovals: string[] = []
    tagSource: (() => string) | undefined
    /** Set by a strict rewriter: the prefix of the main namespace at this tag. Inserted XML gets it. */
    prefixSource: (() => string) | undefined

    reset(isOpen: boolean): void {
        this.names.length = 0
        this.values.length = 0
        this.prefixedFirst.length = 0
        this.before = ''
        this.after = ''
        this.mode = MODE_NONE
        this.content = ''
        this.transform = undefined
        this.isOpen = isOpen
        this.holdTag = false
        this.holdChild = false
        this.keepHolding = false
        this.dropHeldContent = false
        this.heldRemovals.length = 0
    }

    /** The text of the tag that the scanner just read, as it is in the input. */
    rawTag(): string {
        return this.tagSource!()
    }

    /**
     * Splits the tag that the scanner just read around the value of one attribute, so that `prefix + value + suffix` is the tag with another value.
     * A tag without the attribute gets it at the end of the attribute list.
     */
    tagAround(name: string): { prefix: string, suffix: string } {
        const tag = this.rawTag()
        const { spans, closeAt } = attributeSpans(tag)
        const span = findSpan(spans, name, false)
        if (span === undefined) return { prefix: ownText(`${tag.substring(0, closeAt)} ${name}="`), suffix: ownText('"' + tag.substring(closeAt)) }
        return { prefix: ownText(tag.substring(0, span.valueStart)), suffix: ownText(tag.substring(span.valueEnd)) }
    }

    /**
     * Pauses the scanner before this tag. The output holds everything before the tag and not the tag, so the owner can write
     * output at this place and then call `resume`. Only `drop`, `setAttribute` and `removeAttribute` can go with it: after the resume, the element is dropped, or written
     * with the new attributes. Every other edit of the same tag (`insertBefore`, `insertAfter`, `replaceContent`, `transformContent`, `holdForChild`, `keepHeld`, `dropHeld`)
     * throws an `Error`. In an end tag, `insertBefore` and `insertAfter` throw too. After a self-closing tag with attribute edits, `insertBefore` in its end event throws.
     */
    pauseBefore(): void {
        this.holdTag = true
    }

    /**
     * Keeps this start tag back until the next start or end tag. In that event, `removeHeldAttribute` can still change the held tag. It has no effect
     * on a self-closing tag. Do not combine it with another edit of the same tag.
     */
    holdForChild(): void {
        this.requireOpen()
        this.holdChild = true
    }

    /**
     * In an event of a child, keeps the tag of `holdForChild` back for one more event. The text that the rewriter keeps is at most `MAX_HELD_CHARS`
     * characters, else it throws `LIMIT`. Use it on the start and the end tag of a child that comes before the child that decides.
     */
    keepHeld(): void {
        this.keepHolding = true
    }

    /** In a start tag, removes the text between the held tag and this tag (the children that `keepHeld` kept). It has no effect when no tag is held. */
    dropHeld(): void {
        this.dropHeldContent = true
    }

    /** Removes an attribute from the tag that `holdForChild` kept back. */
    removeHeldAttribute(name: string): void {
        this.heldRemovals.push(name)
    }

    /** Sets an attribute value. The value is plain text. The rewriter escapes it. The name is the local name of an old attribute, or the full name of a new one. */
    setAttribute(name: string, value: string, prefixed = false): void {
        this.requireOpen()
        this.names.push(name)
        this.values.push(value)
        this.prefixedFirst.push(prefixed)
    }

    /** With `prefixed` true, the edit goes to a prefixed attribute such as `r:id` before an unprefixed one with the same local name. */
    removeAttribute(name: string, prefixed = false): void {
        this.requireOpen()
        this.names.push(name)
        this.values.push(undefined)
        this.prefixedFirst.push(prefixed)
    }

    /** The text is plain. The rewriter escapes it. */
    replaceContent(text: string): void {
        this.requireContentEdit()
        this.mode = MODE_REPLACE
        this.content = text
    }

    /** `change` gets the decoded text of the element. More than `maxChars` characters is a `LIMIT` error. */
    transformContent(change: (text: string) => string, maxChars = MAX_XML_TOKEN_CHARS): void {
        this.requireContentEdit()
        this.mode = MODE_TRANSFORM
        this.transform = change
        this.maxChars = maxChars
    }

    /** Drops the element with all its content. The handler gets no `close` call for a dropped element. */
    drop(): void {
        this.requireContentEdit()
        this.mode = MODE_DROP
    }

    insertBefore(xml: string): void {
        this.before += this.prefixSource === undefined ? xml : prefixElements(xml, this.prefixSource())
    }

    insertAfter(xml: string): void {
        this.after += this.prefixSource === undefined ? xml : prefixElements(xml, this.prefixSource())
    }

    private requireOpen(): void {
        if (!this.isOpen) throw new Error('Only insertBefore and insertAfter work on an end tag')
    }

    private requireContentEdit(): void {
        this.requireOpen()
        if (this.mode !== MODE_NONE) throw new Error('An element can have only one of replaceContent, transformContent and drop')
    }
}

export interface XmlRewriteHandler {
    wantsText?: boolean
    open?(name: string, attributes: XmlAttributes, edit: XmlTagEdit): void
    text?(text: string): void
    close?(name: string, edit: XmlTagEdit): void
}

interface AttributeSpan {
    name: string
    start: number
    valueStart: number
    valueEnd: number
    end: number
}

function attributeSpans(tag: string): { spans: AttributeSpan[], closeAt: number } {
    const spans: AttributeSpan[] = []
    const length = tag.length
    let index = 1
    while (index < length && !isSpace(tag.charCodeAt(index)) && tag.charCodeAt(index) !== SLASH && tag.charCodeAt(index) !== GREATER) index++
    for (;;) {
        const start = index
        while (index < length && isSpace(tag.charCodeAt(index))) index++
        const code = tag.charCodeAt(index)
        if (index >= length || code === GREATER || code === SLASH) return { spans, closeAt: index }
        const nameStart = index
        while (index < length && tag.charCodeAt(index) !== EQUALS && !isSpace(tag.charCodeAt(index))) index++
        const name = tag.substring(nameStart, index)
        while (index < length && isSpace(tag.charCodeAt(index))) index++
        index++
        while (index < length && isSpace(tag.charCodeAt(index))) index++
        const quote = tag.charCodeAt(index)
        if (quote !== QUOTE && quote !== APOSTROPHE) return { spans, closeAt: length }
        const close = tag.indexOf(quote === QUOTE ? '"' : "'", index + 1)
        spans.push({ name, start, valueStart: index + 1, valueEnd: close, end: close + 1 })
        index = close + 1
    }
}

function findSpan(spans: AttributeSpan[], name: string, prefixedFirst: boolean): AttributeSpan | undefined {
    if (!prefixedFirst) {
        for (let index = 0; index < spans.length; index++) {
            if (spans[index].name === name) return spans[index]
        }
    }
    for (let index = 0; index < spans.length; index++) {
        const span = spans[index]
        if (span.name !== name && localOf(span.name) === name && !span.name.startsWith('xmlns')) return span
    }
    if (prefixedFirst) {
        for (let index = 0; index < spans.length; index++) {
            if (spans[index].name === name) return spans[index]
        }
    }
    return undefined
}

function qualifiedNameOf(tag: string): string {
    let end = 1
    while (end < tag.length && !isSpace(tag.charCodeAt(end)) && tag.charCodeAt(end) !== SLASH && tag.charCodeAt(end) !== GREATER) end++
    return tag.substring(1, end)
}

function escapeAttributeValue(value: string): string {
    const escaped = escapeXml(value)
    return escaped.replace(/[\t\n\r']/g, character => character === '\t' ? '&#9;' : character === '\n' ? '&#10;' : character === '\r' ? '&#13;' : '&apos;')
}

function refuseWithPause(edit: XmlTagEdit, place: string): void {
    const isOpen = place === 'a start tag'
    let other = ''
    if (edit.before !== '') other = 'insertBefore'
    else if (edit.after !== '') other = 'insertAfter'
    else if (isOpen && edit.mode === MODE_REPLACE) other = 'replaceContent'
    else if (isOpen && edit.mode === MODE_TRANSFORM) other = 'transformContent'
    else if (isOpen && edit.holdChild) other = 'holdForChild'
    else if (isOpen && edit.keepHolding) other = 'keepHeld'
    else if (isOpen && edit.dropHeldContent) other = 'dropHeld'
    if (other !== '') throw new Error(`pauseBefore does not work with ${other} on ${place}`)
}

function lastEditOf(names: string[], prefixedFirst: boolean[], spans: AttributeSpan[], index: number): boolean {
    const span = findSpan(spans, names[index], prefixedFirst[index])
    for (let later = index + 1; later < names.length; later++) {
        if (span === undefined ? names[later] === names[index] : findSpan(spans, names[later], prefixedFirst[later]) === span) return false
    }
    return true
}

function rewriteTag(tag: string, names: string[], values: (string | undefined)[], prefixedFirst: boolean[]): string {
    const { spans, closeAt } = attributeSpans(tag)
    const replaced: { span: AttributeSpan, text: string | undefined }[] = []
    let added = ''
    for (let index = 0; index < names.length; index++) {
        if (!lastEditOf(names, prefixedFirst, spans, index)) continue
        const span = findSpan(spans, names[index], prefixedFirst[index])
        const value = values[index]
        if (span === undefined) {
            if (value !== undefined) added += ` ${names[index]}="${escapeAttributeValue(value)}"`
            continue
        }
        replaced.push({ span, text: value })
    }
    replaced.sort((left, right) => left.span.start - right.span.start)
    let output = ''
    let last = 0
    for (let index = 0; index < replaced.length; index++) {
        const { span, text } = replaced[index]
        if (span.start < last) continue
        if (text === undefined) {
            output += tag.substring(last, span.start)
        } else {
            output += tag.substring(last, span.valueStart) + escapeAttributeValue(text) + tag.substring(span.valueEnd, span.end)
        }
        last = span.end
    }
    output += tag.substring(last, closeAt) + added + tag.substring(closeAt)
    return output
}

/**
 * Copies an XML text and changes only the places that a handler names: an attribute value, the content of an element, a whole
 * element, or raw text before or after a tag. The text between the tokens goes out as it is. It keeps one input block, one incomplete
 * token and an output buffer of 64 KiB. The scanner pauses when the output buffer is full, so the caller can drain it with `takeOutput`.
 */
export class XmlRewriter {
    private readonly scanner: XmlScanner
    private readonly edit = new XmlTagEdit()
    private window = ''
    private windowStart = 0
    private cursor = 0
    private output = ''
    private dropDepth = 0
    private mode = MODE_NONE
    private holdOffset = -1
    private resumeText = ''
    private selfClosing = false
    private resumedSelfClosing = false
    private deferredTag: string | undefined
    private heldTag: string | undefined
    private deferredAfter = ''
    private qualifiedName = ''
    private captured = ''
    private transform: ((text: string) => string) | undefined
    private content = ''
    private maxChars = MAX_XML_TOKEN_CHARS
    readonly events: { wantsText: boolean, pauseRequested: boolean, open(name: string, attributes: XmlAttributes): void, text(text: string): void, close(name: string): void }

    constructor(private readonly handler: XmlRewriteHandler, partName: string, private readonly maxHeldChars = MAX_HELD_CHARS, strict = false) {
        const self = this
        this.events = {
            wantsText: handler.wantsText === true,
            pauseRequested: false,
            open(name, attributes) { self.onOpen(name, attributes) },
            text(text) { self.onText(text) },
            close(name) { self.onClose(name) }
        }
        this.scanner = new XmlScanner(this.events, partName, { strict })
        if (strict) this.edit.prefixSource = () => this.mainPrefix()
        this.edit.tagSource = () => this.window.substring(this.scanner.tokenStart - this.windowStart, this.scanner.tokenEnd - this.windowStart)
    }

    get paused(): boolean {
        return this.scanner.paused
    }

    /** Inside an event: the name of the element with its prefix. */
    get tagName(): string {
        return this.scanner.tagName
    }

    /** In a strict rewriter, inside an event: the prefix that XML next to this element needs to be in the main namespace. Empty for no prefix. */
    mainPrefix(): string {
        return this.scanner.mainPrefix(this.scanner.tagName)
    }

    get windowLength(): number {
        return this.window.length
    }

    get outputLength(): number {
        return this.output.length
    }

    write(block: string): void {
        this.window += block
        this.scanner.write(block)
        this.settle()
        // The output can wait for many blocks when the handler drops most of the text.
        if (this.output.length < XML_OUTPUT_BUFFER_CHARS) this.output = ownText(this.output)
    }

    resume(): void {
        this.output += this.resumeText
        this.resumeText = ''
        this.holdOffset = -1
        this.events.pauseRequested = false
        this.scanner.resume()
        this.settle()
    }

    end(): void {
        this.scanner.end()
        this.output += this.window.substring(this.cursor)
        this.window = ''
        this.cursor = 0
    }

    takeOutput(): string {
        const text = this.output
        this.output = ''
        return text
    }

    private settle(): void {
        const consumed = this.scanner.pendingStart - this.windowStart
        if (this.dropDepth > 0) {
            if (consumed > this.cursor) this.cursor = consumed
        } else if (this.heldTag === undefined) {
            this.copyTo(this.holdOffset >= 0 ? this.holdOffset : this.scanner.pendingStart)
        }
        if (this.heldTag !== undefined) this.checkHeldLength(this.window.length)
        this.window = this.window.substring(this.cursor)
        this.windowStart += this.cursor
        this.cursor = 0
    }

    private checkHeldLength(windowEnd: number): void {
        if (windowEnd - this.cursor > this.maxHeldChars) {
            throw new XlsxReadError('LIMIT', `The XML has more than ${this.maxHeldChars} characters after a held tag`)
        }
    }

    private copyTo(offset: number): void {
        const end = offset - this.windowStart
        if (end > this.cursor) {
            this.output += this.window.substring(this.cursor, end)
            this.cursor = end
        }
    }

    private skipTo(offset: number): void {
        const end = offset - this.windowStart
        if (end > this.cursor) this.cursor = end
    }

    private checkFull(): void {
        if (this.output.length >= XML_OUTPUT_BUFFER_CHARS) this.events.pauseRequested = true
    }

    private onText(text: string): void {
        if (this.dropDepth > 0) {
            if (this.mode === MODE_TRANSFORM) {
                this.captured = appendText(this.captured, text)
                if (this.captured.length > this.maxChars) {
                    throw new XlsxReadError('LIMIT', `An element has more than ${this.maxChars} characters of text`)
                }
            }
            return
        }
        this.handler.text?.(text)
    }

    private onOpen(name: string, attributes: XmlAttributes): void {
        if (this.dropDepth > 0) {
            this.dropDepth++
            return
        }
        if (this.heldTag !== undefined) this.checkHeldLength(this.scanner.tokenStart - this.windowStart)
        const edit = this.edit
        edit.reset(true)
        this.handler.open?.(name, attributes, edit)
        this.events.wantsText = this.handler.wantsText === true
        if (edit.dropHeldContent && this.heldTag !== undefined) this.skipTo(this.scanner.tokenStart)
        this.flushHeld()
        const scanner = this.scanner
        const tokenStart = scanner.tokenStart
        const tokenEnd = scanner.tokenEnd
        const hasAttributeEdit = edit.names.length > 0
        if (edit.holdTag) {
            refuseWithPause(edit, 'a start tag')
            this.copyTo(tokenStart)
            this.events.pauseRequested = true
            if (edit.mode === MODE_DROP) {
                this.skipTo(tokenEnd)
                this.dropDepth = 1
                this.mode = MODE_DROP
                return
            }
            if (hasAttributeEdit && edit.mode === MODE_NONE && edit.before === '' && edit.after === '') {
                this.resumeText = rewriteTag(this.window.substring(tokenStart - this.windowStart, tokenEnd - this.windowStart), edit.names, edit.values, edit.prefixedFirst)
                this.skipTo(tokenEnd)
                this.holdOffset = tokenEnd
                this.resumedSelfClosing = this.window.charCodeAt(tokenEnd - this.windowStart - 2) === SLASH
                return
            }
            this.holdOffset = tokenStart
            return
        }
        if (edit.holdChild && edit.mode === MODE_NONE && this.window.charCodeAt(tokenEnd - this.windowStart - 2) !== SLASH) {
            this.copyTo(tokenStart)
            this.output += edit.before
            let held = this.window.substring(tokenStart - this.windowStart, tokenEnd - this.windowStart)
            if (hasAttributeEdit) held = rewriteTag(held, edit.names, edit.values, edit.prefixedFirst)
            this.heldTag = held
            this.skipTo(tokenEnd)
            return
        }
        if (!hasAttributeEdit && edit.before === '' && edit.after === '' && edit.mode === MODE_NONE) return
        this.copyTo(tokenStart)
        this.output += edit.before
        let tag = this.window.substring(tokenStart - this.windowStart, tokenEnd - this.windowStart)
        const selfClosing = tag.charCodeAt(tag.length - 2) === SLASH
        if (hasAttributeEdit) tag = rewriteTag(tag, edit.names, edit.values, edit.prefixedFirst)
        if (edit.mode === MODE_DROP) {
            this.skipTo(tokenEnd)
            this.dropDepth = 1
            this.mode = MODE_DROP
            this.output += edit.after
            this.checkFull()
            return
        }
        if (edit.mode === MODE_REPLACE || edit.mode === MODE_TRANSFORM) {
            this.selfClosing = selfClosing
            this.qualifiedName = qualifiedNameOf(tag)
            if (selfClosing) tag = tag.substring(0, tag.length - 2) + '>'
            this.output += tag + edit.after
            this.skipTo(tokenEnd)
            this.dropDepth = 1
            this.mode = edit.mode
            this.captured = ''
            this.transform = edit.transform
            this.content = edit.content
            this.maxChars = edit.maxChars
            this.events.wantsText = edit.mode === MODE_TRANSFORM || this.handler.wantsText === true
            this.checkFull()
            return
        }
        this.skipTo(tokenEnd)
        if (selfClosing) {
            this.deferredTag = tag
            this.deferredAfter = edit.after
            return
        }
        this.output += tag + edit.after
        this.checkFull()
    }

    private flushHeld(): void {
        if (this.heldTag === undefined) return
        if (this.edit.keepHolding) {
            if (this.window.length - this.cursor > MAX_HELD_CHARS) throw new XlsxReadError('LIMIT', `A cell has more than ${MAX_HELD_CHARS} characters before its formula`)
            return
        }
        const removals = this.edit.heldRemovals
        let tag = this.heldTag
        this.heldTag = undefined
        if (removals.length > 0) tag = rewriteTag(tag, removals, new Array(removals.length).fill(undefined), new Array(removals.length).fill(false))
        this.output += tag
    }

    private onClose(name: string): void {
        if (this.dropDepth > 0) {
            this.dropDepth--
            if (this.dropDepth === 0) this.endDrop(name)
            return
        }
        if (this.heldTag !== undefined) this.checkHeldLength(this.scanner.tokenStart - this.windowStart)
        const edit = this.edit
        edit.reset(false)
        this.handler.close?.(name, edit)
        this.events.wantsText = this.handler.wantsText === true
        this.flushHeld()
        const resumedSelfClosing = this.resumedSelfClosing
        this.resumedSelfClosing = false
        if (resumedSelfClosing && edit.before !== '') throw new Error('insertBefore in the end event of a self-closing tag does not work after pauseBefore with an attribute edit on that tag')
        const deferred = this.deferredTag
        const deferredAfter = this.deferredAfter
        this.deferredTag = undefined
        this.deferredAfter = ''
        const tokenStart = this.scanner.tokenStart
        const tokenEnd = this.scanner.tokenEnd
        if (edit.holdTag) {
            refuseWithPause(edit, 'an end tag')
            if (deferred !== undefined) this.output += deferred + deferredAfter
            else this.copyTo(tokenStart)
            this.holdOffset = tokenStart
            this.events.pauseRequested = true
            return
        }
        if (edit.before === '' && edit.after === '' && deferred === undefined) return
        if (deferred !== undefined) {
            if (edit.before === '') {
                this.output += deferred + deferredAfter
            } else {
                this.output += deferred.substring(0, deferred.length - 2) + '>' + deferredAfter + edit.before + `</${qualifiedNameOf(deferred)}>`
            }
        } else if (edit.before !== '') {
            this.copyTo(tokenStart)
            const selfClosing = this.window.charCodeAt(tokenStart - this.windowStart + 1) !== SLASH
            if (selfClosing) {
                const tag = this.window.substring(tokenStart - this.windowStart, tokenEnd - this.windowStart)
                this.output += tag.substring(0, tag.length - 2) + '>' + edit.before + `</${qualifiedNameOf(tag)}>`
                this.skipTo(tokenEnd)
            } else {
                this.output += edit.before
            }
        }
        if (edit.after !== '') {
            this.copyTo(tokenEnd)
            this.output += edit.after
        }
        this.checkFull()
    }

    private endDrop(name: string): void {
        const tokenStart = this.scanner.tokenStart
        const tokenEnd = this.scanner.tokenEnd
        const mode = this.mode
        this.mode = MODE_NONE
        if (mode === MODE_DROP) {
            this.skipTo(tokenEnd)
        } else {
            const content = mode === MODE_TRANSFORM ? this.transform!(this.captured) : this.content
            this.captured = ''
            this.output += escapeXml(content)
            const edit = this.edit
            edit.reset(false)
            this.handler.close?.(name, edit)
            this.events.wantsText = this.handler.wantsText === true
            if (this.selfClosing) {
                this.output += edit.before + `</${this.qualifiedName}>` + edit.after
            } else {
                this.skipTo(tokenStart)
                this.output += edit.before
                if (edit.after !== '') {
                    this.copyTo(tokenEnd)
                    this.output += edit.after
                }
            }
        }
        this.checkFull()
    }
}

/**
 * Rewrites an XML part from a stream of UTF-8 bytes. `write` gets the output in pieces of about 64 KiB and the rewriter waits for it,
 * so a slow output slows the read. A strict rewriter refuses bytes that are not UTF-8 and characters that XML does not allow. Another rewriter turns bytes that are not UTF-8 into U+FFFD.
 */
export async function rewriteXml(
    chunks: AsyncIterable<Uint8Array>,
    handler: XmlRewriteHandler,
    partName: string,
    write: (bytes: Uint8Array) => void | Promise<void>,
    maxHeldChars = MAX_HELD_CHARS,
    strict = false
): Promise<void> {
    const rewriter = new XmlRewriter(handler, partName, maxHeldChars, strict)
    const decoder = strict ? new StrictUtf8Decoder(partName) : new StringDecoder('utf8')
    const flush = async (force: boolean): Promise<void> => {
        if (rewriter.outputLength >= XML_OUTPUT_BUFFER_CHARS || (force && rewriter.outputLength > 0)) {
            await write(Buffer.from(rewriter.takeOutput(), 'utf8'))
        }
    }
    const drain = async (): Promise<void> => {
        while (rewriter.paused) {
            await flush(true)
            rewriter.resume()
        }
        await flush(false)
    }
    for await (const chunk of chunks) {
        rewriter.write(decoder.write(Buffer.from(chunk.buffer, chunk.byteOffset, chunk.byteLength)))
        await drain()
        if (decoder instanceof StrictUtf8Decoder) decoder.throwIfProblem()
    }
    const rest = decoder.end()
    if (rest.length > 0) {
        rewriter.write(rest)
        await drain()
    }
    if (decoder instanceof StrictUtf8Decoder) decoder.throwIfProblem()
    rewriter.end()
    await flush(true)
}
