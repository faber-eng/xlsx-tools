import { ConvertError } from './convert-error'

export const JSON_MAX_RECORD_BYTES = 16 * 1048576
export const JSON_MAX_DEPTH = 64
export const JSON_MAX_RECORD_VALUES = 1048576

export type JsonFormat = 'array' | 'ndjson'

const OPEN_BRACE = 123
const CLOSE_BRACE = 125
const OPEN_BRACKET = 91
const CLOSE_BRACKET = 93
const QUOTE = 34
const BACKSLASH = 92
const COMMA = 44
const COLON = 58
const BOM = [0xef, 0xbb, 0xbf]

const BEFORE_FORMAT = 0
const BEFORE_ELEMENT = 1
const IN_ELEMENT = 2
const AFTER_ELEMENT = 3
const AFTER_ARRAY = 4

const integerKeyPattern = /^(0|[1-9]\d*)$/

function isSpace(code: number): boolean {
    return code === 32 || code === 9 || code === 10 || code === 13
}

/** Reads the keys of an object in the order of the text. A JavaScript object puts integer-like keys first, so it loses this order. */
function keysInTextOrder(text: string): string[] {
    const keys = new Set<string>()
    let depth = 0
    for (let index = 0; index < text.length; index++) {
        const code = text.charCodeAt(index)
        if (code === QUOTE) {
            let end = index + 1
            while (end < text.length) {
                const next = text.charCodeAt(end)
                if (next === BACKSLASH) end += 2
                else if (next === QUOTE) break
                else end++
            }
            if (depth === 1) {
                let after = end + 1
                while (isSpace(text.charCodeAt(after))) after++
                if (text.charCodeAt(after) === COLON) keys.add(JSON.parse(text.substring(index, end + 1)))
            }
            index = end
        } else if (code === OPEN_BRACE || code === OPEN_BRACKET) {
            depth++
        } else if (code === CLOSE_BRACE || code === CLOSE_BRACKET) {
            depth--
        }
    }
    return Array.from(keys)
}

/**
 * A pull scanner for a JSON array of objects, or for NDJSON. It finds the end of each top-level object by counting
 * braces outside strings, and it parses only that object with `JSON.parse`. It works on bytes: JSON syntax is ASCII,
 * and no byte of a multi-byte UTF-8 character is ASCII.
 * One object waits in memory as a list of chunk views. `maxRecordBytes` caps it.
 */
export class JsonRecordScanner {
    private chunk: Buffer = Buffer.alloc(0)
    private position = 0
    private phase = BEFORE_FORMAT
    private format: JsonFormat | undefined
    private bomMatched = 0
    private bomDone = false
    private afterComma = false
    private parts: Buffer[] = []
    private partsBytes = 0
    private depth = 0
    private values = 0
    private inString = false
    private escaped = false
    private recordNumber = 0
    private elementStart = 0

    /** The keys of the first object in the order of the text. It is set after the first `next()` that returns an object. */
    firstRecordKeys: string[] | undefined
    /** The size in bytes of the text of the object that the last `next()` returned. */
    lastRecordBytes = 0
    /** The number of `{`, `[` and `,` outside strings in the object that the last `next()` returned. */
    lastRecordValues = 0

    constructor(format: JsonFormat | 'auto', private readonly maxRecordBytes: number) {
        this.format = format === 'auto' ? undefined : format
    }

    /** The number of the last object that the scanner found, from 1. */
    get currentRecord(): number {
        return this.recordNumber
    }

    feed(chunk: Buffer): void {
        this.chunk = chunk
        this.position = 0
    }

    next(): Record<string, unknown> | undefined {
        const chunk = this.chunk
        const length = chunk.length
        let position = this.position
        while (position < length) {
            const code = chunk[position]
            if (!this.bomDone) {
                if (this.bomMatched === 0 && code !== BOM[0]) {
                    this.bomDone = true
                } else if (code === BOM[this.bomMatched]) {
                    this.bomMatched++
                    position++
                    if (this.bomMatched === BOM.length) this.bomDone = true
                    continue
                } else {
                    throw new ConvertError('BAD_JSON', 'The input starts with bytes that are not a UTF-8 byte order mark. JSON input must be UTF-8.')
                }
            }
            if (this.phase === IN_ELEMENT) {
                const found = this.scanElement(position)
                if (found === undefined) {
                    position = length
                    break
                }
                this.position = found.end
                this.phase = this.format === 'array' ? AFTER_ELEMENT : BEFORE_ELEMENT
                return found.value
            }
            if (isSpace(code)) {
                position++
                continue
            }
            switch (this.phase) {
                case BEFORE_FORMAT:
                    if (this.format === undefined) this.format = code === OPEN_BRACKET ? 'array' : 'ndjson'
                    if (this.format === 'array') {
                        if (code !== OPEN_BRACKET) throw new ConvertError('BAD_JSON', 'The JSON array must start with [')
                        position++
                    }
                    this.phase = BEFORE_ELEMENT
                    break
                case BEFORE_ELEMENT:
                    if (code === CLOSE_BRACKET && this.format === 'array' && !this.afterComma) {
                        this.phase = AFTER_ARRAY
                        position++
                    } else {
                        if (code !== OPEN_BRACE) {
                            throw new ConvertError('BAD_JSON', `Record ${this.recordNumber + 1} does not start with {. Each record must be a JSON object.`, this.recordNumber + 1)
                        }
                        this.afterComma = false
                        this.recordNumber++
                        this.phase = IN_ELEMENT
                        this.depth = 0
                        this.values = 0
                        this.inString = false
                        this.escaped = false
                        this.partsBytes = 0
                        this.parts = []
                        this.elementStart = position
                    }
                    break
                case AFTER_ELEMENT:
                    if (code === COMMA) {
                        this.afterComma = true
                        this.phase = BEFORE_ELEMENT
                    } else if (code === CLOSE_BRACKET) {
                        this.phase = AFTER_ARRAY
                    } else {
                        throw new ConvertError('BAD_JSON', `Expected , or ] after record ${this.recordNumber}`, this.recordNumber)
                    }
                    position++
                    break
                default:
                    throw new ConvertError('BAD_JSON', 'The JSON input has data after the end of the array')
            }
        }
        this.position = length
        return undefined
    }

    /** Call after the last `next()` returned `undefined`, at the end of the input. */
    finish(): void {
        if (this.phase === IN_ELEMENT) {
            throw new ConvertError('BAD_JSON', `The input ends inside record ${this.recordNumber}`, this.recordNumber)
        }
        if (this.format === 'array' && this.phase !== AFTER_ARRAY) {
            throw new ConvertError('BAD_JSON', this.phase === BEFORE_FORMAT ? 'The JSON array must start with [' : 'The JSON array does not end with ]')
        }
    }

    private scanElement(start: number): { end: number, value: Record<string, unknown> } | undefined {
        const chunk = this.chunk
        const length = chunk.length
        let depth = this.depth
        let values = this.values
        let inString = this.inString
        let escaped = this.escaped
        let end = -1
        for (let index = start; index < length; index++) {
            const code = chunk[index]
            if (inString) {
                if (escaped) escaped = false
                else if (code === BACKSLASH) escaped = true
                else if (code === QUOTE) inString = false
            } else if (code === QUOTE) {
                inString = true
            } else if (code === COMMA) {
                values++
            } else if (code === OPEN_BRACE || code === OPEN_BRACKET) {
                values++
                if (++depth > JSON_MAX_DEPTH) {
                    throw new ConvertError('TOO_DEEP', `Record ${this.recordNumber} has more than ${JSON_MAX_DEPTH} levels of nesting`, this.recordNumber)
                }
            } else if (code === CLOSE_BRACE || code === CLOSE_BRACKET) {
                if (--depth === 0) {
                    end = index + 1
                    break
                }
            }
        }
        const from = this.parts.length === 0 && this.partsBytes === 0 ? this.elementStart : 0
        const to = end === -1 ? length : end
        const size = this.partsBytes + (to - from)
        if (size > this.maxRecordBytes) {
            throw new ConvertError('RECORD_TOO_LARGE', `Record ${this.recordNumber} has more than ${this.maxRecordBytes} bytes. Set the maxRecordBytes option to a higher value.`, this.recordNumber)
        }
        if (values > JSON_MAX_RECORD_VALUES) {
            throw new ConvertError('RECORD_TOO_LARGE', `Record ${this.recordNumber} has more than ${JSON_MAX_RECORD_VALUES} values (objects, arrays and items). The limit is fixed.`, this.recordNumber)
        }
        if (end === -1) {
            this.parts.push(chunk.subarray(from, to))
            this.partsBytes = size
            this.depth = depth
            this.values = values
            this.inString = inString
            this.escaped = escaped
            this.elementStart = 0
            return undefined
        }
        let bytes: Buffer
        if (this.parts.length === 0) {
            bytes = chunk.subarray(from, to)
        } else {
            this.parts.push(chunk.subarray(from, to))
            bytes = Buffer.concat(this.parts, size)
            this.parts = []
        }
        this.partsBytes = 0
        this.lastRecordBytes = size
        this.lastRecordValues = values
        return { end, value: this.parse(bytes) }
    }

    private parse(bytes: Buffer): Record<string, unknown> {
        let value: unknown
        const text = bytes.toString('utf8')
        try {
            value = JSON.parse(text)
        } catch (error) {
            throw new ConvertError('BAD_JSON', `Record ${this.recordNumber} is not valid JSON: ${(error as Error).message}`, this.recordNumber)
        }
        if (typeof value !== 'object' || value === null || Array.isArray(value)) {
            throw new ConvertError('BAD_JSON', `Record ${this.recordNumber} is not a JSON object`, this.recordNumber)
        }
        const object = value as Record<string, unknown>
        if (this.recordNumber === 1) {
            const keys = Object.keys(object)
            let integerLike = false
            for (let index = 0; index < keys.length && !integerLike; index++) integerLike = integerKeyPattern.test(keys[index])
            this.firstRecordKeys = integerLike ? keysInTextOrder(text) : keys
        }
        return object
    }
}
