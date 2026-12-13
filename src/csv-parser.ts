import { ConvertError } from './convert-error'

/** Excel holds 32,767 characters in one cell. */
export const CSV_MAX_FIELD_CHARS = 32767
/** Excel holds 16,384 columns. */
export const CSV_MAX_FIELDS = 16384
/** The same limit as the reader: the text of all fields of one record. */
export const CSV_MAX_RECORD_CHARS = 33554432

const QUOTE = 34
const CR = 13
const LF = 10

const FIELD_START = 0
const UNQUOTED = 1
const QUOTED = 2
const QUOTE_IN_QUOTED = 3

/**
 * A pull parser for RFC 4180 CSV. `feed` gives it a piece of text, and `next` returns the records of that piece one by one.
 * Between pieces it keeps only the current field and the current record, and the limits above cap both.
 * A character after the closing quote, as in `"ab"cd`, becomes plain text: the field is `abcd`.
 */
export class CsvParser {
    private text = ''
    private position = 0
    private state = FIELD_START
    private fields: string[] = []
    private field = ''
    private quotedField = false
    private recordChars = 0
    private skipLineFeed = false
    private recordNumber = 1

    constructor(private readonly delimiter: number, private readonly skipEmptyLines: boolean) {}

    /** The number of the record that the parser reads now, from 1. Empty lines count. */
    get currentRecord(): number {
        return this.recordNumber
    }

    feed(text: string): void {
        this.text = text
        this.position = 0
    }

    next(): string[] | undefined {
        const text = this.text
        const length = text.length
        const delimiter = this.delimiter
        let position = this.position
        while (position < length) {
            if (this.skipLineFeed) {
                this.skipLineFeed = false
                if (text.charCodeAt(position) === LF) {
                    position++
                    continue
                }
            }
            if (this.state === UNQUOTED) {
                let end = position
                while (end < length) {
                    const code = text.charCodeAt(end)
                    if (code === delimiter || code === CR || code === LF) break
                    end++
                }
                this.append(text, position, end)
                position = end
                if (end < length) {
                    const code = text.charCodeAt(end)
                    position++
                    if (code === delimiter) {
                        this.endField()
                    } else {
                        this.skipLineFeed = code === CR
                        const record = this.endRecord()
                        if (record !== undefined) {
                            this.position = position
                            return record
                        }
                    }
                }
            } else if (this.state === QUOTED) {
                const end = text.indexOf('"', position)
                if (end === -1) {
                    this.append(text, position, length)
                    position = length
                } else {
                    this.append(text, position, end)
                    position = end + 1
                    this.state = QUOTE_IN_QUOTED
                }
            } else {
                const code = text.charCodeAt(position)
                if (code === QUOTE) {
                    if (this.state === QUOTE_IN_QUOTED) {
                        this.append('"', 0, 1)
                        this.state = QUOTED
                    } else {
                        this.state = QUOTED
                        this.quotedField = true
                    }
                    position++
                } else if (code === delimiter) {
                    this.endField()
                    position++
                } else if (code === CR || code === LF) {
                    position++
                    this.skipLineFeed = code === CR
                    const record = this.endRecord()
                    if (record !== undefined) {
                        this.position = position
                        return record
                    }
                } else {
                    this.state = UNQUOTED
                }
            }
        }
        this.position = length
        return undefined
    }

    /** Call after the last `next()` returned `undefined`. Returns the last record when the input has no line end at the end. */
    finish(): string[] | undefined {
        if (this.state === QUOTED) {
            throw new ConvertError('BAD_CSV', `Record ${this.recordNumber} has a quote that does not close before the end of the input`, this.recordNumber)
        }
        if (this.state === FIELD_START && this.fields.length === 0 && !this.quotedField) return undefined
        this.state = FIELD_START
        return this.endRecord()
    }

    private append(text: string, start: number, end: number): void {
        const size = end - start
        if (size === 0) return
        if (this.field.length + size > CSV_MAX_FIELD_CHARS) {
            throw new ConvertError('FIELD_TOO_LONG',
                `Field ${this.fields.length + 1} of record ${this.recordNumber} has more than ${CSV_MAX_FIELD_CHARS} characters. Excel cannot hold this. Check for a quote that does not close.`,
                this.recordNumber)
        }
        this.field += size === text.length ? text : text.substring(start, end)
    }

    private endField(): void {
        if (this.fields.length >= CSV_MAX_FIELDS) {
            throw new ConvertError('TOO_MANY_FIELDS', `Record ${this.recordNumber} has more than ${CSV_MAX_FIELDS} fields. Excel cannot show more columns.`, this.recordNumber)
        }
        this.recordChars += this.field.length
        if (this.recordChars > CSV_MAX_RECORD_CHARS) {
            throw new ConvertError('RECORD_TOO_LARGE', `Record ${this.recordNumber} has more than ${CSV_MAX_RECORD_CHARS} characters of text`, this.recordNumber)
        }
        this.fields.push(this.field)
        this.field = ''
        this.state = FIELD_START
        this.quotedField = false
    }

    private endRecord(): string[] | undefined {
        const empty = this.fields.length === 0 && this.field.length === 0 && !this.quotedField && this.state === FIELD_START
        let record: string[] | undefined
        if (empty && this.skipEmptyLines) {
            record = undefined
        } else {
            this.endField()
            record = this.fields
            this.fields = []
        }
        this.recordChars = 0
        this.recordNumber++
        return record
    }
}
