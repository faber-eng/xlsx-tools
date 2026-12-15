import { XlsxReadError } from './xlsx-read-error'

/** The longest formula in an `.xlsx` cell, as in Excel. */
export const MAX_FORMULA_CHARS = 8192
/** The longest `ss:Formula` text. R1C1 text is longer than A1 text. */
export const MAX_R1C1_FORMULA_CHARS = 32768
export const MAX_COLUMN = 16384
export const MAX_ROW = 1048576

const KIND_CELL = 0
const KIND_COLUMN = 1
const KIND_ROW = 2

const COLUMN_ABSOLUTE = 1
const ROW_ABSOLUTE = 2
const RANGE_START = 4
const RANGE_END = 8

const STRIDE = 6
const MAX_REFERENCE_DIGITS = 7
const REF_ERROR = '#REF!'

const QUOTE = 34
const HASH = 35
const BANG = 33
const DOLLAR = 36
const APOSTROPHE = 39
const OPEN_PAREN = 40
const MINUS = 45
const DOT = 46
const SLASH = 47
const COLON = 58
const QUESTION = 63
const OPEN_BRACKET = 91
const BACKSLASH = 92
const CLOSE_BRACKET = 93
const UNDERSCORE = 95

/** A formula after the scan: the text and its references, ready to shift many times. */
export interface CompiledFormula {
    readonly text: string
    /** Six integers for each reference: kind, start, end, column, row, flags. */
    readonly references: Int32Array
}

const found = { kind: 0, end: 0, column: 0, row: 0, flags: 0 }
let partValue = 0
let partAbsolute = false
let resolvedColumn = 0
let resolvedRow = 0

function isLetter(code: number): boolean {
    return (code >= 65 && code <= 90) || (code >= 97 && code <= 122)
}

function isDigit(code: number): boolean {
    return code >= 48 && code <= 57
}

function isWordChar(code: number): boolean {
    return isLetter(code) || isDigit(code) || code === DOT || code === UNDERSCORE || code === BACKSLASH || code === DOLLAR || code >= 0x80
}

function isWordStart(code: number): boolean {
    return isLetter(code) || code === UNDERSCORE || code === BACKSLASH || code === DOLLAR || code >= 0x80
}

function isNameNeighbour(code: number): boolean {
    return isLetter(code) || isDigit(code) || code === DOT || code === UNDERSCORE || code === BACKSLASH
}

function isRelativeNeighbour(code: number): boolean {
    return isNameNeighbour(code) || code === CLOSE_BRACKET
}

function endsReference(text: string, end: number): boolean {
    const next = text.charCodeAt(end)
    return next !== OPEN_PAREN && next !== OPEN_BRACKET && next !== BANG
}

function skipQuoted(text: string, start: number, quote: string, length: number): number {
    let index = start + 1
    for (;;) {
        index = text.indexOf(quote, index)
        if (index === -1) return length
        if (text.charCodeAt(index + 1) === text.charCodeAt(index)) {
            index += 2
            continue
        }
        return index + 1
    }
}

function skipBrackets(text: string, start: number, length: number): number {
    let depth = 1
    let index = start + 1
    while (index < length) {
        const code = text.charCodeAt(index)
        if (code === APOSTROPHE) {
            index += 2
            continue
        }
        if (code === OPEN_BRACKET) depth++
        else if (code === CLOSE_BRACKET && --depth === 0) return index + 1
        index++
    }
    return length
}

function skipErrorLiteral(text: string, start: number, length: number): number {
    let index = start + 1
    while (index < length) {
        const code = text.charCodeAt(index)
        if (!isLetter(code) && !isDigit(code) && code !== UNDERSCORE && code !== SLASH && code !== DOT) break
        index++
    }
    const last = text.charCodeAt(index)
    return last === BANG || last === QUESTION ? index + 1 : index
}

function numberEnd(text: string, start: number): number {
    let index = start
    while (isDigit(text.charCodeAt(index))) index++
    if (text.charCodeAt(index) === DOT) {
        index++
        while (isDigit(text.charCodeAt(index))) index++
    }
    const exponent = text.charCodeAt(index)
    if (exponent === 69 || exponent === 101) {
        let probe = index + 1
        const sign = text.charCodeAt(probe)
        if (sign === 43 || sign === MINUS) probe++
        if (isDigit(text.charCodeAt(probe))) {
            while (isDigit(text.charCodeAt(probe))) probe++
            index = probe
        }
    }
    return index
}

function wordEnd(text: string, start: number, length: number): number {
    let index = start + 1
    while (index < length && isWordChar(text.charCodeAt(index))) index++
    return index
}

function tokenEnd(text: string, start: number, length: number): number {
    const code = text.charCodeAt(start)
    if (isDigit(code) || (code === DOT && isDigit(text.charCodeAt(start + 1)))) return numberEnd(text, start)
    if (isWordStart(code)) return wordEnd(text, start, length)
    return -1
}

function classifyWord(text: string, start: number, end: number): boolean {
    let index = start
    let flags = 0
    if (text.charCodeAt(index) === DOLLAR) {
        flags = COLUMN_ABSOLUTE
        index++
    }
    if (isDigit(text.charCodeAt(index))) {
        const digitsStart = index
        let row = 0
        while (index < end && isDigit(text.charCodeAt(index))) {
            row = row * 10 + text.charCodeAt(index) - 48
            if (++index - digitsStart > MAX_REFERENCE_DIGITS) return false
        }
        if (index !== end || row < 1 || row > MAX_ROW) return false
        found.kind = KIND_ROW
        found.column = 0
        found.row = row
        found.flags = flags === 0 ? 0 : ROW_ABSOLUTE
        return true
    }
    const lettersStart = index
    let column = 0
    while (index < end && isLetter(text.charCodeAt(index))) {
        if (index - lettersStart === 3) return false
        column = column * 26 + (text.charCodeAt(index) & 31)
        index++
    }
    if (index === lettersStart || column > MAX_COLUMN) return false
    if (index === end) {
        found.kind = KIND_COLUMN
        found.column = column
        found.row = 0
        found.flags = flags
        return true
    }
    if (text.charCodeAt(index) === DOLLAR) {
        flags |= ROW_ABSOLUTE
        index++
    }
    const digitsStart = index
    let row = 0
    while (index < end && isDigit(text.charCodeAt(index))) {
        row = row * 10 + text.charCodeAt(index) - 48
        if (++index - digitsStart > MAX_REFERENCE_DIGITS) return false
    }
    if (index !== end || index === digitsStart || row < 1 || row > MAX_ROW) return false
    found.kind = KIND_CELL
    found.column = column
    found.row = row
    found.flags = flags
    return true
}

const columnNames: string[] = []

function columnLetters(column: number): string {
    let name = columnNames[column]
    if (name === undefined) {
        name = ''
        let rest = column
        while (rest > 0) {
            name = String.fromCharCode(65 + (rest - 1) % 26) + name
            rest = Math.floor((rest - 1) / 26)
        }
        columnNames[column] = name
    }
    return name
}

function formatReference(kind: number, column: number, row: number, flags: number): string {
    if (kind === KIND_ROW) return (flags & ROW_ABSOLUTE) !== 0 ? '$' + row : String(row)
    const letters = (flags & COLUMN_ABSOLUTE) !== 0 ? '$' + columnLetters(column) : columnLetters(column)
    if (kind === KIND_COLUMN) return letters
    return (flags & ROW_ABSOLUTE) !== 0 ? letters + '$' + row : letters + row
}

function grow(references: Int32Array): Int32Array {
    const bigger = new Int32Array(references.length * 2)
    bigger.set(references)
    return bigger
}

/**
 * Finds the cell references in an A1 formula. One pass, no regular expression, no recursion, linear time, and it never throws.
 * Strings, quoted sheet names, bracket text (structured references, external books), error literals and numbers are not references.
 * The caller enforces `MAX_FORMULA_CHARS`.
 */
export function compileFormula(text: string): CompiledFormula {
    const length = text.length
    let references: Int32Array = new Int32Array(STRIDE * 8)
    let used = 0
    let index = 0
    while (index < length) {
        const code = text.charCodeAt(index)
        if (code === QUOTE || code === APOSTROPHE) {
            index = skipQuoted(text, index, code === QUOTE ? '"' : "'", length)
            continue
        }
        if (code === OPEN_BRACKET) {
            index = skipBrackets(text, index, length)
            continue
        }
        if (code === HASH) {
            index = skipErrorLiteral(text, index, length)
            continue
        }
        const first = tokenEnd(text, index, length)
        if (first === -1) {
            index++
            continue
        }
        if (index > 0 && isNameNeighbour(text.charCodeAt(index - 1))) {
            index = first
            continue
        }
        if (!classifyWord(text, index, first)) {
            index = first
            continue
        }
        const kind = found.kind
        const column = found.column
        const row = found.row
        const flags = found.flags
        let end = first
        let paired = false
        if (text.charCodeAt(first) === COLON) {
            const second = tokenEnd(text, first + 1, length)
            if (second !== -1 && endsReference(text, second) && classifyWord(text, first + 1, second) && found.kind === kind) {
                paired = true
                end = second
            }
        }
        if (!paired && (kind !== KIND_CELL || !endsReference(text, first))) {
            index = first
            continue
        }
        if ((used + 2) * STRIDE > references.length) references = grow(references)
        let at = used * STRIDE
        references[at] = kind
        references[at + 1] = index
        references[at + 2] = first
        references[at + 3] = column
        references[at + 4] = row
        references[at + 5] = paired ? flags | RANGE_START : flags
        used++
        if (paired) {
            at += STRIDE
            references[at] = kind
            references[at + 1] = first + 1
            references[at + 2] = end
            references[at + 3] = found.column
            references[at + 4] = found.row
            references[at + 5] = found.flags | RANGE_END
            used++
        }
        index = end
    }
    return { text, references: references.slice(0, used * STRIDE) }
}

/** The memory that a compiled formula holds, by the rule of the shared formula table: 2 bytes for each character, 24 for each reference, 320 for the entry. */
export function compiledFormulaBytes(compiled: CompiledFormula): number {
    return compiled.text.length * 2 + (compiled.references.length / STRIDE) * 24 + 320
}

function shiftEnd(kind: number, column: number, row: number, flags: number, rowOffset: number, columnOffset: number): boolean {
    resolvedColumn = (flags & COLUMN_ABSOLUTE) !== 0 || kind === KIND_ROW ? column : column + columnOffset
    resolvedRow = (flags & ROW_ABSOLUTE) !== 0 || kind === KIND_COLUMN ? row : row + rowOffset
    return (kind === KIND_ROW || (resolvedColumn >= 1 && resolvedColumn <= MAX_COLUMN)) && (kind === KIND_COLUMN || (resolvedRow >= 1 && resolvedRow <= MAX_ROW))
}

/**
 * Moves the relative parts of the references by the row and column offsets, as Excel does for a shared formula.
 * A reference that leaves the sheet becomes `#REF!`. A range with one end outside becomes one `#REF!`. The sheet prefix stays.
 * A reference that does not move keeps its original text.
 */
export function shiftFormula(compiled: CompiledFormula, rowOffset: number, columnOffset: number): string {
    const references = compiled.references
    const text = compiled.text
    const total = references.length
    let output = ''
    let last = 0
    for (let at = 0; at < total; at += STRIDE) {
        const kind = references[at]
        const start = references[at + 1]
        const flags = references[at + 5]
        let end = references[at + 2]
        let replacement: string
        if ((flags & RANGE_START) !== 0) {
            const secondAt = at + STRIDE
            end = references[secondAt + 2]
            const firstOk = shiftEnd(kind, references[at + 3], references[at + 4], flags, rowOffset, columnOffset)
            const firstColumn = resolvedColumn
            const firstRow = resolvedRow
            const secondFlags = references[secondAt + 5]
            if (firstOk && shiftEnd(kind, references[secondAt + 3], references[secondAt + 4], secondFlags, rowOffset, columnOffset)) {
                const firstText = firstColumn === references[at + 3] && firstRow === references[at + 4]
                    ? text.substring(start, references[at + 2])
                    : formatReference(kind, firstColumn, firstRow, flags)
                const secondText = resolvedColumn === references[secondAt + 3] && resolvedRow === references[secondAt + 4]
                    ? text.substring(references[secondAt + 1], end)
                    : formatReference(kind, resolvedColumn, resolvedRow, secondFlags)
                replacement = firstText + ':' + secondText
            } else {
                replacement = REF_ERROR
            }
            at += STRIDE
        } else if (shiftEnd(kind, references[at + 3], references[at + 4], flags, rowOffset, columnOffset)) {
            replacement = resolvedColumn === references[at + 3] && resolvedRow === references[at + 4]
                ? text.substring(start, end)
                : formatReference(kind, resolvedColumn, resolvedRow, flags)
        } else {
            replacement = REF_ERROR
        }
        output += text.substring(last, start) + replacement
        last = end
    }
    return ownText(output + text.substring(last))
}

function readPart(text: string, start: number, length: number, maxAbsolute: number): number {
    const code = text.charCodeAt(start)
    if (code === OPEN_BRACKET) {
        let index = start + 1
        const negative = text.charCodeAt(index) === MINUS
        if (negative) index++
        const digitsStart = index
        let value = 0
        while (index < length && index - digitsStart <= MAX_REFERENCE_DIGITS && isDigit(text.charCodeAt(index))) {
            value = value * 10 + text.charCodeAt(index) - 48
            index++
        }
        if (index === digitsStart || index - digitsStart > MAX_REFERENCE_DIGITS || text.charCodeAt(index) !== CLOSE_BRACKET) return -1
        partValue = negative ? -value : value
        partAbsolute = false
        return index + 1
    }
    if (isDigit(code)) {
        let index = start
        let value = 0
        while (index < length && index - start <= MAX_REFERENCE_DIGITS && isDigit(text.charCodeAt(index))) {
            value = value * 10 + text.charCodeAt(index) - 48
            index++
        }
        if (index - start > MAX_REFERENCE_DIGITS || value < 1 || value > maxAbsolute) return -1
        partValue = value
        partAbsolute = true
        return index
    }
    partValue = 0
    partAbsolute = false
    return start
}

function matchRelativeReference(text: string, start: number, length: number): boolean {
    let index = start
    let row = 0
    let column = 0
    let flags = 0
    let hasRow = false
    let hasColumn = false
    let code = text.charCodeAt(index)
    if (code === 82 || code === 114) {
        hasRow = true
        index = readPart(text, index + 1, length, MAX_ROW)
        if (index === -1) return false
        row = partValue
        if (partAbsolute) flags |= ROW_ABSOLUTE
    }
    code = text.charCodeAt(index)
    if (code === 67 || code === 99) {
        hasColumn = true
        index = readPart(text, index + 1, length, MAX_COLUMN)
        if (index === -1) return false
        column = partValue
        if (partAbsolute) flags |= COLUMN_ABSOLUTE
    }
    if (!hasRow && !hasColumn) return false
    const next = text.charCodeAt(index)
    if (isWordChar(next) || next === OPEN_PAREN || next === OPEN_BRACKET || next === BANG) return false
    found.kind = hasRow && hasColumn ? KIND_CELL : hasRow ? KIND_ROW : KIND_COLUMN
    found.end = index
    found.column = column
    found.row = row
    found.flags = flags
    return true
}

function resolveRelative(kind: number, column: number, row: number, flags: number, baseRow: number, baseColumn: number): boolean {
    resolvedColumn = (flags & COLUMN_ABSOLUTE) !== 0 ? column : baseColumn + column
    resolvedRow = (flags & ROW_ABSOLUTE) !== 0 ? row : baseRow + row
    return (kind === KIND_ROW || (resolvedColumn >= 1 && resolvedColumn <= MAX_COLUMN)) && (kind === KIND_COLUMN || (resolvedRow >= 1 && resolvedRow <= MAX_ROW))
}

/**
 * Copies a string into its own flat memory. A string made with `+` is a tree of pieces that costs about 6 bytes for each
 * character, and a substring of a parser chunk keeps the whole chunk alive. The copy costs 1 byte for each Latin-1 character.
 */
export function ownText(text: string): string {
    return text.length < 13 ? text : (' ' + text).substring(1)
}

/**
 * Converts an R1C1 formula (SpreadsheetML `ss:Formula`) to A1 text for the cell at `row` and `column` (both from 1).
 * Relative parts count from the cell. A reference outside the sheet becomes `#REF!`. One pass, linear time, and it never throws.
 * The caller enforces `MAX_R1C1_FORMULA_CHARS` for the input. The output has at most 15 times the characters of the input: at row 1,048,576 a bare `R` (1 character) becomes `1048576:1048576` (15 characters).
 * Returns `undefined` as soon as the output has more than `maxOutput` characters, so the work and the memory stay small.
 */
export function r1c1ToA1(text: string, row: number, column: number): string
export function r1c1ToA1(text: string, row: number, column: number, maxOutput: number): string | undefined
export function r1c1ToA1(text: string, row: number, column: number, maxOutput: number = Infinity): string | undefined {
    const length = text.length
    let output = ''
    let last = 0
    let index = 0
    while (index < length) {
        const code = text.charCodeAt(index)
        if (code === QUOTE || code === APOSTROPHE) {
            index = skipQuoted(text, index, code === QUOTE ? '"' : "'", length)
            continue
        }
        if (code === HASH) {
            index = skipErrorLiteral(text, index, length)
            continue
        }
        const candidate = code === 82 || code === 114 || code === 67 || code === 99
        if (!candidate && code === OPEN_BRACKET) {
            index = skipBrackets(text, index, length)
            continue
        }
        const skipEnd = tokenEnd(text, index, length)
        if (skipEnd === -1) {
            index++
            continue
        }
        if (!candidate || (index > 0 && isRelativeNeighbour(text.charCodeAt(index - 1))) || !matchRelativeReference(text, index, length)) {
            index = skipEnd
            continue
        }
        const kind = found.kind
        const firstColumn = found.column
        const firstRow = found.row
        const firstFlags = found.flags
        const firstEnd = found.end
        const start = index
        let end = firstEnd
        let replacement: string
        const firstOk = resolveRelative(kind, firstColumn, firstRow, firstFlags, row, column)
        const firstResolvedColumn = resolvedColumn
        const firstResolvedRow = resolvedRow
        if (text.charCodeAt(firstEnd) === COLON && matchRelativeReference(text, firstEnd + 1, length) && found.kind === kind) {
            end = found.end
            if (firstOk && resolveRelative(kind, found.column, found.row, found.flags, row, column)) {
                replacement = formatReference(kind, firstResolvedColumn, firstResolvedRow, firstFlags) + ':' + formatReference(kind, resolvedColumn, resolvedRow, found.flags)
            } else {
                replacement = REF_ERROR
            }
        } else if (!firstOk) {
            replacement = REF_ERROR
        } else {
            const single = formatReference(kind, firstResolvedColumn, firstResolvedRow, firstFlags)
            replacement = kind === KIND_CELL ? single : single + ':' + single
        }
        output += text.substring(last, start) + replacement
        if (output.length > maxOutput) return undefined
        last = end
        index = end
    }
    output += text.substring(last)
    return output.length > maxOutput ? undefined : ownText(output)
}

function plainCell(column: number, row: number): string {
    return columnLetters(column) + row
}

/**
 * Converts an `ss:ArrayRange` (R1C1, one cell or two cells with a colon) to an A1 range such as `C2:C4`, for the cell at `row` and `column`.
 * Returns `undefined` when the text is not a range of cells or a cell is outside the sheet.
 */
export function r1c1RangeToA1(range: string, row: number, column: number): string | undefined {
    const length = range.length
    if (!matchRelativeReference(range, 0, length) || found.kind !== KIND_CELL) return undefined
    const firstEnd = found.end
    if (!resolveRelative(KIND_CELL, found.column, found.row, found.flags, row, column)) return undefined
    const first = plainCell(resolvedColumn, resolvedRow)
    if (firstEnd === length) return first
    if (range.charCodeAt(firstEnd) !== COLON || !matchRelativeReference(range, firstEnd + 1, length) || found.kind !== KIND_CELL || found.end !== length) return undefined
    if (!resolveRelative(KIND_CELL, found.column, found.row, found.flags, row, column)) return undefined
    return first + ':' + plainCell(resolvedColumn, resolvedRow)
}

/** Throws `XlsxReadError` `LIMIT` when a formula is longer than `limit` characters. `where` names the cell, for example `Cell B5`. */
export function checkFormulaLength(text: string, limit: number, where: string): void {
    if (text.length > limit) throw formulaTooLong(limit, where)
}

export function formulaTooLong(limit: number, where: string): XlsxReadError {
    return new XlsxReadError('LIMIT', `${where} has a formula longer than ${limit.toLocaleString('en-US')} characters`)
}
