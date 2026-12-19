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
const BOTH_ABSOLUTE = COLUMN_ABSOLUTE | ROW_ABSOLUTE
const RANGE_START = 4
const RANGE_END = 8

const STRIDE = 6
const PREFIX_STRIDE = 3
const PREFIX_PRESENT = 1
const PREFIX_QUOTED = 2
const PREFIX_EXTERNAL = 4
const PREFIX_THREE_D = 8
const PREFIX_ERROR = 16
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
    /** Only with `compileFormula(text, true)`. Three integers for each reference: start and end of the sheet name text before the `!`, and the PREFIX flags. */
    readonly prefixes?: Int32Array
}

const found = { kind: 0, end: 0, column: 0, row: 0, flags: 0 }
const prefixFound = { start: 0, end: 0, flags: 0 }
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
 * With `recordPrefixes` (template mode) the result also has the span of the sheet name before each `!`. The reader does not use this, so its memory does not grow.
 */
export function compileFormula(text: string, recordPrefixes = false): CompiledFormula {
    const length = text.length
    let references: Int32Array = new Int32Array(STRIDE * 8)
    let prefixes: Int32Array | undefined = recordPrefixes ? new Int32Array(PREFIX_STRIDE * 8) : undefined
    let quotedStart = -1
    let quotedEnd = -1
    let bracketStart = -1
    let bracketEnd = -1
    let word0Start = -1
    let word0End = -1
    let word1Start = -1
    let word1End = -1
    let word2Start = -1
    let word2End = -1
    let used = 0
    let index = 0
    while (index < length) {
        const code = text.charCodeAt(index)
        if (code === QUOTE || code === APOSTROPHE) {
            const quoteStart = index
            index = skipQuoted(text, index, code === QUOTE ? '"' : "'", length)
            if (recordPrefixes && code === APOSTROPHE) {
                quotedStart = quoteStart
                quotedEnd = index
            }
            continue
        }
        if (code === OPEN_BRACKET) {
            if (recordPrefixes) bracketStart = index
            index = skipBrackets(text, index, length)
            if (recordPrefixes) bracketEnd = index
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
        if (recordPrefixes) {
            word2Start = word1Start
            word2End = word1End
            word1Start = word0Start
            word1End = word0End
            word0Start = index
            word0End = first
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
        if (prefixes !== undefined) {
            if ((used + 2) * PREFIX_STRIDE > prefixes.length) prefixes = grow(prefixes)
            findPrefix(text, index, quotedStart, quotedEnd, bracketStart, bracketEnd, word1Start, word1End, word2Start, word2End)
            prefixes[used * PREFIX_STRIDE] = prefixFound.start
            prefixes[used * PREFIX_STRIDE + 1] = prefixFound.end
            prefixes[used * PREFIX_STRIDE + 2] = prefixFound.flags
            if (paired) {
                prefixes[(used + 1) * PREFIX_STRIDE] = 0
                prefixes[(used + 1) * PREFIX_STRIDE + 1] = 0
                prefixes[(used + 1) * PREFIX_STRIDE + 2] = 0
            }
        }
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
        word0Start = -1
        word0End = -1
    }
    if (prefixes !== undefined) return { text, references: references.slice(0, used * STRIDE), prefixes: prefixes.slice(0, used * PREFIX_STRIDE) }
    return { text, references: references.slice(0, used * STRIDE) }
}

function findPrefix(
    text: string, index: number, quotedStart: number, quotedEnd: number, bracketStart: number, bracketEnd: number,
    word1Start: number, word1End: number, word2Start: number, word2End: number
): void {
    prefixFound.flags = 0
    if (index === 0 || text.charCodeAt(index - 1) !== BANG) return
    const bang = index - 1
    if (quotedEnd === bang) {
        let flags = PREFIX_PRESENT | PREFIX_QUOTED
        let hasColon = false
        let hasBracket = false
        for (let position = quotedStart + 1; position < bang; position++) {
            const code = text.charCodeAt(position)
            if (code === COLON) hasColon = true
            else if (code === OPEN_BRACKET) hasBracket = true
        }
        if (hasBracket) flags |= PREFIX_EXTERNAL
        else if (hasColon) flags |= PREFIX_THREE_D
        prefixFound.start = quotedStart
        prefixFound.end = bang
        prefixFound.flags = flags
        return
    }
    if (word1End !== bang) {
        prefixFound.start = bang
        prefixFound.end = bang
        prefixFound.flags = PREFIX_PRESENT | PREFIX_ERROR
        return
    }
    let start = word1Start
    let flags = PREFIX_PRESENT
    if (bracketEnd === start) {
        start = bracketStart
        flags |= PREFIX_EXTERNAL
    } else if (start > 0 && text.charCodeAt(start - 1) === COLON && word2End === start - 1) {
        start = word2Start
        flags |= PREFIX_THREE_D
        if (bracketEnd === start) {
            start = bracketStart
            flags |= PREFIX_EXTERNAL
        }
    }
    prefixFound.start = start
    prefixFound.end = bang
    prefixFound.flags = flags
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

/**
 * A callback for `insertRows` that gives a name to each reference whose new place depends on rows that are not known yet. `high` is the same plan
 * with the unknown rows set to one extra row each. `name` gets the sheet name text before the `!` (or `undefined` when the reference has no sheet name),
 * the absolute reference as it is in the template, `rowRelative` (true when a row part has no `$`) and `anyRelative` (true when a row part or a column part has no `$`). It returns the text that replaces the reference.
 */
export interface ReferenceNamer {
    high: RowInsertPlan
    name(sheetText: string | undefined, absoluteReference: string, rowRelative: boolean, anyRelative: boolean): string
}

export interface InsertPoint {
    /** The row of the template row (M), from 1, in the rows of the template. */
    row: number
    /** The number of rows that go in after it (D). */
    extra: number
}

/**
 * The insert points of one fill, sorted by row, with the sums that the rule needs. The rows are the rows of the template, so several
 * points compose. `threeDHit` becomes true when a 3-D reference includes the target sheet. Such a reference is not changed. The caller
 * must refuse it, and it can set `threeDIncludesTarget` when it knows the order of the sheets. Without it, a 3-D reference includes the
 * target sheet only when one of its two ends has the name of the target.
 */
export class RowInsertPlan {
    readonly rows: Int32Array
    readonly cumulative: Float64Array
    readonly targetName: string
    threeDHit = false
    formulaTooLong = false
    threeDIncludesTarget: ((first: string, last: string) => boolean) | undefined

    constructor(points: readonly InsertPoint[], targetName: string) {
        this.rows = new Int32Array(points.length)
        this.cumulative = new Float64Array(points.length + 1)
        this.targetName = foldName(targetName)
        let previous = 0
        for (let index = 0; index < points.length; index++) {
            const point = points[index]
            if (!Number.isInteger(point.row) || point.row <= previous || point.row > MAX_ROW) {
                throw new Error('The insert points need rows from 1 to 1,048,576 in strict ascending order')
            }
            if (!Number.isInteger(point.extra) || point.extra < 0) throw new Error('The insert points need a number of extra rows of 0 or more')
            this.rows[index] = point.row
            this.cumulative[index + 1] = this.cumulative[index] + point.extra
            previous = point.row
        }
    }

    countBefore(row: number): number {
        return this.countThrough(row - 1)
    }

    countThrough(row: number): number {
        const rows = this.rows
        let low = 0
        let high = rows.length
        while (low < high) {
            const middle = (low + high) >>> 1
            if (rows[middle] <= row) low = middle + 1
            else high = middle
        }
        return low
    }

    includesTarget(first: string, last: string): boolean {
        if (this.threeDIncludesTarget !== undefined) return this.threeDIncludesTarget(first, last)
        return foldName(first) === this.targetName || foldName(last) === this.targetName
    }
}

function unquoteSheetName(text: string): string {
    return text.indexOf("''") === -1 ? text : text.split("''").join("'")
}

function lowerCode(code: number): number {
    if (code >= 65 && code <= 90) return code + 32
    if (code < 128) return code
    if (code === 0x3c2) return 0x3c3
    const lower = String.fromCharCode(code).toLowerCase()
    return lower.length === 1 ? lower.charCodeAt(0) : code
}

/** Folds one UTF-16 unit at a time, as `sheetNameEquals` does, so every comparison of sheet names in the library uses one rule. */
export function foldName(name: string): string {
    let folded = ''
    for (let index = 0; index < name.length; index++) folded += String.fromCharCode(lowerCode(name.charCodeAt(index)))
    return folded
}

/** Compares the sheet name in `text[start, end)` with a lower case name, without a copy. A quoted name has `''` for each `'`. */
function sheetNameEquals(text: string, start: number, end: number, quoted: boolean, lowerName: string): boolean {
    let position = quoted ? start + 1 : start
    const stop = quoted ? end - 1 : end
    const length = lowerName.length
    let matched = 0
    while (position < stop) {
        const code = text.charCodeAt(position)
        if (quoted && code === APOSTROPHE && text.charCodeAt(position + 1) === APOSTROPHE) position++
        if (matched >= length || lowerCode(code) !== lowerName.charCodeAt(matched)) return false
        matched++
        position++
    }
    return matched === length
}

function sameSheetName(text: string, firstStart: number, firstEnd: number, firstQuoted: boolean, secondStart: number, secondEnd: number, secondQuoted: boolean): boolean {
    let first = firstQuoted ? firstStart + 1 : firstStart
    const firstStop = firstQuoted ? firstEnd - 1 : firstEnd
    let second = secondQuoted ? secondStart + 1 : secondStart
    const secondStop = secondQuoted ? secondEnd - 1 : secondEnd
    while (first < firstStop && second < secondStop) {
        let left = text.charCodeAt(first)
        let right = text.charCodeAt(second)
        if (firstQuoted && left === APOSTROPHE && text.charCodeAt(first + 1) === APOSTROPHE) first++
        if (secondQuoted && right === APOSTROPHE && text.charCodeAt(second + 1) === APOSTROPHE) second++
        left = lowerCode(left)
        right = lowerCode(right)
        if (left !== right) return false
        first++
        second++
    }
    return first >= firstStop && second >= secondStop
}

function prefixTargetsSheet(text: string, prefixes: Int32Array, reference: number, ownerIsTarget: boolean, plan: RowInsertPlan): boolean {
    const flags = prefixes[reference * PREFIX_STRIDE + 2]
    if ((flags & PREFIX_PRESENT) === 0) return ownerIsTarget
    if ((flags & (PREFIX_EXTERNAL | PREFIX_ERROR)) !== 0) return false
    const start = prefixes[reference * PREFIX_STRIDE]
    const end = prefixes[reference * PREFIX_STRIDE + 1]
    const quoted = (flags & PREFIX_QUOTED) !== 0
    if ((flags & PREFIX_THREE_D) !== 0) {
        const name = quoted ? unquoteSheetName(text.substring(start + 1, end - 1)) : text.substring(start, end)
        const colon = name.indexOf(':')
        if (plan.includesTarget(name.substring(0, colon), name.substring(colon + 1))) plan.threeDHit = true
        return false
    }
    return sheetNameEquals(text, start, end, quoted, plan.targetName)
}

/** True when the single cell at `at` is the first end of `Sheet!A1:Sheet!A5`: a colon, then a cell with the same sheet name. */
function isLongRange(text: string, references: Int32Array, prefixes: Int32Array, at: number, total: number): boolean {
    const next = at + STRIDE
    if (next >= total || references[next] !== KIND_CELL || (references[next + 5] & (RANGE_START | RANGE_END)) !== 0) return false
    const firstEnd = references[at + 2]
    const index = at / STRIDE
    const nextIndex = next / STRIDE
    const flags = prefixes[index * PREFIX_STRIDE + 2]
    const nextFlags = prefixes[nextIndex * PREFIX_STRIDE + 2]
    if ((flags & PREFIX_PRESENT) === 0 || (flags & ~PREFIX_QUOTED) !== (nextFlags & ~PREFIX_QUOTED) || text.charCodeAt(firstEnd) !== COLON) return false
    const secondPrefixStart = prefixes[nextIndex * PREFIX_STRIDE]
    if (secondPrefixStart !== firstEnd + 1) return false
    return sameSheetName(
        text,
        prefixes[index * PREFIX_STRIDE], prefixes[index * PREFIX_STRIDE + 1], (flags & PREFIX_QUOTED) !== 0,
        secondPrefixStart, prefixes[nextIndex * PREFIX_STRIDE + 1], (nextFlags & PREFIX_QUOTED) !== 0
    )
}

/**
 * Applies the rule of an insert of rows to the references of a formula (rule T of the template design). `compiled` must come from
 * `compileFormula(text, true)`. A reference counts when it has no sheet name and `ownerIsTarget` is true, or when its sheet name is the target
 * sheet. External and 3-D references do not change. One pass, linear time, and it never throws for a formula.
 *
 * With the points (M, D) of the plan, a cell in row r goes to r + the sum of D of the points with M < r. The start of a range
 * follows the same rule. The end of a range r2 goes to r2 + the sum of D of the points with M <= r2, so a range that holds M grows. An end
 * at the last row of the sheet stays. Whole columns do not change. Whole rows follow the range rule. A row past the last row of the sheet
 * becomes `#REF!`. `insidePoint` is the index of the point whose template row owns the formula. The end of a range at that M does not grow,
 * and the caller then moves the result down with `shiftFormula`.
 *
 * A reference with `#REF!` before the `!` (a deleted sheet) never counts. A result over `MAX_FORMULA_CHARS` sets `plan.formulaTooLong`.
 * The caller must then fail with `LIMIT`, as the reader does for a shared formula that grows too much.
 *
 * With `singleCellGrows` (and no `namer`), a single cell on the row of an insert point counts as the range of that row: `C5` becomes `C5:C8` when the
 * point adds 3 rows. Charts use it, because Excel writes the series of a one-row table as one cell.
 */
export function insertRows(
    compiled: CompiledFormula, plan: RowInsertPlan, ownerIsTarget: boolean, insidePoint = -1, namer?: ReferenceNamer, singleCellGrows = false
): string {
    const prefixes = compiled.prefixes
    if (prefixes === undefined) throw new Error('insertRows needs a formula from compileFormula(text, true)')
    const references = compiled.references
    const text = compiled.text
    const total = references.length
    const cumulative = plan.cumulative
    let output = ''
    let last = 0
    let changed = false
    for (let at = 0; at < total; at += STRIDE) {
        const kind = references[at]
        const flags = references[at + 5]
        const isRange = (flags & RANGE_START) !== 0
        if (kind === KIND_COLUMN || !prefixTargetsSheet(text, prefixes, at / STRIDE, ownerIsTarget, plan)) {
            if (isRange) at += STRIDE
            continue
        }
        const start = references[at + 1]
        const longForm = !isRange && kind === KIND_CELL && isLongRange(text, references, prefixes, at, total)
        if (!isRange && !longForm) {
            const row = references[at + 4]
            const moved = row + cumulative[plan.countBefore(row)]
            if (namer !== undefined && moved !== row + namer.high.cumulative[namer.high.countBefore(row)]) {
                const absolute = formatReference(kind, references[at + 3], row, flags | COLUMN_ABSOLUTE | ROW_ABSOLUTE)
                const replaceFrom = namedFrom(prefixes, at / STRIDE, start)
                output += text.substring(last, replaceFrom) + namer.name(sheetTextOf(text, prefixes, at / STRIDE), absolute, (flags & ROW_ABSOLUTE) === 0, (flags & BOTH_ABSOLUTE) !== BOTH_ABSOLUTE)
                last = references[at + 2]
                changed = true
                continue
            }
            if (singleCellGrows && namer === undefined && kind === KIND_CELL) {
                const through = plan.countThrough(row)
                const grown = row + cumulative[through]
                if (through > plan.countBefore(row) && grown !== moved) {
                    const column = references[at + 3]
                    const firstText = moved === row ? text.substring(start, references[at + 2]) : formatReference(kind, column, moved, flags)
                    output += text.substring(last, start) + (grown > MAX_ROW || moved > MAX_ROW ? REF_ERROR : `${firstText}:${formatReference(kind, column, grown, flags)}`)
                    last = references[at + 2]
                    changed = true
                    continue
                }
            }
            if (moved === row) continue
            output += text.substring(last, start) + (moved > MAX_ROW ? REF_ERROR : formatReference(kind, references[at + 3], moved, flags))
            last = references[at + 2]
            changed = true
            continue
        }
        const firstEnd = references[at + 2]
        const firstColumn = references[at + 3]
        const firstRow = references[at + 4]
        const firstReferenceIndex = at / STRIDE
        at += STRIDE
        const joiner = text.substring(firstEnd, references[at + 1])
        const end = references[at + 2]
        const secondRow = references[at + 4]
        const low = firstRow <= secondRow ? firstRow : secondRow
        const high = firstRow <= secondRow ? secondRow : firstRow
        let through = plan.countThrough(high)
        if (insidePoint >= 0 && through > 0 && insidePoint === through - 1 && plan.rows[insidePoint] === high) through--
        const newLow = low + cumulative[plan.countBefore(low)]
        const newHigh = high === MAX_ROW ? high : high + cumulative[through]
        if (namer !== undefined) {
            const other = namer.high
            let otherThrough = other.countThrough(high)
            if (insidePoint >= 0 && otherThrough > 0 && insidePoint === otherThrough - 1 && other.rows[insidePoint] === high) otherThrough--
            const otherLow = low + other.cumulative[other.countBefore(low)]
            const otherHigh = high === MAX_ROW ? high : high + other.cumulative[otherThrough]
            if (otherLow !== newLow || otherHigh !== newHigh) {
                const secondFlags = references[at + 5]
                const absolute = formatReference(kind, firstColumn, firstRow, flags | COLUMN_ABSOLUTE | ROW_ABSOLUTE) + ':' +
                    formatReference(kind, references[at + 3], secondRow, secondFlags | COLUMN_ABSOLUTE | ROW_ABSOLUTE)
                const relative = (flags & ROW_ABSOLUTE) === 0 || (secondFlags & ROW_ABSOLUTE) === 0
                const replaceFrom = namedFrom(prefixes, firstReferenceIndex, start)
                output += text.substring(last, replaceFrom) + namer.name(sheetTextOf(text, prefixes, firstReferenceIndex), absolute, relative, (flags & BOTH_ABSOLUTE) !== BOTH_ABSOLUTE || (secondFlags & BOTH_ABSOLUTE) !== BOTH_ABSOLUTE)
                last = end
                changed = true
                continue
            }
        }
        if (newLow === low && newHigh === high) continue
        let replacement: string
        if (newLow > MAX_ROW || newHigh > MAX_ROW) {
            replacement = REF_ERROR
        } else {
            const newFirst = firstRow <= secondRow ? newLow : newHigh
            const newSecond = firstRow <= secondRow ? newHigh : newLow
            const firstText = newFirst === firstRow ? text.substring(start, firstEnd) : formatReference(kind, firstColumn, newFirst, flags)
            const secondText = newSecond === secondRow ? text.substring(references[at + 1], end) : formatReference(kind, references[at + 3], newSecond, references[at + 5])
            replacement = firstText + joiner + secondText
        }
        output += text.substring(last, start) + replacement
        last = end
        changed = true
    }
    if (!changed) return text
    const result = output + text.substring(last)
    if (result.length > MAX_FORMULA_CHARS) plan.formulaTooLong = true
    return ownText(result)
}

function namedFrom(prefixes: Int32Array, reference: number, start: number): number {
    return (prefixes[reference * PREFIX_STRIDE + 2] & PREFIX_PRESENT) === 0 ? start : prefixes[reference * PREFIX_STRIDE]
}

function sheetTextOf(text: string, prefixes: Int32Array, reference: number): string | undefined {
    if ((prefixes[reference * PREFIX_STRIDE + 2] & PREFIX_PRESENT) === 0) return undefined
    return text.substring(prefixes[reference * PREFIX_STRIDE], prefixes[reference * PREFIX_STRIDE + 1])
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
