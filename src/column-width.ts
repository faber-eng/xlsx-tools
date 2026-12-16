import { WIDE_RANGES } from './east-asian-width'
import { DEFAULT_FONT_SIZE, EXCEL_MAX_NUMBER_FORMAT_LENGTH } from './style-registry'

const FIRST_WIDE_CODE_POINT = 0x1100
const GENERAL_MAX_CHARACTERS = 11
const MAX_CACHED_FORMATS = 1024
const MAX_SECTIONS = 3
const WIDE_RANGE_COUNT = WIDE_RANGES.length / 2

function isWide(codePoint: number): boolean {
    let low = 0
    let high = WIDE_RANGE_COUNT - 1
    while (low <= high) {
        const middle = (low + high) >> 1
        if (codePoint < WIDE_RANGES[middle * 2]) high = middle - 1
        else if (codePoint > WIDE_RANGES[middle * 2 + 1]) low = middle + 1
        else return true
    }
    return false
}

export function displayWidth(text: string): number {
    let longest = 0
    let line = 0
    for (let index = 0; index < text.length; index++) {
        let codePoint = text.charCodeAt(index)
        if (codePoint < FIRST_WIDE_CODE_POINT) {
            if (codePoint === 10) {
                if (line > longest) longest = line
                line = 0
            } else if (codePoint !== 13) {
                line++
            }
            continue
        }
        if (codePoint >= 0xd800 && codePoint <= 0xdbff && index + 1 < text.length) {
            const next = text.charCodeAt(index + 1)
            if (next >= 0xdc00 && next <= 0xdfff) {
                codePoint = 0x10000 + ((codePoint - 0xd800) << 10) + (next - 0xdc00)
                index++
            }
        }
        line += isWide(codePoint) ? 2 : 1
    }
    return line > longest ? line : longest
}

interface NumberSection {
    isDate: boolean
    isGeneral: boolean
    isScientific: boolean
    fixedLength: number
    minimumIntegerDigits: number
    decimals: number
    hasGrouping: boolean
    percents: number
    scale: number
}

const formatCache = new Map<string, NumberSection[]>()

function isDateLetter(character: string): boolean {
    return character === 'y' || character === 'm' || character === 'd' || character === 'h' || character === 's'
}

function runLength(format: string, start: number, character: string): number {
    let end = start + 1
    while (end < format.length && format[end].toLowerCase() === character) end++
    return end - start
}

function dateRunWidth(letter: string, run: number): number {
    if (letter === 'y') return run <= 2 ? 2 : 4
    if (letter === 'm') return run >= 5 ? 1 : run === 4 ? 9 : run === 3 ? 3 : 2
    if (letter === 'd') return run >= 4 ? 9 : run === 3 ? 3 : 2
    return 2
}

function isElapsedTimeLetter(character: string | undefined): boolean {
    return character === 'h' || character === 'H' || character === 'm' || character === 'M' || character === 's' || character === 'S'
}

function parseSection(format: string, start: number, end: number): NumberSection {
    const section: NumberSection = {
        isDate: false, isGeneral: false, isScientific: false, fixedLength: 0,
        minimumIntegerDigits: 0, decimals: 0, hasGrouping: false, percents: 0, scale: 0
    }
    let afterPoint = false
    let digitPlaceholders = 0
    let points = 0
    let dateLength = 0
    let literalLength = 0
    let index = start
    while (index < end) {
        const character = format[index]
        const lower = character.toLowerCase()
        if (character === '"') {
            let close = format.indexOf('"', index + 1)
            if (close < 0 || close >= end) close = end
            literalLength += displayWidth(format.slice(index + 1, close))
            index = close + 1
        } else if (character === '\\' || character === '_') {
            literalLength++
            index += 2
        } else if (character === '*') {
            index += 2
        } else if (character === '[') {
            let close = format.indexOf(']', index + 1)
            if (close < 0 || close >= end) close = end
            const first = format[index + 1]
            if (first === '$') {
                let symbolEnd = index + 2
                while (symbolEnd < close && format[symbolEnd] !== '-') symbolEnd++
                literalLength += displayWidth(format.slice(index + 2, symbolEnd))
            } else if (isElapsedTimeLetter(first)) {
                section.isDate = true
                dateLength += close - index - 1
            }
            index = close + 1
        } else if (lower === 'g' && format.slice(index, index + 7).toLowerCase() === 'general') {
            section.isGeneral = true
            index += 7
        } else if (character === '@') {
            section.isGeneral = true
            index++
        } else if (lower === 'e' && (format[index + 1] === '+' || format[index + 1] === '-')) {
            section.isScientific = true
            index += 2
        } else if (lower === 'a' && format.slice(index, index + 5).toLowerCase() === 'am/pm') {
            section.isDate = true
            dateLength += 2
            index += 5
        } else if (lower === 'a' && format.slice(index, index + 3).toLowerCase() === 'a/p') {
            section.isDate = true
            dateLength += 1
            index += 3
        } else if (isDateLetter(lower)) {
            const run = runLength(format, index, lower)
            section.isDate = true
            dateLength += dateRunWidth(lower, run)
            index += run
        } else if (character === '0' || character === '#' || character === '?') {
            if (afterPoint) {
                section.decimals++
            } else {
                digitPlaceholders++
                if (character !== '#') section.minimumIntegerDigits++
            }
            index++
        } else if (character === '.') {
            afterPoint = true
            points++
            index++
        } else if (character === ',') {
            if (digitPlaceholders > 0 && !afterPoint) {
                const next = format[index + 1]
                if (next === '0' || next === '#' || next === '?') section.hasGrouping = true
                else section.scale++
            } else {
                literalLength++
            }
            index++
        } else if (character === '%') {
            section.percents++
            literalLength++
            index++
        } else {
            literalLength++
            index++
        }
    }
    if (section.isDate) section.fixedLength = dateLength + literalLength + section.decimals + points
    else section.fixedLength = literalLength
    return section
}

function parseFormat(format: string): NumberSection[] {
    const sections: NumberSection[] = []
    let start = 0
    let index = 0
    while (index <= format.length && sections.length < MAX_SECTIONS) {
        const character = index < format.length ? format[index] : ';'
        if (character === '"') {
            const close = format.indexOf('"', index + 1)
            index = close < 0 ? format.length : close + 1
        } else if (character === '\\' || character === '_' || character === '*') {
            index = Math.min(index + 2, format.length)
        } else if (character === '[') {
            const close = format.indexOf(']', index + 1)
            index = close < 0 ? format.length : close + 1
        } else if (character === ';') {
            sections.push(parseSection(format, start, Math.min(index, format.length)))
            start = index + 1
            index++
        } else {
            index++
        }
    }
    return sections
}

function sectionsOf(format: string): NumberSection[] {
    let sections = formatCache.get(format)
    if (sections === undefined) {
        sections = parseFormat(format)
        if (formatCache.size >= MAX_CACHED_FORMATS) formatCache.clear()
        formatCache.set(format, sections)
    }
    return sections
}

function generalLength(value: number): number {
    return Math.min(String(value).length, GENERAL_MAX_CHARACTERS)
}

export function formattedNumberLength(value: number, format: string | undefined): number {
    if (format === undefined || format === '' || format.length > EXCEL_MAX_NUMBER_FORMAT_LENGTH || !Number.isFinite(value)) return generalLength(value)
    const sections = sectionsOf(format)
    if (sections.length === 0) return generalLength(value)
    let section = sections[0]
    let signLength = 0
    if (value < 0) {
        if (sections.length > 1) section = sections[1]
        else signLength = 1
    } else if (value === 0 && sections.length > 2) {
        section = sections[2]
    }
    if (section.isDate) return section.fixedLength
    if (section.isGeneral) return section.fixedLength + signLength + generalLength(value)

    let magnitude = Math.abs(value)
    for (let percent = 0; percent < section.percents; percent++) magnitude *= 100
    for (let scale = 0; scale < section.scale; scale++) magnitude /= 1000
    if (section.isScientific) {
        return section.fixedLength + signLength + 1 + (section.decimals > 0 ? section.decimals + 1 : 0) + 4
    }
    if (magnitude >= 1e21) return section.fixedLength + signLength + generalLength(value)
    const text = magnitude.toFixed(Math.min(section.decimals, 100))
    const point = text.indexOf('.')
    let integerDigits = point < 0 ? text.length : point
    if (integerDigits === 1 && text.charCodeAt(0) === 48 && section.minimumIntegerDigits === 0) integerDigits = 0
    if (integerDigits < section.minimumIntegerDigits) integerDigits = section.minimumIntegerDigits
    let length = section.fixedLength + signLength + integerDigits
    if (section.hasGrouping && integerDigits > 3) length += Math.floor((integerDigits - 1) / 3)
    if (section.decimals > 0) length += 1 + section.decimals
    return length
}

export function cellValueWidth(value: string | number | boolean | null, numberFormat: string | undefined, fontSize: number | undefined): number {
    if (value === null || value === '') return 0
    let length: number
    if (typeof value === 'string') length = displayWidth(value)
    else if (typeof value === 'number') length = formattedNumberLength(value, numberFormat)
    else length = value ? 4 : 5
    if (fontSize === undefined || fontSize === DEFAULT_FONT_SIZE) return length
    return Math.ceil(length * fontSize / DEFAULT_FONT_SIZE)
}
