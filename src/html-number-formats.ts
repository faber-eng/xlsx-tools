import { ownText } from './own-text'
import { isDateFormatName } from './spreadsheetml-index'

export const MAX_HTML_STYLE_CLASSES = 4096

export const NumberFormatKind = { None: 0, General: 1, Text: 2, Date: 3, Number: 4 } as const
export type NumberFormatKind = typeof NumberFormatKind[keyof typeof NumberFormatKind]

const PROPERTY_NAMES = ['mso-number-format', 'vnd.ms-excel.numberformat']

export function formatKindOf(code: string): NumberFormatKind {
    if (code === '@') return NumberFormatKind.Text
    if (code.toLowerCase() === 'general') return NumberFormatKind.General
    return isDateFormatName(code) ? NumberFormatKind.Date : NumberFormatKind.Number
}

function isHexDigit(code: number): boolean {
    return (code >= 48 && code <= 57) || ((code | 32) >= 97 && (code | 32) <= 102)
}

function unescapeCss(value: string): string {
    if (value.indexOf('\\') === -1) return value
    let result = ''
    const length = value.length
    let index = 0
    while (index < length) {
        const code = value.charCodeAt(index)
        if (code !== 92 || index + 1 >= length) {
            result += value[index]
            index++
            continue
        }
        const start = index + 1
        let end = start
        while (end < length && end - start < 6 && isHexDigit(value.charCodeAt(end))) end++
        if (end > start) {
            const point = parseInt(value.substring(start, end), 16)
            result += point === 0 || point > 0x10ffff || (point >= 0xd800 && point <= 0xdfff) ? '�' : String.fromCodePoint(point)
            index = end
            const next = value.charCodeAt(index)
            if (next === 32 || next === 9 || next === 10 || next === 13) index++
        } else {
            result += value[start]
            index = start + 1
        }
    }
    return result
}

function stripQuotes(value: string): string {
    if (value.length >= 2) {
        const first = value.charCodeAt(0)
        if ((first === 34 || first === 39) && value.charCodeAt(value.length - 1) === first) return value.substring(1, value.length - 1)
    }
    return value
}

function declaredKind(declarations: string): NumberFormatKind {
    let kind: NumberFormatKind = NumberFormatKind.None
    const length = declarations.length
    let start = 0
    while (start < length) {
        let end = start
        let quote = 0
        let colon = -1
        while (end < length) {
            const code = declarations.charCodeAt(end)
            if (quote !== 0) {
                if (code === 92) end++
                else if (code === quote) quote = 0
            } else if (code === 34 || code === 39) {
                quote = code
            } else if (code === 59) {
                break
            } else if (code === 58 && colon === -1) {
                colon = end
            }
            end++
        }
        if (colon !== -1) {
            const property = declarations.substring(start, colon).trim().toLowerCase()
            if (PROPERTY_NAMES.indexOf(property) !== -1) {
                kind = formatKindOf(unescapeCss(stripQuotes(declarations.substring(colon + 1, end).trim())))
            }
        }
        start = end + 1
    }
    return kind
}

/** The number format kind in the `style` attribute of a cell, or `None`. */
export function inlineFormatKind(styleAttribute: string): NumberFormatKind {
    return declaredKind(styleAttribute)
}

function stripCssNoise(css: string): string {
    let text = css
    if (text.indexOf('/*') !== -1) {
        let result = ''
        let position = 0
        for (;;) {
            const open = text.indexOf('/*', position)
            if (open === -1) break
            result += text.substring(position, open)
            const close = text.indexOf('*/', open + 2)
            if (close === -1) {
                position = text.length
                break
            }
            position = close + 2
        }
        text = result + text.substring(position)
    }
    return text.split('<!--').join(' ').split('-->').join(' ')
}

/** The number formats of the CSS classes of an HTML file. A format is a hint, so a limit that the file reaches is not an error. */
export class HtmlClassFormats {
    private readonly classes = new Map<string, NumberFormatKind>()
    private cellDefault: NumberFormatKind = NumberFormatKind.None
    private headerDefault: NumberFormatKind = NumberFormatKind.None

    addStyleText(css: string): void {
        const text = stripCssNoise(css)
        const length = text.length
        let position = 0
        while (position < length) {
            const open = text.indexOf('{', position)
            if (open === -1) break
            const close = text.indexOf('}', open + 1)
            const kind = declaredKind(text.substring(open + 1, close === -1 ? length : close))
            if (kind !== NumberFormatKind.None) this.addSelectors(text.substring(position, open), kind)
            position = close === -1 ? length : close + 1
        }
    }

    private addSelectors(selectors: string, kind: NumberFormatKind): void {
        const parts = selectors.split(',')
        for (let index = 0; index < parts.length; index++) {
            const selector = parts[index].trim()
            const lower = selector.toLowerCase()
            if (lower === 'td') {
                this.cellDefault = kind
            } else if (lower === 'th') {
                this.headerDefault = kind
            } else {
                const dot = selector.indexOf('.')
                if (dot === -1) continue
                const element = lower.substring(0, dot)
                const name = selector.substring(dot + 1)
                if ((element !== '' && element !== 'td' && element !== 'th') || name.length === 0 || /[\s.#:>+~[]/.test(name)) continue
                const key = `${element}.${name}`
                if (!this.classes.has(key) && this.classes.size >= MAX_HTML_STYLE_CLASSES) continue
                this.classes.set(ownText(key), kind)
            }
        }
    }

    kindOf(classAttribute: string | undefined, element: 'td' | 'th'): NumberFormatKind {
        if (classAttribute !== undefined && this.classes.size > 0) {
            const names = classAttribute.split(/\s+/)
            for (let index = names.length - 1; index >= 0; index--) {
                const name = names[index]
                if (name.length === 0) continue
                const specific = this.classes.get(`${element}.${name}`)
                if (specific !== undefined) return specific
                const generic = this.classes.get(`.${name}`)
                if (generic !== undefined) return generic
            }
        }
        return element === 'td' ? this.cellDefault : this.headerDefault
    }
}
