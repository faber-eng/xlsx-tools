import type { RunProperties } from './rich-text'
import { BorderStyle, CellStyle } from './style-registry'

const namedColors: Record<string, string> = {
    red: 'FF0000',
    green: '00FF00',
    blue: '0000FF',
    yellow: 'FFFF00',
    black: '000000',
    white: 'FFFFFF',
    gray: '808080',
    grey: '808080',
    orange: 'FFA500',
    purple: '800080',
    pink: 'FFC0CB',
    brown: 'A52A2A',
    cyan: '00FFFF',
    magenta: 'FF00FF'
}

const MAX_FONT_SIZE = 409
const borderStyles: BorderStyle[] = ['thin', 'medium', 'thick', 'none']

function toHexByte(channel: string): string | undefined {
    const trimmed = channel.trim()
    const value = trimmed.endsWith('%') ? parseFloat(trimmed) * 2.55 : parseFloat(trimmed)
    if (Number.isNaN(value)) return undefined
    return Math.round(Math.min(255, Math.max(0, value))).toString(16).padStart(2, '0').toUpperCase()
}

function parseRgbFunction(color: string): string | undefined {
    const match = /^rgba?\((.*)\)$/i.exec(color)
    if (!match) return undefined
    const channels = match[1].split(/[\s,/]+/).filter(Boolean)
    if (channels.length < 3) return undefined
    const alpha = channels[3]
    const fullyTransparent = alpha !== undefined && parseFloat(alpha) === 0
    if (fullyTransparent) return undefined
    let hex = ''
    for (let index = 0; index < 3; index++) {
        const byte = toHexByte(channels[index])
        if (byte === undefined) return undefined
        hex += byte
    }
    return hex
}

function parseKnownColor(token: string): string | undefined {
    const color = token.trim()
    if (/^#([0-9a-f]{3}|[0-9a-f]{6})$/i.test(color)) {
        const hex = color.slice(1)
        return (hex.length === 3 ? hex.split('').map(digit => digit + digit).join('') : hex).toUpperCase()
    }
    return parseRgbFunction(color) ?? namedColors[color.toLowerCase()]
}

export function parseColor(value: string): string | undefined {
    for (const token of splitCssValue(value)) {
        const color = parseKnownColor(token)
        if (color) return color
    }
    return undefined
}

function splitCssValue(value: string): string[] {
    const tokens: string[] = []
    let current = ''
    let depth = 0
    for (const character of value) {
        if (character === '(') depth++
        if (character === ')') depth = Math.max(0, depth - 1)
        if (/\s/.test(character) && depth === 0) {
            if (current) tokens.push(current)
            current = ''
        } else {
            current += character
        }
    }
    if (current) tokens.push(current)
    return tokens
}

function borderStyleFromWidth(token: string): BorderStyle | undefined {
    const pixels = parseInt(token)
    if (Number.isNaN(pixels)) return undefined
    if (pixels <= 0) return 'none'
    if (pixels <= 1) return 'thin'
    if (pixels <= 3) return 'medium'
    return 'thick'
}

function parseBorderStyleKeyword(token: string): BorderStyle | undefined {
    const keyword = token.toLowerCase()
    if ((borderStyles as string[]).includes(keyword)) return keyword as BorderStyle
    if (keyword === 'hidden') return 'none'
    if (keyword === 'solid') return 'thin'
    return undefined
}

function applyBorderShorthand(styles: CellStyle, value: string): void {
    let widthStyle: BorderStyle | undefined
    let keywordStyle: BorderStyle | undefined
    for (const token of splitCssValue(value)) {
        const color = parseKnownColor(token)
        if (color) {
            styles.borderColor = color
            continue
        }
        if (/^\d/.test(token)) {
            widthStyle = borderStyleFromWidth(token) ?? widthStyle
            continue
        }
        keywordStyle = parseBorderStyleKeyword(token) ?? keywordStyle
    }
    if (keywordStyle === 'none') styles.borderStyle = 'none'
    else if (widthStyle) styles.borderStyle = widthStyle
    else if (keywordStyle) styles.borderStyle = keywordStyle
}

function applyDeclaration(styles: CellStyle, property: string, value: string): void {
    switch (property) {
        case 'background-color':
        case 'background': {
            const color = parseColor(value)
            if (color) styles.backgroundColor = color
            break
        }
        case 'text-align':
            if (value === 'left' || value === 'center' || value === 'right') styles.textAlign = value
            break
        case 'font-size': {
            const fontSize = parseInt(value)
            if (fontSize > 0) styles.fontSize = Math.min(fontSize, MAX_FONT_SIZE)
            break
        }
        case 'font-weight':
            if (value === 'bold' || value === 'bolder' || parseInt(value) >= 600) styles.fontWeight = 'bold'
            else if (value === 'normal' || parseInt(value) < 600) styles.fontWeight = 'normal'
            break
        case 'color': {
            const color = parseColor(value)
            if (color) styles.color = color
            break
        }
        case 'border':
            applyBorderShorthand(styles, value)
            break
        case 'border-color': {
            const color = parseColor(value)
            if (color) styles.borderColor = color
            break
        }
        case 'border-style': {
            const borderStyle = parseBorderStyleKeyword(value)
            if (borderStyle) styles.borderStyle = borderStyle
            break
        }
        case 'white-space': {
            const keyword = value.toLowerCase()
            if (keyword === 'nowrap' || keyword === 'pre') styles.wrapText = false
            else if (keyword === 'normal' || keyword === 'pre-wrap' || keyword === 'pre-line' || keyword === 'break-spaces') styles.wrapText = true
            break
        }
        case 'text-decoration':
        case 'text-decoration-line': {
            const keyword = value.toLowerCase()
            if (/\bunderline\b/.test(keyword)) styles.underline = true
            else if (/\bnone\b/.test(keyword)) styles.underline = false
            break
        }
        case 'vertical-align': {
            const keyword = value.toLowerCase()
            if (keyword === 'top' || keyword === 'bottom') styles.verticalAlign = keyword
            else if (keyword === 'middle') styles.verticalAlign = 'center'
            break
        }
    }
}

function applyClass(styles: CellStyle, className: string): void {
    switch (className.toLowerCase()) {
        case 'text-left':
            styles.textAlign = 'left'
            break
        case 'text-center':
            styles.textAlign = 'center'
            break
        case 'text-right':
            styles.textAlign = 'right'
            break
        case 'font-bold':
        case 'bold':
            styles.fontWeight = 'bold'
            break
        case 'font-normal':
            styles.fontWeight = 'normal'
            break
        case 'border-none':
            styles.borderStyle = 'none'
            break
    }
}

export function parseCellStyle(styleAttribute: string | undefined, classAttribute: string | undefined): CellStyle | undefined {
    const styles: CellStyle = {}

    for (const declaration of (styleAttribute ?? '').split(';')) {
        const separator = declaration.indexOf(':')
        if (separator < 0) continue
        const property = declaration.slice(0, separator).trim().toLowerCase()
        const value = declaration.slice(separator + 1).replace(/!important/i, '').trim()
        if (property && value) applyDeclaration(styles, property, value)
    }

    for (const className of (classAttribute ?? '').split(/\s+/)) {
        if (className) applyClass(styles, className)
    }

    return Object.keys(styles).length > 0 ? styles : undefined
}

/** The settings of the `style` attribute of an inline tag in a cell. A value that a run cannot have is ignored. */
export function parseRunStyle(styleAttribute: string): RunProperties {
    const properties: RunProperties = {}
    for (const declaration of styleAttribute.split(';')) {
        const separator = declaration.indexOf(':')
        if (separator < 0) continue
        const property = declaration.slice(0, separator).trim().toLowerCase()
        const value = declaration.slice(separator + 1).replace(/!important/i, '').trim().toLowerCase()
        switch (property) {
            case 'color': {
                const color = parseColor(value)
                if (color) properties.color = color
                break
            }
            case 'font-weight':
                if (value === 'bold' || value === 'bolder' || parseInt(value) >= 600) properties.bold = true
                else if (value === 'normal' || parseInt(value) < 600) properties.bold = false
                break
            case 'font-style':
                if (value === 'italic' || value === 'oblique') properties.italic = true
                else if (value === 'normal') properties.italic = false
                break
            case 'text-decoration':
            case 'text-decoration-line':
                if (/\bnone\b/.test(value)) {
                    properties.underline = false
                    properties.strike = false
                }
                if (/\bunderline\b/.test(value)) properties.underline = true
                if (/\bline-through\b/.test(value)) properties.strike = true
                break
            case 'font-size': {
                const fontSize = parseInt(value)
                if (fontSize >= 1 && fontSize <= MAX_FONT_SIZE) properties.fontSize = fontSize
                break
            }
        }
    }
    return properties
}
