const invalidXmlCharacters = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g

const invalidXmlCharacter = new RegExp(invalidXmlCharacters.source)

export function hasInvalidXmlCharacter(text: string): boolean {
    return invalidXmlCharacter.test(text)
}

const xmlEntities: Record<string, string> = {
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;'
}

const charactersToChange = /[&<>"\u0000-\u0008\u000B\u000C\u000E-\u001F\uD800-\uDFFF\uFFFE\uFFFF]/

export function escapeXml(text: string): string {
    if (!charactersToChange.test(text)) return text
    return text.replace(invalidXmlCharacters, '').replace(/[&<>"]/g, character => xmlEntities[character])
}

const formStart = '_(?=x[0-9A-Fa-f]{4}_)'
const formStarts = new RegExp(formStart, 'g')
const charactersToChangeForExcel = new RegExp(`${charactersToChange.source}|${formStart}`)

/** Keeps each `_xHHHH_` of the text as text in a place where Excel decodes that form as a character. */
export function escapeForms(text: string): string {
    return text.replace(formStarts, '_x005F_')
}

/** `escapeXml` for the places where Excel decodes `_xHHHH_`. */
export function escapeExcelText(text: string): string {
    if (!charactersToChangeForExcel.test(text)) return text
    // The removal of a character that XML cannot hold can make a form, so the forms come last.
    return escapeForms(escapeXml(text))
}

/** The list is fixed, because `trim()` and the Go port do not have the same white space. */
function isSpace(code: number): boolean {
    if (code < 0x85) return code <= 0x20
    return code === 0x85 || code === 0xA0 || code === 0x1680 || (code >= 0x2000 && code <= 0x200A) || code === 0x2028 || code === 0x2029
        || code === 0x202F || code === 0x205F || code === 0x3000 || code === 0xFEFF
}

/**
 * Tells if the `<t>` of a cell needs `xml:space="preserve"`. As in the files of Excel, a line break inside the text does not need it.
 * Give the text after the escape, because the escape removes characters, and then a space can be at the edge.
 */
export function needsSpaceAttribute(escaped: string): boolean {
    const length = escaped.length
    return length === 0 || isSpace(escaped.charCodeAt(0)) || isSpace(escaped.charCodeAt(length - 1))
}

export function columnName(columnIndex: number): string {
    let name = ''
    let remaining = columnIndex + 1
    while (remaining > 0) {
        const letterIndex = (remaining - 1) % 26
        name = String.fromCharCode(65 + letterIndex) + name
        remaining = Math.floor((remaining - 1) / 26)
    }
    return name
}

export function cellReference(rowIndex: number, columnIndex: number): string {
    return `${columnName(columnIndex)}${rowIndex + 1}`
}
