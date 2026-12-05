const invalidXmlCharacters = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g

const xmlEntities: Record<string, string> = {
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;'
}

export function escapeXml(text: string): string {
    return text.replace(invalidXmlCharacters, '').replace(/[&<>"]/g, character => xmlEntities[character])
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
