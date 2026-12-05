const htmlEscapes: Record<string, string> = {
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&#39;'
}

/**
 * HTML that is safe to insert as it is. The `html` template function returns this type.
 */
export class HtmlFragment {
    constructor(readonly html: string) {}

    toString(): string {
        return this.html
    }
}

/**
 * Escapes a value for use as HTML text or as an attribute value.
 * `null`, `undefined`, `false` and an invalid `Date` give an empty string. A `Date` gives its ISO 8601 text.
 */
export function escapeHtml(value: unknown): string {
    if (value === null || value === undefined || value === false) return ''
    return escapeText(value instanceof Date ? dateText(value) : String(value))
}

function dateText(date: Date): string {
    return Number.isNaN(date.getTime()) ? '' : date.toISOString()
}

function escapeText(text: string): string {
    return text.replace(/[&<>"']/g, character => htmlEscapes[character])
}

function appendValue(output: string, value: unknown): string {
    if (value instanceof HtmlFragment) return output + value.html
    if (Array.isArray(value)) {
        for (const item of value) output = appendValue(output, item)
        return output
    }
    return output + escapeHtml(value)
}

/**
 * A template function that escapes each value. Use it to make table rows from database data.
 * A value that is an `HtmlFragment`, or an array of them, goes in without escaping.
 *
 * @example
 * let rowsHtml = ''
 * for (const order of page) {
 *     rowsHtml += html`<tr><td>${order.customer}</td><td>${order.amount}</td></tr>`
 * }
 * await writer.writeChunk(rowsHtml)
 */
export function html(strings: TemplateStringsArray, ...values: unknown[]): HtmlFragment {
    let output = strings[0]
    for (let index = 0; index < values.length; index++) {
        output = appendValue(output, values[index]) + strings[index + 1]
    }
    return new HtmlFragment(output)
}

export type HtmlInput = string | HtmlFragment
