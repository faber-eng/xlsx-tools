import * as assert from 'node:assert/strict'
import { strFromU8, unzipSync } from 'fflate'

const NAME = /^[A-Za-z_\u0080-\uffff][A-Za-z0-9_.\-\u0080-\uffff]*(?::[A-Za-z_\u0080-\uffff][A-Za-z0-9_.\-\u0080-\uffff]*)?$/

/** A strict check of one XML text: names, end tags that name the open element, one root, no attribute twice in one element, and only white space, comments and processing instructions outside it. */
export function strictXmlProblem(text: string): string | undefined {
    const stack: string[] = []
    const scopes: string[][] = []
    let roots = 0
    let position = text.charCodeAt(0) === 0xfeff ? 1 : 0
    while (position < text.length) {
        const open = text.indexOf('<', position)
        const content = text.substring(position, open === -1 ? text.length : open)
        if (stack.length === 0 && content.trim() !== '') return 'text outside the root'
        if (open === -1) break
        if (text.startsWith('<!--', open)) {
            const end = text.indexOf('-->', open + 4)
            if (end === -1) return 'comment not closed'
            position = end + 3
        } else if (text.startsWith('<![CDATA[', open)) {
            if (stack.length === 0) return 'CDATA outside the root'
            const end = text.indexOf(']]>', open)
            if (end === -1) return 'CDATA not closed'
            position = end + 3
        } else if (text.startsWith('<?', open)) {
            const end = text.indexOf('?>', open)
            if (end === -1) return 'processing instruction not closed'
            position = end + 2
        } else if (text.startsWith('</', open)) {
            const end = text.indexOf('>', open)
            if (end === -1) return 'end tag not closed'
            const name = text.substring(open + 2, end).trim()
            if (stack.length === 0 || stack.pop() !== name) return `end tag </${name}> does not name the open element`
            scopes.pop()
            position = end + 1
        } else {
            const end = endOfStartTag(text, open + 1)
            if (end === -1) return 'start tag not closed'
            const inner = text.substring(open + 1, end - 1)
            const selfClosing = inner.endsWith('/')
            const body = selfClosing ? inner.substring(0, inner.length - 1) : inner
            const match = /^([^\s]*)((?:\s+[^\s=]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*$/.exec(body)
            if (match === null) return `start tag <${body}> is not valid`
            if (!NAME.test(match[1])) return `element name ${match[1]} is not valid`
            const names = new Set<string>()
            const declared: string[] = []
            for (const attribute of match[2].matchAll(/\s+([^\s=]+)\s*=/g)) {
                if (!NAME.test(attribute[1])) return `attribute name ${attribute[1]} is not valid`
                if (names.has(attribute[1])) return `attribute ${attribute[1]} is twice in one element`
                names.add(attribute[1])
                if (attribute[1].startsWith('xmlns:')) declared.push(attribute[1].substring(6))
            }
            const bound = (prefix: string): boolean => prefix === 'xml' || declared.includes(prefix) || scopes.some(scope => scope.includes(prefix))
            const used = [match[1], ...[...names].filter(name => name !== 'xmlns' && !name.startsWith('xmlns:'))]
            for (const name of used) {
                const colon = name.indexOf(':')
                if (colon !== -1 && !bound(name.substring(0, colon))) return `the prefix of ${name} is not bound`
            }
            if (!selfClosing) scopes.push(declared)
            if (stack.length === 0 && ++roots > 1) return 'more than one root'
            if (!selfClosing) stack.push(match[1])
            position = end
        }
    }
    if (stack.length > 0) return 'elements not closed'
    if (roots !== 1) return 'no root'
    return undefined
}

function endOfStartTag(text: string, from: number): number {
    let quote = ''
    for (let index = from; index < text.length; index++) {
        const character = text[index]
        if (quote !== '') {
            if (character === quote) quote = ''
        } else if (character === '"' || character === "'") {
            quote = character
        } else if (character === '>') {
            return index + 1
        }
    }
    return -1
}

const FORBIDDEN_XML_CHARACTER = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/

/** Rule f: the bytes of an output part are valid UTF-8, and the text has no character that XML 1.0 does not allow. */
export function utf8Problem(content: Uint8Array): string | undefined {
    let text: string
    try {
        text = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(content)
    } catch {
        return 'bytes that are not UTF-8'
    }
    const found = FORBIDDEN_XML_CHARACTER.exec(text)
    return found === null ? undefined : `the character U+${found[0].charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')} that XML does not allow`
}

/** Checks each XML part of a package with the strict check. */
export function assertPackageStrict(output: Uint8Array): void {
    const files = unzipSync(output)
    for (const name of Object.keys(files)) {
        if (!/\.(xml|rels)$/.test(name)) continue
        assert.equal(utf8Problem(files[name]), undefined, `${name} has a problem with its characters`)
        assert.equal(strictXmlProblem(strFromU8(files[name])), undefined, `${name} is not well formed`)
    }
}
