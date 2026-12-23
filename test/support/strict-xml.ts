import * as assert from 'node:assert/strict'
import { strFromU8, unzipSync } from 'fflate'

const START = 'A-Za-z_\\u{C0}-\\u{D6}\\u{D8}-\\u{F6}\\u{F8}-\\u{2FF}\\u{370}-\\u{37D}\\u{37F}-\\u{1FFF}\\u{200C}-\\u{200D}\\u{2070}-\\u{218F}\\u{2C00}-\\u{2FEF}\\u{3001}-\\u{D7FF}\\u{F900}-\\u{FDCF}\\u{FDF0}-\\u{FFFD}\\u{10000}-\\u{EFFFF}'
const CHAR = `${START}0-9.\\-\\u{B7}\\u{300}-\\u{36F}\\u{203F}-\\u{2040}`
const NCNAME = `[${START}][${CHAR}]*`
const NAME = new RegExp(`^${NCNAME}(?::${NCNAME})?$`, 'u')
const PI_TARGET = new RegExp(`^${NCNAME}$`, 'u')
const XML_NAMESPACE = 'http://www.w3.org/XML/1998/namespace'
const XMLNS_NAMESPACE = 'http://www.w3.org/2000/xmlns/'
const DECLARATION = /^<\?xml[ \t\r\n]+version[ \t\r\n]*=[ \t\r\n]*("1\.[0-9]+"|'1\.[0-9]+')([ \t\r\n]+encoding[ \t\r\n]*=[ \t\r\n]*("[A-Za-z][A-Za-z0-9._-]*"|'[A-Za-z][A-Za-z0-9._-]*'))?([ \t\r\n]+standalone[ \t\r\n]*=[ \t\r\n]*("(yes|no)"|'(yes|no)'))?[ \t\r\n]*\?>$/

function isXmlCharacter(code: number): boolean {
    return code === 9 || code === 10 || code === 13 || (code >= 0x20 && code <= 0xd7ff) || (code >= 0xe000 && code <= 0xfffd) || (code >= 0x10000 && code <= 0x10ffff)
}

/** Decodes the references of a text, or returns undefined when one is not valid XML. */
export function decodeReferences(text: string): string | undefined {
    const named: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }
    let failed = false
    const result = text.replace(/&([^;&]*)(;?)/g, (_whole, body: string, semicolon: string) => {
        if (semicolon === '') {
            failed = true
            return ''
        }
        if (body in named) return named[body]
        const number = /^#x([0-9a-fA-F]+)$/.exec(body) ?? /^#([0-9]+)$/.exec(body)
        const code = number === null ? NaN : parseInt(number[1], body.startsWith('#x') ? 16 : 10)
        if (!isXmlCharacter(code)) {
            failed = true
            return ''
        }
        return String.fromCodePoint(code)
    })
    return failed ? undefined : result
}

/** A strict check of one XML text: names, end tags that name the open element, one root, no attribute twice in one element, and only white space, comments and processing instructions outside it. */
export function strictXmlProblem(text: string): string | undefined {
    const stack: string[] = []
    const scopes: Map<string, string>[] = []
    let roots = 0
    let position = text.charCodeAt(0) === 0xfeff ? 1 : 0
    while (position < text.length) {
        const open = text.indexOf('<', position)
        const content = text.substring(position, open === -1 ? text.length : open)
        if (stack.length === 0 && content.trim() !== '') return 'text outside the root'
        if (content.includes(']]>')) return 'text has ]]>'
        if (decodeReferences(content) === undefined) return 'text has a reference that is not valid'
        if (open === -1) break
        if (text.startsWith('<!--', open)) {
            const end = text.indexOf('-->', open + 4)
            if (end === -1) return 'comment not closed'
            const comment = text.substring(open + 4, end)
            if (comment.includes('--') || comment.endsWith('-')) return 'comment has two hyphens together'
            position = end + 3
        } else if (text.startsWith('<![CDATA[', open)) {
            if (stack.length === 0) return 'CDATA outside the root'
            const end = text.indexOf(']]>', open)
            if (end === -1) return 'CDATA not closed'
            position = end + 3
        } else if (text.startsWith('<?', open)) {
            const end = text.indexOf('?>', open)
            if (end === -1) return 'processing instruction not closed'
            const instruction = text.substring(open, end + 2)
            const target = /^<\?([^ \t\r\n?]*)/.exec(instruction)?.[1] ?? ''
            if (!PI_TARGET.test(target)) return `processing instruction target ${target} is not valid`
            if (target.toLowerCase() === 'xml') {
                const start = text.charCodeAt(0) === 0xfeff ? 1 : 0
                if (target !== 'xml' || open !== start) return 'XML declaration not at the start'
                const declaration = DECLARATION.exec(instruction)
                if (declaration === null) return 'XML declaration not valid'
                if (declaration[3] !== undefined && declaration[3].slice(1, -1).toLowerCase() !== 'utf-8') return 'XML declaration names an encoding that is not UTF-8'
            }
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
            const match = /^([^ \t\r\n]*)((?:[ \t\r\n]+[^ \t\r\n=]+[ \t\r\n]*=[ \t\r\n]*(?:"[^"]*"|'[^']*'))*)[ \t\r\n]*$/.exec(body)
            if (match === null) return `start tag <${body}> is not valid`
            if (!NAME.test(match[1])) return `element name ${match[1]} is not valid`
            const names = new Set<string>()
            const declared = new Map<string, string>()
            for (const attribute of match[2].matchAll(/[ \t\r\n]+([^ \t\r\n=]+)[ \t\r\n]*=[ \t\r\n]*(?:"([^"]*)"|'([^']*)')/g)) {
                const name = attribute[1]
                const raw = attribute[2] ?? attribute[3]
                if (!NAME.test(name)) return `attribute name ${name} is not valid`
                if (names.has(name)) return `attribute ${name} is twice in one element`
                names.add(name)
                if (raw.includes('<')) return `attribute ${name} has <`
                const value = decodeReferences(raw)
                if (value === undefined) return `attribute ${name} has a reference that is not valid`
                if (name === 'xmlns' || name.startsWith('xmlns:')) {
                    const prefix = name === 'xmlns' ? '' : name.substring(6)
                    const valid = prefix === 'xml'
                        ? value === XML_NAMESPACE
                        : prefix !== 'xmlns' && value !== XML_NAMESPACE && value !== XMLNS_NAMESPACE && (value !== '' || prefix === '')
                    if (!valid) return `namespace declaration ${name} is not valid`
                    declared.set(prefix, value)
                }
            }
            const uriOf = (prefix: string): string | undefined => {
                if (prefix === 'xml') return XML_NAMESPACE
                if (declared.has(prefix)) return declared.get(prefix)
                for (let index = scopes.length - 1; index >= 0; index--) {
                    if (scopes[index].has(prefix)) return scopes[index].get(prefix)
                }
                return undefined
            }
            const expanded = new Set<string>()
            const used = [match[1], ...[...names].filter(name => name !== 'xmlns' && !name.startsWith('xmlns:'))]
            for (let index = 0; index < used.length; index++) {
                const name = used[index]
                const colon = name.indexOf(':')
                if (colon === -1) continue
                const uri = uriOf(name.substring(0, colon))
                if (uri === undefined || uri === '') return `the prefix of ${name} is not bound`
                if (index === 0) continue
                const key = `${uri} ${name.substring(colon + 1)}`
                if (expanded.has(key)) return `attribute ${name} has the same expanded name as another attribute`
                expanded.add(key)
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
