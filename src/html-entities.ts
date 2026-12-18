import { inflateRawSync } from 'zlib'

let table: ReadonlyMap<string, string> | undefined

/**
 * The WHATWG named character references, loaded on first use. A key is a name as the standard writes it: with its semicolon,
 * and for the 106 legacy names also without it. The table is the only source of references, so no reference expands to another reference.
 */
export function htmlNamedReferences(): ReadonlyMap<string, string> {
    if (table === undefined) {
        const encoded = (require('./html-entity-table') as typeof import('./html-entity-table')).HTML_ENTITIES_DEFLATED_BASE64
        const lines = inflateRawSync(Buffer.from(encoded, 'base64')).toString('utf8').split('\n')
        const map = new Map<string, string>()
        for (let index = 0; index < lines.length; index++) {
            const line = lines[index]
            const equals = line.indexOf('=')
            const codePoints = line.substring(equals + 1).split(',')
            let text = ''
            for (let part = 0; part < codePoints.length; part++) text += String.fromCodePoint(parseInt(codePoints[part], 10))
            map.set(line.substring(0, equals), text)
        }
        table = map
    }
    return table
}
