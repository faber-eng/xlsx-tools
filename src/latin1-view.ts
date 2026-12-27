import type { SingleByteEncoding } from './legacy-decoders'

/** The code points of the bytes 0x80 to 0x9F in windows-1252, as the WHATWG index gives them. */
export const WINDOWS_1252_HIGH: readonly number[] = [
    0x20ac, 0x0081, 0x201a, 0x0192, 0x201e, 0x2026, 0x2020, 0x2021, 0x02c6, 0x2030, 0x0160, 0x2039, 0x0152, 0x008d, 0x017d, 0x008f,
    0x0090, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x02dc, 0x2122, 0x0161, 0x203a, 0x0153, 0x009d, 0x017e, 0x0178
]

export type EightBitEncoding = 'utf8' | SingleByteEncoding

const highHalves = new Map<string, string[]>()

function highHalf(encoding: SingleByteEncoding): string[] {
    let half = highHalves.get(encoding)
    if (half === undefined) {
        // Loaded at the first use, because the writer needs this file but not the tables.
        const { singleByteTable } = require('./legacy-decoders') as typeof import('./legacy-decoders')
        const table = singleByteTable(encoding)
        half = new Array<string>(128)
        for (let index = 0; index < 128; index++) half[index] = String.fromCharCode(table[index])
        highHalves.set(encoding, half)
    }
    return half
}

function hasHighControl(view: string): boolean {
    const length = view.length
    for (let index = 0; index < length; index++) {
        const code = view.charCodeAt(index)
        if (code >= 0x80 && code <= 0x9f) return true
    }
    return false
}

const highByte = /[\u0080-\uffff]/

function hasHighByte(view: string): boolean {
    return highByte.test(view)
}

/** Turns a latin1 view of bytes (one character for each byte) into the text that the bytes mean. */
export function decodeLatin1View(view: string, encoding: EightBitEncoding): string {
    if (encoding === 'utf8') {
        if (!hasHighByte(view)) return view
        return Buffer.from(view, 'latin1').toString('utf8')
    }
    if (encoding === 'windows-1252') {
        if (!hasHighControl(view)) return view
        let result = ''
        let last = 0
        const length = view.length
        for (let index = 0; index < length; index++) {
            const code = view.charCodeAt(index)
            if (code >= 0x80 && code <= 0x9f) {
                result += view.substring(last, index) + String.fromCharCode(WINDOWS_1252_HIGH[code - 0x80])
                last = index + 1
            }
        }
        return result + view.substring(last)
    }
    if (!hasHighByte(view)) return view
    const half = highHalf(encoding)
    let result = ''
    let last = 0
    const length = view.length
    for (let index = 0; index < length; index++) {
        const code = view.charCodeAt(index)
        if (code >= 0x80) {
            result += view.substring(last, index) + half[code - 0x80]
            last = index + 1
        }
    }
    return result + view.substring(last)
}
