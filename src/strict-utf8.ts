import { XlsxReadError } from './xlsx-read-error'

const NOT_UTF8 = 'the part has bytes that are not UTF-8'
const BAD_CHARACTER = 'the part has a character that XML does not allow'
const XML_FORBIDDEN = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/

function incompleteTail(bytes: Uint8Array): number {
    const limit = Math.min(3, bytes.length)
    for (let back = 1; back <= limit; back++) {
        const byte = bytes[bytes.length - back]
        if ((byte & 0xc0) === 0x80) continue
        if (byte < 0xc2 || byte > 0xf4) return 0
        const needed = byte >= 0xf0 ? 4 : byte >= 0xe0 ? 3 : 2
        return needed > back ? back : 0
    }
    return 0
}

function firstInvalidOffset(bytes: Uint8Array): number {
    let position = 0
    const length = bytes.length
    while (position < length) {
        const lead = bytes[position]
        if (lead < 0x80) {
            position++
            continue
        }
        let size = 0
        let low = 0x80
        let high = 0xbf
        if (lead >= 0xc2 && lead <= 0xdf) size = 2
        else if (lead >= 0xe0 && lead <= 0xef) {
            size = 3
            if (lead === 0xe0) low = 0xa0
            else if (lead === 0xed) high = 0x9f
        } else if (lead >= 0xf0 && lead <= 0xf4) {
            size = 4
            if (lead === 0xf0) low = 0x90
            else if (lead === 0xf4) high = 0x8f
        } else return position
        if (position + size > length) return position
        const second = bytes[position + 1]
        if (second < low || second > high) return position
        for (let index = 2; index < size; index++) {
            const next = bytes[position + index]
            if (next < 0x80 || next > 0xbf) return position
        }
        position += size
    }
    return length
}

/**
 * Decodes the bytes of a template part. `write` and `end` return the text before the first problem. After a problem, `problem` holds the
 * error and the caller throws it once the scanner has seen that text, so the first problem in byte order wins. A BOM stays in the text.
 */
export class StrictUtf8Decoder {
    problem: XlsxReadError | undefined
    private readonly decoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true })
    private carry: Uint8Array = new Uint8Array(0)

    constructor(private readonly partName: string) {}

    write(chunk: Uint8Array): string {
        if (this.problem !== undefined) return ''
        let bytes = chunk
        if (this.carry.length > 0) {
            bytes = new Uint8Array(this.carry.length + chunk.length)
            bytes.set(this.carry, 0)
            bytes.set(chunk, this.carry.length)
        }
        const tail = incompleteTail(bytes)
        this.carry = tail > 0 ? Uint8Array.prototype.slice.call(bytes, bytes.length - tail) : new Uint8Array(0)
        return this.decode(tail > 0 ? bytes.subarray(0, bytes.length - tail) : bytes)
    }

    end(): string {
        if (this.problem === undefined && this.carry.length > 0) this.problem = this.error(NOT_UTF8)
        return ''
    }

    private decode(body: Uint8Array): string {
        let text: string
        let utf8Problem = false
        try {
            text = this.decoder.decode(body)
        } catch {
            utf8Problem = true
            const valid = body.subarray(0, firstInvalidOffset(body))
            text = new TextDecoder('utf-8', { ignoreBOM: true }).decode(valid)
        }
        const found = XML_FORBIDDEN.exec(text)
        if (found !== null) {
            this.problem = this.error(BAD_CHARACTER)
            return text.substring(0, found.index)
        }
        if (utf8Problem) this.problem = this.error(NOT_UTF8)
        return text
    }

    private error(message: string): XlsxReadError {
        return new XlsxReadError('BAD_XML', `${this.partName} is not valid XML: ${message}`)
    }

    throwIfProblem(): void {
        if (this.problem !== undefined) throw this.problem
    }
}
