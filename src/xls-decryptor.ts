import { REC_BOF, REC_BOUNDSHEET, REC_FILEPASS } from './biff-records'
import { READ_BLOCK_BYTES } from './random-access'
import type { XlsKeys } from './xls-encryption'

const BLOCK_BYTES = 1024
const HEADER_BYTES = 4
const PLAIN_POSITION_BYTES = 4

const REC_USREXCL = 0x0194
const REC_FILELOCK = 0x0195
const REC_INTERFACEHDR = 0x00e1
const REC_RRDINFO = 0x0196
const REC_RRDHEAD = 0x0138

/** `node:crypto` refuses `rc4` with OpenSSL 3. */
export class Rc4 {
    private readonly state = new Uint8Array(256)
    private i = 0
    private j = 0

    schedule(key: Uint8Array): void {
        const state = this.state
        for (let index = 0; index < 256; index++) state[index] = index
        for (let index = 0, j = 0, at = 0; index < 256; index++) {
            const value = state[index]
            j = (j + value + key[at]) & 255
            state[index] = state[j]
            state[j] = value
            if (++at === key.length) at = 0
        }
        this.i = 0
        this.j = 0
    }

    apply(data: Uint8Array, start: number, end: number): void {
        const state = this.state
        let i = this.i
        let j = this.j
        for (let at = start; at < end; at++) {
            i = (i + 1) & 255
            const first = state[i]
            j = (j + first) & 255
            const second = state[j]
            state[i] = second
            state[j] = first
            data[at] ^= state[(first + second) & 255]
        }
        this.i = i
        this.j = j
    }

    skip(count: number): void {
        const state = this.state
        let i = this.i
        let j = this.j
        for (let done = 0; done < count; done++) {
            i = (i + 1) & 255
            const first = state[i]
            j = (j + first) & 255
            state[i] = state[j]
            state[j] = first
        }
        this.i = i
        this.j = j
    }

    clear(): void {
        this.state.fill(0)
        this.i = 0
        this.j = 0
    }
}

function plainBytes(id: number, length: number): number {
    switch (id) {
        case REC_BOF:
        case REC_FILEPASS:
        case REC_USREXCL:
        case REC_FILELOCK:
        case REC_INTERFACEHDR:
        case REC_RRDINFO:
        case REC_RRDHEAD: return length
        case REC_BOUNDSHEET: return Math.min(PLAIN_POSITION_BYTES, length)
        default: return 0
    }
}

/**
 * Decrypts the Workbook stream of an .xls file from `position`, which must be the start of a record. The key stream follows the
 * position in the stream, and each block of 1,024 bytes has its own key. Records before `encryptedFrom` are plain.
 */
export class XlsDecryptor {
    private readonly cipher = new Rc4()
    private block = -1
    private cipherPosition = 0
    private readonly header = new Uint8Array(HEADER_BYTES)
    private headerLength = 0
    private bodyLeft = 0
    private plainLeft = 0

    constructor(private readonly keys: XlsKeys, private readonly encryptedFrom: number, private position: number) {}

    /** Changes `data` in place. */
    decrypt(data: Buffer): void {
        const length = data.length
        let at = 0
        while (at < length) {
            if (this.headerLength < HEADER_BYTES) {
                this.header[this.headerLength++] = data[at++]
                this.position++
                if (this.headerLength === HEADER_BYTES) this.startBody()
                continue
            }
            let take: number
            if (this.plainLeft > 0) {
                take = Math.min(this.plainLeft, length - at)
                this.plainLeft -= take
            } else {
                take = Math.min(this.bodyLeft, length - at)
                this.decryptRange(data, at, at + take)
            }
            at += take
            this.position += take
            this.bodyLeft -= take
            if (this.bodyLeft === 0) this.headerLength = 0
        }
    }

    clear(): void {
        this.cipher.clear()
        this.block = -1
    }

    private startBody(): void {
        const header = this.header
        const id = header[0] | (header[1] << 8)
        this.bodyLeft = header[2] | (header[3] << 8)
        this.plainLeft = this.position < this.encryptedFrom ? this.bodyLeft : plainBytes(id, this.bodyLeft)
        if (this.bodyLeft === 0) this.headerLength = 0
    }

    private decryptRange(data: Buffer, start: number, end: number): void {
        let position = this.position
        for (let at = start; at < end;) {
            const block = Math.floor(position / BLOCK_BYTES)
            if (block !== this.block) {
                const key = this.keys.blockKey(block)
                this.cipher.schedule(key)
                key.fill(0)
                this.block = block
                this.cipherPosition = block * BLOCK_BYTES
            }
            if (this.cipherPosition < position) this.cipher.skip(position - this.cipherPosition)
            const take = Math.min(end - at, (block + 1) * BLOCK_BYTES - position)
            this.cipher.apply(data, at, at + take)
            at += take
            position += take
            this.cipherPosition = position
        }
    }
}

/** Copies each piece before it decrypts it, because a piece of a `Buffer` source is memory of the caller. */
export async function* decryptedChunks(
    chunks: AsyncGenerator<Buffer, void, undefined>, keys: XlsKeys, encryptedFrom: number, position: number
): AsyncGenerator<Buffer, void, undefined> {
    const decryptor = new XlsDecryptor(keys, encryptedFrom, position)
    let copy: Buffer | undefined
    try {
        for await (const piece of chunks) {
            if (copy === undefined) copy = Buffer.allocUnsafe(READ_BLOCK_BYTES)
            piece.copy(copy)
            const plain = copy.subarray(0, piece.length)
            decryptor.decrypt(plain)
            yield plain
        }
    } finally {
        decryptor.clear()
    }
}
