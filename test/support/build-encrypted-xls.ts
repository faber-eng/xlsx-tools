import { createHash, randomBytes } from 'crypto'
import { buildCfb, buildWorkbookStream, CfbOptions, XlsSpec } from './build-xls'

/** Writes .xls files with RC4 as [MS-XLS] 2.2.10 and [MS-OFFCRYPTO] 2.3.5 and 2.3.6 say. It does not use the code under test. */
export interface XlsEncryptionOptions {
    kind: 'rc4' | 'cryptoapi'
    keyBits?: number
    cspName?: string
}

export interface EncryptedXls {
    file: Buffer
    /** The Workbook stream as the file holds it. */
    stream: Buffer
    /** The same stream before the encryption. */
    plain: Buffer
    filePass: Buffer
    /** The first byte after the FILEPASS record. */
    encryptedFrom: number
    blockKey: (block: number) => Buffer
}

const PLAIN_RECORDS = [2057, 47, 404, 405, 225, 406, 312]
const BOUNDSHEET = 133
const BLOCK_BYTES = 1024

function digest(name: 'md5' | 'sha1', ...parts: Buffer[]): Buffer {
    const hash = createHash(name)
    for (const part of parts) hash.update(part)
    return hash.digest()
}

function le32(value: number): Buffer {
    const bytes = Buffer.alloc(4)
    bytes.writeUInt32LE(value >>> 0)
    return bytes
}

function le16(value: number): Buffer {
    const bytes = Buffer.alloc(2)
    bytes.writeUInt16LE(value)
    return bytes
}

export function keyStream(key: Buffer, length: number): Buffer {
    const box: number[] = []
    for (let n = 0; n < 256; n++) box.push(n)
    let swap = 0
    for (let n = 0; n < 256; n++) {
        swap = (swap + box[n] + key[n % key.length]) % 256
        ;[box[n], box[swap]] = [box[swap], box[n]]
    }
    const out = Buffer.alloc(length)
    let x = 0
    let y = 0
    for (let n = 0; n < length; n++) {
        x = (x + 1) % 256
        y = (y + box[x]) % 256
        ;[box[x], box[y]] = [box[y], box[x]]
        out[n] = box[(box[x] + box[y]) % 256]
    }
    return out
}

function xor(data: Buffer, mask: Buffer): Buffer {
    const out = Buffer.alloc(data.length)
    for (let at = 0; at < data.length; at++) out[at] = data[at] ^ mask[at]
    return out
}

type BlockKey = (block: number) => Buffer

function rc4Keys(password: string, salt: Buffer): BlockKey {
    const first = digest('md5', Buffer.from(password, 'utf16le')).subarray(0, 5)
    const parts: Buffer[] = []
    for (let n = 0; n < 16; n++) parts.push(first, salt)
    const second = digest('md5', ...parts).subarray(0, 5)
    return block => digest('md5', second, le32(block))
}

function cryptoApiKeys(password: string, salt: Buffer, keyBits: number): BlockKey {
    const start = digest('sha1', salt, Buffer.from(password, 'utf16le'))
    return block => {
        const full = digest('sha1', start, le32(block))
        if (keyBits === 40) return Buffer.concat([full.subarray(0, 5), Buffer.alloc(11)])
        return full.subarray(0, keyBits / 8)
    }
}

export function filePassBody(password: string, options: XlsEncryptionOptions): { body: Buffer, blockKey: BlockKey } {
    const salt = randomBytes(16)
    const verifier = randomBytes(16)
    if (options.kind === 'rc4') {
        const blockKey = rc4Keys(password, salt)
        const sealed = Buffer.concat([verifier, digest('md5', verifier)])
        const body = Buffer.concat([le16(1), le16(1), le16(1), salt, xor(sealed, keyStream(blockKey(0), sealed.length))])
        return { body, blockKey }
    }
    const keyBits = options.keyBits ?? 128
    const blockKey = cryptoApiKeys(password, salt, keyBits)
    const sealed = Buffer.concat([verifier, digest('sha1', verifier)])
    const hidden = xor(sealed, keyStream(blockKey(0), sealed.length))
    const name = Buffer.from((options.cspName ?? 'Microsoft Enhanced Cryptographic Provider v1.0') + '\0', 'utf16le')
    const header = Buffer.concat([le32(4), le32(0), le32(0x6801), le32(0x8004), le32(keyBits), le32(1), le32(0), le32(0), name])
    const body = Buffer.concat([
        le16(1), le16(2), le16(2), le32(4), le32(header.length), header,
        le32(16), salt, hidden.subarray(0, 16), le32(20), hidden.subarray(16)
    ])
    return { body, blockKey }
}

/** Encrypts the records after `encryptedFrom`. Each block of 1,024 bytes of the stream has its own key stream. */
export function encryptStream(plain: Buffer, blockKey: BlockKey, encryptedFrom: number): Buffer {
    const hidden = new Uint8Array(plain.length)
    for (let at = 0; at + 4 <= plain.length;) {
        const id = plain.readUInt16LE(at)
        const length = plain.readUInt16LE(at + 2)
        if (at >= encryptedFrom && !PLAIN_RECORDS.includes(id)) {
            const first = at + 4 + (id === BOUNDSHEET ? 4 : 0)
            for (let byte = first; byte < at + 4 + length && byte < plain.length; byte++) hidden[byte] = 1
        }
        at += 4 + length
    }
    const out = Buffer.from(plain)
    for (let block = 0; block * BLOCK_BYTES < plain.length; block++) {
        const stream = keyStream(blockKey(block), BLOCK_BYTES)
        const end = Math.min(plain.length, (block + 1) * BLOCK_BYTES)
        for (let at = block * BLOCK_BYTES; at < end; at++) {
            if (hidden[at] === 1) out[at] ^= stream[at - block * BLOCK_BYTES]
        }
    }
    return out
}

export function buildEncryptedXls(spec: XlsSpec, password: string, options: XlsEncryptionOptions, cfb: CfbOptions = {}): EncryptedXls {
    const { body, blockKey } = filePassBody(password, options)
    let plain = buildWorkbookStream({ ...spec, filePass: body })
    if (plain.length < 4096 && cfb.minimumStreamSize !== 0) plain = Buffer.concat([plain, Buffer.alloc(4096 - plain.length)])
    const encryptedFrom = 4 + plain.readUInt16LE(2) + 4 + body.length
    const stream = encryptStream(plain, blockKey, encryptedFrom)
    return { file: buildCfb([{ name: 'Workbook', data: stream }], cfb), stream, plain, filePass: body, encryptedFrom, blockKey }
}
