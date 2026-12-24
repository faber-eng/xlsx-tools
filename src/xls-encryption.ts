import { createHash, hash as hashOnce, timingSafeEqual } from 'crypto'
import { checkPassword, passwordNeededError, passwordsToTry, wrongPasswordError } from './office-password'
import { XlsxReadError } from './xlsx-read-error'
import { Rc4 } from './xls-decryptor'

const TYPE_XOR = 0
const TYPE_RC4 = 1
const XOR_BYTES = 6
const RC4_BYTES = 54
const CRYPTO_API_FIXED_BYTES = 74
const MIN_HEADER_BYTES = 32
const MAX_HEADER_BYTES = 1024
const SALT_BYTES = 16
const VERIFIER_BYTES = 16
const MD5_BYTES = 16
const SHA1_BYTES = 20
const SHORT_KEY_BYTES = 5
const PADDED_KEY_BYTES = 16

const FLAG_CRYPTO_API = 0x04
const FLAG_EXTERNAL = 0x10
const FLAG_AES = 0x20
const ALG_RC4 = 0x6801
const ALG_SHA1 = 0x8004

export interface FilePass {
    kind: 'rc4' | 'cryptoapi'
    keyBytes: number
    salt: Buffer
    verifier: Buffer
    verifierHash: Buffer
}

function damagedFilePass(): XlsxReadError {
    return new XlsxReadError('BAD_XLS', 'The FILEPASS record of the .xls file is damaged.')
}

function unsupported(name: string): XlsxReadError {
    return new XlsxReadError('UNSUPPORTED', `The .xls file uses ${name}. The reader does not open it. Save the file again in Excel.`)
}

/** `body` is the content of the FILEPASS record. Each length must be exact. */
export function parseFilePass(body: Buffer): FilePass {
    if (body.length < XOR_BYTES) throw damagedFilePass()
    const type = body.readUInt16LE(0)
    if (type === TYPE_XOR) {
        if (body.length !== XOR_BYTES) throw damagedFilePass()
        throw unsupported('XOR obfuscation')
    }
    if (type !== TYPE_RC4) throw damagedFilePass()
    const major = body.readUInt16LE(2)
    const minor = body.readUInt16LE(4)
    if (major === 1 && minor === 1) {
        if (body.length !== RC4_BYTES) throw damagedFilePass()
        return {
            kind: 'rc4',
            keyBytes: MD5_BYTES,
            salt: Buffer.from(body.subarray(6, 22)),
            verifier: Buffer.from(body.subarray(22, 38)),
            verifierHash: Buffer.from(body.subarray(38, 54))
        }
    }
    if (major >= 2 && major <= 4 && minor === 2) return parseCryptoApi(body)
    throw unsupported(`the encryption version ${major}.${minor}`)
}

function parseCryptoApi(body: Buffer): FilePass {
    if (body.length < CRYPTO_API_FIXED_BYTES + MIN_HEADER_BYTES) throw damagedFilePass()
    const headerBytes = body.readUInt32LE(10)
    if (headerBytes < MIN_HEADER_BYTES || headerBytes > MAX_HEADER_BYTES || body.length !== CRYPTO_API_FIXED_BYTES + headerBytes) throw damagedFilePass()
    const flags = body.readUInt32LE(14)
    const algorithm = body.readUInt32LE(22)
    const hashAlgorithm = body.readUInt32LE(26)
    const keyBits = body.readUInt32LE(30) || 40
    if ((flags & FLAG_CRYPTO_API) === 0 || (flags & (FLAG_AES | FLAG_EXTERNAL)) !== 0 || algorithm !== ALG_RC4) throw unsupported('an encryption that is not RC4')
    if (hashAlgorithm !== ALG_SHA1) throw unsupported(`the hash 0x${hashAlgorithm.toString(16)}`)
    if (keyBits < 40 || keyBits > 128 || keyBits % 8 !== 0) throw unsupported(`RC4 with a key of ${keyBits} bits`)
    const at = 14 + headerBytes
    if (body.readUInt32LE(at) !== SALT_BYTES || body.readUInt32LE(at + 36) !== SHA1_BYTES) throw damagedFilePass()
    return {
        kind: 'cryptoapi',
        keyBytes: keyBits / 8,
        salt: Buffer.from(body.subarray(at + 4, at + 20)),
        verifier: Buffer.from(body.subarray(at + 20, at + 36)),
        verifierHash: Buffer.from(body.subarray(at + 40, at + 60))
    }
}

/** Makes the key of each block of 1,024 bytes. After `clear()` it gives `CLOSED`, so that no block gets a key of zeros. */
export class XlsKeys {
    private readonly input: Buffer
    private cleared = false

    constructor(private readonly algorithm: 'md5' | 'sha1', base: Buffer, private readonly keyBytes: number) {
        this.input = Buffer.alloc(base.length + 4)
        base.copy(this.input)
    }

    blockKey(block: number): Buffer {
        if (this.cleared) throw new XlsxReadError('CLOSED', 'The workbook is closed')
        this.input.writeUInt32LE(block, this.input.length - 4)
        const digest = hashOnce(this.algorithm, this.input, 'buffer')
        if (this.keyBytes !== SHORT_KEY_BYTES) return digest.subarray(0, this.keyBytes)
        const key = Buffer.alloc(PADDED_KEY_BYTES)
        digest.copy(key, 0, 0, SHORT_KEY_BYTES)
        digest.fill(0)
        return key
    }

    clear(): void {
        this.cleared = true
        this.input.fill(0)
    }
}

function md5(data: Buffer): Buffer {
    try {
        return hashOnce('md5', data, 'buffer')
    } catch {
        throw unsupported('RC4 with MD5, which this Node.js does not permit')
    }
}

function baseKeys(filePass: FilePass, password: string): XlsKeys {
    const units = Buffer.from(password, 'utf16le')
    try {
        if (filePass.kind === 'cryptoapi') {
            const base = createHash('sha1').update(filePass.salt).update(units).digest()
            const keys = new XlsKeys('sha1', base, filePass.keyBytes)
            base.fill(0)
            return keys
        }
        const first = md5(units)
        const repeated = Buffer.alloc((SHORT_KEY_BYTES + SALT_BYTES) * 16)
        for (let at = 0; at < repeated.length; at += SHORT_KEY_BYTES + SALT_BYTES) {
            first.copy(repeated, at, 0, SHORT_KEY_BYTES)
            filePass.salt.copy(repeated, at + SHORT_KEY_BYTES)
        }
        const second = md5(repeated)
        const keys = new XlsKeys('md5', second.subarray(0, SHORT_KEY_BYTES), filePass.keyBytes)
        first.fill(0)
        second.fill(0)
        repeated.fill(0)
        return keys
    } finally {
        units.fill(0)
    }
}

function opens(filePass: FilePass, keys: XlsKeys): boolean {
    const key = keys.blockKey(0)
    const cipher = new Rc4()
    cipher.schedule(key)
    key.fill(0)
    const verifier = Buffer.from(filePass.verifier)
    const expected = Buffer.from(filePass.verifierHash)
    cipher.apply(verifier, 0, VERIFIER_BYTES)
    cipher.apply(expected, 0, expected.length)
    cipher.clear()
    const actual = createHash(filePass.kind === 'rc4' ? 'md5' : 'sha1').update(verifier).digest()
    const right = timingSafeEqual(actual, expected)
    verifier.fill(0)
    expected.fill(0)
    actual.fill(0)
    return right
}

/** Throws `ENCRYPTED` (no password given) or `WRONG_PASSWORD`. The caller clears the result. */
export function unlockXls(filePass: FilePass, password: string | undefined): XlsKeys {
    if (password !== undefined) checkPassword(password)
    for (const candidate of passwordsToTry(0, password)) {
        const keys = baseKeys(filePass, candidate)
        if (opens(filePass, keys)) return keys
        keys.clear()
    }
    throw password === undefined ? passwordNeededError() : wrongPasswordError()
}
