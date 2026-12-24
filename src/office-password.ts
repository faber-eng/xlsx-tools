import { createDecipheriv, createHash, hash as hashOnce, timingSafeEqual } from 'crypto'
import { AgileEncryption, damagedEncryption, EncryptionInfo, OfficeHash, StandardEncryption, STANDARD_SPIN_COUNT } from './encryption-info'
import { XlsxReadError } from './xlsx-read-error'

/** Excel encrypts an .xls workbook that has only a protected structure with this password, and the .xlsx that a person saves from it. */
export const FIXED_PASSWORD = 'VelvetSweatshop'
export const MAX_FIXED_PASSWORD_SPIN = 100000
export const MAX_PASSWORD_UNITS = 255
export const ROUNDS_PER_SLICE = 4096
export const SEGMENT_BYTES = 4096

const VERIFIER_INPUT_BLOCK = Buffer.from('fea7d2763b4b9e79', 'hex')
const VERIFIER_HASH_BLOCK = Buffer.from('d7aa0f6d3061344e', 'hex')
const KEY_VALUE_BLOCK = Buffer.from('146e0be7abacd0d6', 'hex')
const HMAC_KEY_BLOCK = Buffer.from('5fb2ad010cb9e1f6', 'hex')
const HMAC_VALUE_BLOCK = Buffer.from('a0677f02b22c8433', 'hex')

export interface StopSignal {
    readonly closed: boolean
}

export interface AgilePackageKey {
    kind: 'agile'
    key: Buffer
    hash: OfficeHash
    salt: Buffer
    hmacKey: Buffer
    hmacValue: Buffer
}

export interface StandardPackageKey {
    kind: 'standard'
    key: Buffer
}

export type PackageKey = AgilePackageKey | StandardPackageKey

export function checkPassword(password: unknown, option = 'password'): asserts password is string {
    if (typeof password !== 'string' || password.length === 0 || password.length > MAX_PASSWORD_UNITS) {
        throw new TypeError(`${option} must be a string of 1 to ${MAX_PASSWORD_UNITS} UTF-16 units`)
    }
    if (/\p{Surrogate}/u.test(password)) throw new TypeError(`${option} must not have a lone surrogate`)
}

/** Without this check, JavaScript code gets a file without protection and no error. */
export function refuseOutputPassword(options: object): void {
    if ((options as { password?: unknown }).password === undefined) return
    throw new TypeError('This version cannot set a password on a file that it writes. Remove the option "password".')
}

export function passwordsToTry(spinCount: number, password: string | undefined): string[] {
    const passwords = password === undefined ? [] : [password]
    if (spinCount <= MAX_FIXED_PASSWORD_SPIN && password !== FIXED_PASSWORD) passwords.push(FIXED_PASSWORD)
    return passwords
}

export function passwordNeededError(option = 'password'): XlsxReadError {
    return new XlsxReadError('ENCRYPTED', `The file has a password. Give it with the option "${option}".`)
}

export function wrongPasswordError(): XlsxReadError {
    return new XlsxReadError('WRONG_PASSWORD', 'The password is wrong.')
}

/**
 * Gives the key of the package, or throws `ENCRYPTED` (no password given) or `WRONG_PASSWORD`. It throws `CLOSED` when `stop.closed`
 * becomes true during the key rounds. The caller clears the result with `clearPackageKey`.
 */
export async function unlockPackage(info: EncryptionInfo, password: string | undefined, stop: StopSignal): Promise<PackageKey> {
    if (password !== undefined) checkPassword(password)
    const spinCount = info.kind === 'agile' ? info.passwordKey.spinCount : STANDARD_SPIN_COUNT
    for (const candidate of passwordsToTry(spinCount, password)) {
        const found = info.kind === 'agile' ? await unlockAgile(info, candidate, stop) : await unlockStandard(info, candidate, stop)
        if (found !== undefined) return found
    }
    throw password === undefined ? passwordNeededError() : wrongPasswordError()
}

export function clearPackageKey(packageKey: PackageKey): void {
    packageKey.key.fill(0)
    if (packageKey.kind === 'standard') return
    packageKey.hmacKey.fill(0)
    packageKey.hmacValue.fill(0)
}

/**
 * Decrypts segments of `EncryptedPackage`, without the 8 bytes of the size. `data` starts at the segment `firstSegment`.
 * Only the last segment of the stream can be shorter than 4,096 bytes.
 */
export function decryptSegments(packageKey: PackageKey, data: Buffer, firstSegment: number): Buffer {
    if (data.length % 16 !== 0) throw damagedEncryption()
    if (packageKey.kind === 'standard') return decrypt('ecb', packageKey.key, null, data)
    const plain = Buffer.allocUnsafe(data.length)
    for (let at = 0, segment = firstSegment; at < data.length; at += SEGMENT_BYTES, segment++) {
        const iv = segmentIv(packageKey.hash, packageKey.salt, segment)
        decrypt('cbc', packageKey.key, iv, data.subarray(at, at + SEGMENT_BYTES)).copy(plain, at)
    }
    return plain
}

export function segmentIv(hash: OfficeHash, salt: Buffer, segment: number): Buffer {
    const block = Buffer.alloc(4)
    block.writeUInt32LE(segment, 0)
    return fit(digest(hash, salt, block), 16)
}

function digest(hash: OfficeHash, first: Buffer, second: Buffer): Buffer {
    return createHash(hash).update(first).update(second).digest()
}

/** Cuts the value, or fills it with 0x36. It clears `value`. */
function fit(value: Buffer, length: number): Buffer {
    const result = Buffer.alloc(length, 0x36)
    value.copy(result)
    value.fill(0)
    return result
}

function decrypt(mode: 'cbc' | 'ecb', key: Buffer, iv: Buffer | null, data: Buffer): Buffer {
    const decipher = createDecipheriv(`aes-${key.length * 8}-${mode}`, key, iv)
    decipher.setAutoPadding(false)
    const plain = decipher.update(data)
    decipher.final()
    return plain
}

function checkOpen(stop: StopSignal): void {
    if (stop.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
}

/**
 * The loop of both key derivations. It gives the event loop a turn after each slice. A `latin1` string for each round is faster than a
 * `Hash` object or a Buffer result on Node.js 22 to 26, and the block buffer is used again.
 */
export async function spinPasswordHash(hash: OfficeHash, salt: Buffer, password: string, rounds: number, stop: StopSignal): Promise<Buffer> {
    checkOpen(stop)
    const units = Buffer.alloc(password.length * 2)
    units.write(password, 'utf16le')
    const first = digest(hash, salt, units)
    units.fill(0)
    const block = Buffer.alloc(4 + first.length)
    first.copy(block, 4)
    first.fill(0)
    try {
        for (let round = 0; round < rounds;) {
            if (round > 0) {
                await new Promise(resolve => setImmediate(resolve))
                checkOpen(stop)
            }
            for (const end = Math.min(rounds, round + ROUNDS_PER_SLICE); round < end; round++) {
                block.writeUInt32LE(round, 0)
                block.write(hashOnce(hash, block, 'binary'), 4, 'latin1')
            }
        }
        const last = Buffer.alloc(block.length - 4)
        block.copy(last, 0, 4)
        return last
    } finally {
        block.fill(0)
    }
}

async function unlockAgile(info: AgileEncryption, password: string, stop: StopSignal): Promise<AgilePackageKey | undefined> {
    const { passwordKey, keyData } = info
    const { hash, salt } = passwordKey
    const last = await spinPasswordHash(hash, salt, password, passwordKey.spinCount, stop)
    const iv = fit(Buffer.from(salt), 16)
    const open = (blockKey: Buffer, value: Buffer): Buffer => {
        const key = fit(digest(hash, last, blockKey), passwordKey.keyBytes)
        const plain = decrypt('cbc', key, iv, value)
        key.fill(0)
        return plain
    }
    try {
        const input = open(VERIFIER_INPUT_BLOCK, passwordKey.verifierInput)
        const expected = open(VERIFIER_HASH_BLOCK, passwordKey.verifierHash)
        const actual = createHash(hash).update(input.subarray(0, salt.length)).digest()
        const right = timingSafeEqual(actual, expected.subarray(0, passwordKey.hashSize))
        input.fill(0)
        expected.fill(0)
        actual.fill(0)
        if (!right) return undefined
        const keyValue = open(KEY_VALUE_BLOCK, passwordKey.keyValue)
        const key = Buffer.alloc(keyData.keyBytes)
        keyValue.copy(key)
        keyValue.fill(0)
        const integrityValue = (blockKey: Buffer, value: Buffer): Buffer => {
            const plain = decrypt('cbc', key, fit(digest(keyData.hash, keyData.salt, blockKey), 16), value)
            const result = Buffer.alloc(keyData.hashSize)
            plain.copy(result)
            plain.fill(0)
            return result
        }
        return {
            kind: 'agile',
            key,
            hash: keyData.hash,
            salt: keyData.salt,
            hmacKey: integrityValue(HMAC_KEY_BLOCK, info.encryptedHmacKey),
            hmacValue: integrityValue(HMAC_VALUE_BLOCK, info.encryptedHmacValue)
        }
    } finally {
        last.fill(0)
    }
}

async function unlockStandard(info: StandardEncryption, password: string, stop: StopSignal): Promise<StandardPackageKey | undefined> {
    const last = await spinPasswordHash('sha1', info.salt, password, STANDARD_SPIN_COUNT, stop)
    const final = digest('sha1', last, Buffer.alloc(4))
    last.fill(0)
    const half = (fill: number): Buffer => {
        const pad = Buffer.alloc(64, fill)
        for (let index = 0; index < final.length; index++) pad[index] ^= final[index]
        const result = createHash('sha1').update(pad).digest()
        pad.fill(0)
        return result
    }
    const first = half(0x36)
    const second = half(0x5c)
    const key = Buffer.alloc(info.keyBytes)
    first.copy(key)
    second.copy(key, first.length)
    final.fill(0)
    first.fill(0)
    second.fill(0)
    const verifier = decrypt('ecb', key, null, info.verifier)
    const expected = decrypt('ecb', key, null, info.verifierHash)
    const actual = createHash('sha1').update(verifier).digest()
    const right = timingSafeEqual(actual, expected.subarray(0, actual.length))
    verifier.fill(0)
    expected.fill(0)
    actual.fill(0)
    if (right) return { kind: 'standard', key }
    key.fill(0)
    return undefined
}
