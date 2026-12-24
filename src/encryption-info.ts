import { NamespaceAttributes, NamespaceHandler, NamespaceScanner, NO_NAMESPACE } from './namespace-scanner'
import { ownText } from './own-text'
import { XlsxReadError } from './xlsx-read-error'

export const MAX_ENCRYPTION_INFO_BYTES = 65536
export const MAX_SPIN_COUNT = 1000000
export const STANDARD_SPIN_COUNT = 50000
const MAX_KEY_ENCRYPTORS = 16
const MAX_SALT_BYTES = 64
const MIN_VALUE_BYTES = 16
const MAX_VALUE_BYTES = 128
const MIN_HEADER_BYTES = 32
const MAX_HEADER_BYTES = 1024
const VERIFIER_BYTES = 72
const MIN_PACKAGE_BYTES = 22
const MAX_SHOWN_CHARS = 64

const AGILE_RESERVED = 0x40
const FLAG_CRYPTO_API = 0x04
const FLAG_EXTERNAL = 0x10
const FLAG_AES = 0x20
const ALG_AES_128 = 0x660e
const ALG_SHA1 = 0x8004

const ENCRYPTION_SPACE = 1
const PASSWORD_SPACE = 2
const NAMESPACES: readonly string[] = [
    'http://schemas.microsoft.com/office/2006/encryption',
    'http://schemas.microsoft.com/office/2006/keyEncryptor/password'
]

export type OfficeHash = 'sha1' | 'sha256' | 'sha384' | 'sha512'

const HASHES = new Map<string, readonly [OfficeHash, number]>([
    ['SHA1', ['sha1', 20]], ['SHA-1', ['sha1', 20]],
    ['SHA256', ['sha256', 32]], ['SHA-256', ['sha256', 32]],
    ['SHA384', ['sha384', 48]], ['SHA-384', ['sha384', 48]],
    ['SHA512', ['sha512', 64]], ['SHA-512', ['sha512', 64]]
])

export interface AgileCipher {
    hash: OfficeHash
    hashSize: number
    keyBytes: number
    salt: Buffer
}

export interface AgilePasswordKey extends AgileCipher {
    spinCount: number
    verifierInput: Buffer
    verifierHash: Buffer
    keyValue: Buffer
}

export interface AgileEncryption {
    kind: 'agile'
    keyData: AgileCipher
    passwordKey: AgilePasswordKey
    encryptedHmacKey: Buffer
    encryptedHmacValue: Buffer
}

export interface StandardEncryption {
    kind: 'standard'
    keyBytes: number
    salt: Buffer
    verifier: Buffer
    verifierHash: Buffer
}

export type EncryptionInfo = AgileEncryption | StandardEncryption

export function damagedEncryption(): XlsxReadError {
    return new XlsxReadError('BAD_ZIP', 'The encrypted file is damaged, or a program changed it after the encryption.')
}

function unsupported(name: string): XlsxReadError {
    const shown = ownText(name.substring(0, MAX_SHOWN_CHARS))
    return new XlsxReadError('UNSUPPORTED', `The file uses the encryption "${shown}". The reader opens AES files of Excel 2007 and later.`)
}

/** Parses the whole `EncryptionInfo` stream. Each value is checked before it is decoded. The result does not share memory with `info`. */
export function parseEncryptionInfo(info: Buffer): EncryptionInfo {
    if (info.length > MAX_ENCRYPTION_INFO_BYTES) throw new XlsxReadError('LIMIT', `The EncryptionInfo stream has more than ${MAX_ENCRYPTION_INFO_BYTES} bytes.`)
    if (info.length < 8) throw damagedEncryption()
    const major = info.readUInt16LE(0)
    const minor = info.readUInt16LE(2)
    if (major === 4 && minor === 4) return parseAgile(info)
    if (major >= 2 && major <= 4 && minor === 2) return parseStandard(info)
    throw unsupported(`version ${major}.${minor}`)
}

/** The plain size at the start of `EncryptedPackage`. `streamBytes` is the real length of that stream. */
export function packagePlainSize(start: Buffer, streamBytes: number): number {
    if (start.length < 8 || streamBytes < 8) throw damagedEncryption()
    const size = start.readBigUInt64LE(0)
    const paddedRoom = Math.floor((streamBytes - 8) / 16) * 16
    if (size < BigInt(MIN_PACKAGE_BYTES) || size > BigInt(paddedRoom)) throw damagedEncryption()
    return Number(size)
}

function parseStandard(info: Buffer): StandardEncryption {
    if (info.length < 12) throw damagedEncryption()
    const headerBytes = info.readUInt32LE(8)
    if (headerBytes < MIN_HEADER_BYTES || headerBytes > MAX_HEADER_BYTES || 12 + headerBytes > info.length) throw damagedEncryption()
    const flags = info.readUInt32LE(12)
    const algorithm = info.readUInt32LE(20)
    const hashAlgorithm = info.readUInt32LE(24)
    const keyBits = info.readUInt32LE(28)
    if ((flags & FLAG_EXTERNAL) !== 0) throw unsupported('extensible')
    if ((flags & FLAG_CRYPTO_API) === 0 || (flags & FLAG_AES) === 0) throw unsupported((flags & FLAG_AES) === 0 ? 'RC4' : 'AES without CryptoAPI')
    if (algorithm < ALG_AES_128 || algorithm > ALG_AES_128 + 2) throw unsupported(`algorithm 0x${algorithm.toString(16)}`)
    if (keyBits !== 128 + 64 * (algorithm - ALG_AES_128)) throw unsupported(`AES with a key of ${keyBits} bits`)
    if (hashAlgorithm !== ALG_SHA1 && hashAlgorithm !== 0) throw unsupported(`hash 0x${hashAlgorithm.toString(16)}`)
    const at = 12 + headerBytes
    if (at + VERIFIER_BYTES > info.length || info.readUInt32LE(at) !== 16 || info.readUInt32LE(at + 36) !== 20) throw damagedEncryption()
    return {
        kind: 'standard',
        keyBytes: keyBits / 8,
        salt: Buffer.from(info.subarray(at + 4, at + 20)),
        verifier: Buffer.from(info.subarray(at + 20, at + 36)),
        verifierHash: Buffer.from(info.subarray(at + 40, at + 72))
    }
}

function parseAgile(info: Buffer): AgileEncryption {
    if (info.readUInt32LE(4) !== AGILE_RESERVED) throw damagedEncryption()
    const handler = new AgileHandler()
    const scanner = new NamespaceScanner(handler, 'EncryptionInfo', { namespaces: NAMESPACES })
    handler.scanner = scanner
    try {
        scanner.write(info.toString('utf8', 8))
        scanner.end()
    } catch (error) {
        throw error instanceof XlsxReadError && error.code === 'BAD_XML' ? damagedEncryption() : error
    }
    return handler.result()
}

function attribute(attributes: NamespaceAttributes, name: string): string {
    const value = attributes.getIn(NO_NAMESPACE, name)
    if (value === undefined) throw damagedEncryption()
    return value
}

function numberAttribute(attributes: NamespaceAttributes, name: string): number {
    const value = attribute(attributes, name)
    if (!/^[0-9]+$/.test(value)) throw damagedEncryption()
    return Number(value)
}

/** The length follows from the text, so a value that is too long is refused before the decode. */
function base64Attribute(attributes: NamespaceAttributes, name: string, minBytes: number, maxBytes: number): Buffer {
    const value = attribute(attributes, name)
    if (value.length > Math.ceil(maxBytes / 3) * 4 || value.length % 4 !== 0 || !/^[A-Za-z0-9+/]*={0,2}$/.test(value)) throw damagedEncryption()
    const bytes = value.length / 4 * 3 - (value.endsWith('==') ? 2 : value.endsWith('=') ? 1 : 0)
    if (bytes < minBytes || bytes > maxBytes) throw damagedEncryption()
    return Buffer.from(value, 'base64')
}

function encryptedAttribute(attributes: NamespaceAttributes, name: string): Buffer {
    const value = base64Attribute(attributes, name, MIN_VALUE_BYTES, MAX_VALUE_BYTES)
    if (value.length % 16 !== 0) throw damagedEncryption()
    return value
}

function cipherOf(attributes: NamespaceAttributes): AgileCipher {
    const saltSize = numberAttribute(attributes, 'saltSize')
    if (saltSize > MAX_SALT_BYTES) throw unsupported(`salt of more than ${MAX_SALT_BYTES} bytes`)
    if (saltSize === 0) throw damagedEncryption()
    const blockSize = numberAttribute(attributes, 'blockSize')
    if (blockSize !== 16) throw unsupported(`block of ${blockSize} bytes`)
    const keyBits = numberAttribute(attributes, 'keyBits')
    if (keyBits !== 128 && keyBits !== 192 && keyBits !== 256) throw unsupported(`key of ${keyBits} bits`)
    const cipher = attribute(attributes, 'cipherAlgorithm')
    if (cipher !== 'AES') throw unsupported(cipher)
    const chaining = attribute(attributes, 'cipherChaining')
    if (chaining !== 'ChainingModeCBC') throw unsupported(chaining)
    const hashName = attribute(attributes, 'hashAlgorithm')
    const hash = HASHES.get(hashName)
    if (hash === undefined) throw unsupported(hashName)
    if (numberAttribute(attributes, 'hashSize') !== hash[1]) throw damagedEncryption()
    const salt = base64Attribute(attributes, 'saltValue', saltSize, saltSize)
    return { hash: hash[0], hashSize: hash[1], keyBytes: keyBits / 8, salt }
}

function passwordKeyOf(attributes: NamespaceAttributes): AgilePasswordKey {
    const spinCount = numberAttribute(attributes, 'spinCount')
    if (spinCount > MAX_SPIN_COUNT) {
        const asked = ownText(attribute(attributes, 'spinCount').substring(0, 20))
        throw new XlsxReadError('LIMIT', `The file asks for ${asked} key rounds. The limit is ${MAX_SPIN_COUNT}.`)
    }
    const cipher = cipherOf(attributes)
    return {
        ...cipher,
        spinCount,
        verifierInput: encryptedAttribute(attributes, 'encryptedVerifierHashInput'),
        verifierHash: encryptedAttribute(attributes, 'encryptedVerifierHashValue'),
        keyValue: encryptedAttribute(attributes, 'encryptedKeyValue')
    }
}

const OUTSIDE = 0
const IN_ENCRYPTION = 1
const IN_KEY_ENCRYPTORS = 2
const IN_KEY_ENCRYPTOR = 3

/** An element that it reads or does not know is skipped, so `close` of such an element does not change the place. */
class AgileHandler implements NamespaceHandler {
    wantsText = false
    scanner!: NamespaceScanner
    private place = OUTSIDE
    private inSkipped = false
    private sawRoot = false
    private sawKeyEncryptors = false
    private keyEncryptors = 0
    private keyData: AgileCipher | undefined
    private passwordKey: AgilePasswordKey | undefined
    private integrity: { key: Buffer, value: Buffer } | undefined

    open(name: string, attributes: NamespaceAttributes): void {
        const space = this.scanner.elementSpace
        switch (this.place) {
            case OUTSIDE:
                if (this.sawRoot || space !== ENCRYPTION_SPACE || name !== 'encryption') throw damagedEncryption()
                this.sawRoot = true
                this.place = IN_ENCRYPTION
                return
            case IN_ENCRYPTION:
                if (space === ENCRYPTION_SPACE && name === 'keyEncryptors') {
                    if (this.sawKeyEncryptors) throw damagedEncryption()
                    this.sawKeyEncryptors = true
                    this.place = IN_KEY_ENCRYPTORS
                    return
                }
                if (space === ENCRYPTION_SPACE && name === 'keyData') {
                    if (this.keyData !== undefined) throw damagedEncryption()
                    this.keyData = cipherOf(attributes)
                } else if (space === ENCRYPTION_SPACE && name === 'dataIntegrity') {
                    if (this.integrity !== undefined) throw damagedEncryption()
                    this.integrity = { key: encryptedAttribute(attributes, 'encryptedHmacKey'), value: encryptedAttribute(attributes, 'encryptedHmacValue') }
                }
                break
            case IN_KEY_ENCRYPTORS:
                if (space === ENCRYPTION_SPACE && name === 'keyEncryptor') {
                    if (++this.keyEncryptors > MAX_KEY_ENCRYPTORS) throw new XlsxReadError('LIMIT', `The file has more than ${MAX_KEY_ENCRYPTORS} key encryptors.`)
                    this.place = IN_KEY_ENCRYPTOR
                    return
                }
                break
            case IN_KEY_ENCRYPTOR:
                if (space === PASSWORD_SPACE && name === 'encryptedKey') {
                    if (this.passwordKey !== undefined) throw damagedEncryption()
                    this.passwordKey = passwordKeyOf(attributes)
                }
        }
        this.inSkipped = true
        this.scanner.skipElement()
    }

    text(): void {}

    close(): void {
        if (this.inSkipped) this.inSkipped = false
        else if (this.place === IN_KEY_ENCRYPTOR) this.place = IN_KEY_ENCRYPTORS
        else if (this.place === IN_KEY_ENCRYPTORS) this.place = IN_ENCRYPTION
        else this.place = OUTSIDE
    }

    result(): AgileEncryption {
        const { keyData, passwordKey, integrity } = this
        if (keyData === undefined) throw damagedEncryption()
        if (passwordKey === undefined) throw unsupported('agile without a password key')
        if (integrity === undefined) throw damagedEncryption()
        const tooShort = passwordKey.verifierInput.length < passwordKey.salt.length || passwordKey.verifierHash.length < passwordKey.hashSize ||
            passwordKey.keyValue.length < keyData.keyBytes || integrity.key.length < keyData.hashSize || integrity.value.length < keyData.hashSize
        if (tooShort) throw damagedEncryption()
        return { kind: 'agile', keyData, passwordKey, encryptedHmacKey: integrity.key, encryptedHmacValue: integrity.value }
    }
}
