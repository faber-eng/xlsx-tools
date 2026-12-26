import { createCipheriv, createHash, createHmac, randomBytes } from 'crypto'
import { buildCfb, CfbOptions } from './build-xls'

/** Writes the `EncryptionInfo` and `EncryptedPackage` streams of [MS-OFFCRYPTO]. It does not use the code under test. */
export interface EncryptedStreams {
    info: Buffer
    pkg: Buffer
}

export interface AgileBuild {
    hash?: string
    keyBits?: number
    spinCount?: number
    saltSize?: number
    plain?: Buffer
    /** Fills the package stream to this length before the HMAC. The plain size does not change. */
    streamBytes?: number
}

export interface StandardBuild {
    keyBits?: number
    plain?: Buffer
    cspName?: string
}

export const ENCRYPTION_NAMESPACE = 'http://schemas.microsoft.com/office/2006/encryption'
export const PASSWORD_NAMESPACE = 'http://schemas.microsoft.com/office/2006/keyEncryptor/password'

export const DEFAULT_PLAIN = Buffer.from(Array.from({ length: 10000 }, (_, index) => (index * 7 + (index >> 8)) & 255))

function sha(hash: string, ...parts: Buffer[]): Buffer {
    const digest = createHash(hash.toLowerCase())
    for (const part of parts) digest.update(part)
    return digest.digest()
}

function le32(value: number): Buffer {
    const bytes = Buffer.alloc(4)
    bytes.writeUInt32LE(value >>> 0)
    return bytes
}

function sized(value: Buffer, length: number, filler: number): Buffer {
    const result = Buffer.alloc(length, filler)
    value.copy(result)
    return result
}

function zeroPadded(value: Buffer): Buffer {
    return sized(value, Math.ceil(value.length / 16) * 16, 0)
}

function encrypt(mode: 'cbc' | 'ecb', key: Buffer, iv: Buffer | null, data: Buffer): Buffer {
    const cipher = createCipheriv(`aes-${key.length * 8}-${mode}`, key, iv)
    cipher.setAutoPadding(false)
    return Buffer.concat([cipher.update(zeroPadded(data)), cipher.final()])
}

function iterated(hash: string, salt: Buffer, password: string, rounds: number): Buffer {
    let value = sha(hash, salt, Buffer.from(password, 'utf16le'))
    for (let round = 0; round < rounds; round++) value = sha(hash, le32(round), value)
    return value
}

function sizeField(size: number): Buffer {
    const bytes = Buffer.alloc(8)
    bytes.writeBigUInt64LE(BigInt(size))
    return bytes
}

export function buildAgile(password: string, options: AgileBuild = {}): EncryptedStreams {
    const hash = options.hash ?? 'SHA512'
    const keyBits = options.keyBits ?? 256
    const spinCount = options.spinCount ?? 1000
    const saltSize = options.saltSize ?? 16
    const plain = options.plain ?? DEFAULT_PLAIN
    const hashSize = sha(hash).length
    const keySalt = randomBytes(saltSize)
    const passwordSalt = randomBytes(saltSize)
    const packageKey = randomBytes(keyBits / 8)

    const last = iterated(hash, passwordSalt, password, spinCount)
    const passwordIv = sized(passwordSalt, 16, 0x36)
    const sealed = (blockKey: string, value: Buffer): string => {
        const key = sized(sha(hash, last, Buffer.from(blockKey, 'hex')), keyBits / 8, 0x36)
        return encrypt('cbc', key, passwordIv, value).toString('base64')
    }
    const verifier = randomBytes(saltSize)
    const verifierInput = sealed('fea7d2763b4b9e79', verifier)
    const verifierHash = sealed('d7aa0f6d3061344e', sha(hash, verifier))
    const keyValue = sealed('146e0be7abacd0d6', packageKey)

    const segments: Buffer[] = [sizeField(plain.length)]
    for (let segment = 0; segment * 4096 < plain.length; segment++) {
        const iv = sized(sha(hash, keySalt, le32(segment)), 16, 0x36)
        segments.push(encrypt('cbc', packageKey, iv, plain.subarray(segment * 4096, segment * 4096 + 4096)))
    }
    let pkg: Buffer = Buffer.concat(segments)
    if (options.streamBytes !== undefined) pkg = sized(pkg, options.streamBytes, 0x5a)

    const hmacKey = randomBytes(hashSize)
    const hmacValue = createHmac(hash.toLowerCase(), hmacKey).update(pkg).digest()
    const integrity = (blockKey: string, value: Buffer): string => {
        const iv = sized(sha(hash, keySalt, Buffer.from(blockKey, 'hex')), 16, 0x36)
        return encrypt('cbc', packageKey, iv, value).toString('base64')
    }

    const cipher = `saltSize="${saltSize}" blockSize="16" keyBits="${keyBits}" hashSize="${hashSize}" ` +
        `cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="${hash}"`
    const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
        `<encryption xmlns="${ENCRYPTION_NAMESPACE}" xmlns:p="${PASSWORD_NAMESPACE}">` +
        `<keyData ${cipher} saltValue="${keySalt.toString('base64')}"/>` +
        `<dataIntegrity encryptedHmacKey="${integrity('5fb2ad010cb9e1f6', hmacKey)}" encryptedHmacValue="${integrity('a0677f02b22c8433', hmacValue)}"/>` +
        `<keyEncryptors><keyEncryptor uri="${PASSWORD_NAMESPACE}">` +
        `<p:encryptedKey spinCount="${spinCount}" ${cipher} saltValue="${passwordSalt.toString('base64')}" ` +
        `encryptedVerifierHashInput="${verifierInput}" encryptedVerifierHashValue="${verifierHash}" encryptedKeyValue="${keyValue}"/>` +
        '</keyEncryptor></keyEncryptors></encryption>'
    return { info: agileInfo(xml), pkg }
}

export function encryptedFile(streams: EncryptedStreams, options: CfbOptions = {}): Buffer {
    return buildCfb([{ name: 'EncryptionInfo', data: streams.info }, { name: 'EncryptedPackage', data: streams.pkg }], options)
}

export function encrypted(plain: Buffer, password: string, options: AgileBuild = {}, cfb: CfbOptions = {}): Buffer {
    return encryptedFile(buildAgile(password, { ...options, plain }), cfb)
}

export function agileInfo(xml: string): Buffer {
    return Buffer.concat([Buffer.from('0400040040000000', 'hex'), Buffer.from(xml, 'utf8')])
}

export function buildStandard(password: string, options: StandardBuild = {}): EncryptedStreams {
    const keyBits = options.keyBits ?? 128
    const plain = options.plain ?? DEFAULT_PLAIN
    const salt = randomBytes(16)
    const final = sha('sha1', iterated('sha1', salt, password, 50000), le32(0))
    const half = (filler: number): Buffer => {
        const block = Buffer.alloc(64, filler)
        for (let index = 0; index < 20; index++) block[index] ^= final[index]
        return sha('sha1', block)
    }
    const key = Buffer.concat([half(0x36), half(0x5c)]).subarray(0, keyBits / 8)
    const verifier = randomBytes(16)
    const algorithm = 0x660e + (keyBits - 128) / 64
    const name = Buffer.from((options.cspName ?? 'Microsoft Enhanced RSA and AES Cryptographic Provider') + '\0', 'utf16le')
    const header = Buffer.concat([le32(0x24), le32(0), le32(algorithm), le32(0x8004), le32(keyBits), le32(0x18), le32(0), le32(0), name])
    const info = Buffer.concat([
        Buffer.from('03000200', 'hex'), le32(0x24), le32(header.length), header,
        le32(16), salt, encrypt('ecb', key, null, verifier), le32(20), encrypt('ecb', key, null, sha('sha1', verifier))
    ])
    return { info, pkg: Buffer.concat([sizeField(plain.length), encrypt('ecb', key, null, plain)]) }
}
