import { createCipheriv, createHash, randomBytes } from 'crypto'
import { CfbNode, CfbStream } from './cfb-writer'
import {
    digest, fit, HMAC_KEY_BLOCK, HMAC_VALUE_BLOCK, KEY_VALUE_BLOCK, spinPasswordHash, VERIFIER_HASH_BLOCK, VERIFIER_INPUT_BLOCK
} from './office-password'
import type { StopSignal } from './password-rules'

/** The parts of an encrypted .xlsx file with agile encryption, with the values that Excel writes: AES-256, SHA-512, 100,000 rounds. */

export const WRITE_SPIN_COUNT = 100000
export const PACKAGE_KEY_BYTES = 32
export const SALT_BYTES = 16
export const HMAC_KEY_BYTES = 64

const HASH = 'sha512'
const HASH_BYTES = 64
const ENCRYPTION_NAMESPACE = 'http://schemas.microsoft.com/office/2006/encryption'
const PASSWORD_NAMESPACE = 'http://schemas.microsoft.com/office/2006/keyEncryptor/password'
const CIPHER_ATTRIBUTES = `saltSize="${SALT_BYTES}" blockSize="16" keyBits="${PACKAGE_KEY_BYTES * 8}" hashSize="${HASH_BYTES}" ` +
    'cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"'

export interface SealedPasswordKey {
    salt: Buffer
    verifierInput: Buffer
    verifierHash: Buffer
    keyValue: Buffer
}

function encrypt(key: Buffer, iv: Buffer, data: Buffer): Buffer {
    const cipher = createCipheriv('aes-256-cbc', key, iv)
    cipher.setAutoPadding(false)
    const result = cipher.update(data)
    cipher.final()
    return result
}

/** Encrypts the package key with keys from the password. It gives the event loop a turn after each slice of the rounds. */
export async function sealPackageKey(password: string, packageKey: Buffer, stop: StopSignal): Promise<SealedPasswordKey> {
    const salt = randomBytes(SALT_BYTES)
    const last = await spinPasswordHash(HASH, salt, password, WRITE_SPIN_COUNT, stop)
    const seal = (blockKey: Buffer, value: Buffer): Buffer => {
        const key = fit(digest(HASH, last, blockKey), PACKAGE_KEY_BYTES)
        const result = encrypt(key, salt, value)
        key.fill(0)
        return result
    }
    const verifier = randomBytes(SALT_BYTES)
    try {
        return {
            salt,
            verifierInput: seal(VERIFIER_INPUT_BLOCK, verifier),
            verifierHash: seal(VERIFIER_HASH_BLOCK, createHash(HASH).update(verifier).digest()),
            keyValue: seal(KEY_VALUE_BLOCK, packageKey)
        }
    } finally {
        verifier.fill(0)
        last.fill(0)
    }
}

/** The `EncryptionInfo` stream. Its length does not depend on the values. */
export function encryptionInfo(passwordKey: SealedPasswordKey, packageKey: Buffer, keySalt: Buffer, hmacKey: Buffer, hmacValue: Buffer): Buffer {
    const integrity = (blockKey: Buffer, value: Buffer): string =>
        encrypt(packageKey, fit(digest(HASH, keySalt, blockKey), 16), value).toString('base64')
    const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
        `<encryption xmlns="${ENCRYPTION_NAMESPACE}" xmlns:p="${PASSWORD_NAMESPACE}">` +
        `<keyData ${CIPHER_ATTRIBUTES} saltValue="${keySalt.toString('base64')}"/>` +
        `<dataIntegrity encryptedHmacKey="${integrity(HMAC_KEY_BLOCK, hmacKey)}" encryptedHmacValue="${integrity(HMAC_VALUE_BLOCK, hmacValue)}"/>` +
        `<keyEncryptors><keyEncryptor uri="${PASSWORD_NAMESPACE}">` +
        `<p:encryptedKey spinCount="${WRITE_SPIN_COUNT}" ${CIPHER_ATTRIBUTES} saltValue="${passwordKey.salt.toString('base64')}" ` +
        `encryptedVerifierHashInput="${passwordKey.verifierInput.toString('base64')}" ` +
        `encryptedVerifierHashValue="${passwordKey.verifierHash.toString('base64')}" ` +
        `encryptedKeyValue="${passwordKey.keyValue.toString('base64')}"/>` +
        '</keyEncryptor></keyEncryptors></encryption>'
    return Buffer.concat([Buffer.from('0400040040000000', 'hex'), Buffer.from(xml, 'utf8')])
}

function numbers(...values: number[]): Buffer {
    const result = Buffer.alloc(values.length * 4)
    for (let index = 0; index < values.length; index++) result.writeUInt32LE(values[index], index * 4)
    return result
}

/** The length in bytes, the text in UTF-16LE and zeros up to a multiple of 4 [MS-OFFCRYPTO 2.1.2]. */
function sizedText(text: string): Buffer {
    const bytes = text.length * 2
    const result = Buffer.alloc(4 + Math.ceil(bytes / 4) * 4)
    result.writeUInt32LE(bytes, 0)
    result.write(text, 4, 'utf16le')
    return result
}

function stream(name: string, ...parts: Buffer[]): CfbStream {
    const data = Buffer.concat(parts)
    return { name, size: data.length, chunks: () => [data] }
}

/** The storage `\x06DataSpaces` [MS-OFFCRYPTO 2.3.4]. It is the same in each file. */
export function dataSpaces(): CfbNode {
    const versions = numbers(1, 1, 1)
    const space = 'StrongEncryptionDataSpace'
    const transform = 'StrongEncryptionTransform'
    const packageName = sizedText('EncryptedPackage')
    const spaceName = sizedText(space)
    return {
        name: '\x06DataSpaces',
        children: [
            stream('Version', sizedText('Microsoft.Container.DataSpaces'), versions),
            stream('DataSpaceMap', numbers(8, 1, 12 + packageName.length + spaceName.length, 1, 0), packageName, spaceName),
            { name: 'DataSpaceInfo', children: [stream(space, numbers(8, 1), sizedText(transform))] },
            {
                name: 'TransformInfo',
                children: [{
                    name: transform,
                    children: [stream('\x06Primary', numbers(88, 1), sizedText('{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}'),
                        sizedText('Microsoft.Container.EncryptionTransform'), versions, numbers(0, 16, 0, 4))]
                }]
            }
        ]
    }
}
