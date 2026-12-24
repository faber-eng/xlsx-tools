import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { inspect } from 'util'
import { AgileEncryption, EncryptionInfo, packagePlainSize, parseEncryptionInfo, StandardEncryption } from '../src/encryption-info'
import { unlockPackage } from '../src/office-password'
import { XlsxReadError } from '../src/xlsx-read-error'
import { agileInfo, buildAgile, buildStandard, ENCRYPTION_NAMESPACE, PASSWORD_NAMESPACE } from './support/build-encrypted'

const OPEN = { closed: false }

function codeOf(run: () => unknown): string {
    try {
        run()
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, String(error))
        return error.code
    }
    return 'OK'
}

function parses(info: Buffer): string {
    return codeOf(() => parseEncryptionInfo(info))
}

const base64 = (bytes: number): string => Buffer.alloc(bytes, 1).toString('base64')

type Attributes = Record<string, string | number | undefined>

function cipher(changes: Attributes = {}): Attributes {
    const all: Attributes = {
        saltSize: 16, blockSize: 16, keyBits: 256, hashSize: 64, cipherAlgorithm: 'AES', cipherChaining: 'ChainingModeCBC', hashAlgorithm: 'SHA512',
        ...changes
    }
    if (all.saltValue === undefined && !('saltValue' in changes)) all.saltValue = base64(Number(all.saltSize ?? 16))
    return all
}

function element(name: string, attributes: Attributes, content = ''): string {
    let text = `<${name}`
    for (const [key, value] of Object.entries(attributes)) {
        if (value !== undefined) text += ` ${key}="${value}"`
    }
    return content === '' ? `${text}/>` : `${text}>${content}</${name}>`
}

interface Parts {
    keyData?: Attributes
    integrity?: Attributes
    key?: Attributes
    keyDataElements?: string
    integrityElements?: string
    encryptors?: string
    tail?: string
}

function passwordEncryptor(changes: Attributes = {}): string {
    const key = element('p:encryptedKey', {
        spinCount: 1000, ...cipher(changes), encryptedVerifierHashInput: base64(16), encryptedVerifierHashValue: base64(64), encryptedKeyValue: base64(32), ...changes
    })
    return `<keyEncryptor uri="${PASSWORD_NAMESPACE}">${key}</keyEncryptor>`
}

function xml(parts: Parts = {}): string {
    const keyData = parts.keyDataElements ?? element('keyData', cipher(parts.keyData))
    const integrity = parts.integrityElements ?? element('dataIntegrity', { encryptedHmacKey: base64(64), encryptedHmacValue: base64(64), ...parts.integrity })
    const encryptors = parts.encryptors ?? passwordEncryptor(parts.key)
    return `<encryption xmlns="${ENCRYPTION_NAMESPACE}" xmlns:p="${PASSWORD_NAMESPACE}">${keyData}${integrity}<keyEncryptors>${encryptors}</keyEncryptors></encryption>${parts.tail ?? ''}`
}

const agile = (parts: Parts = {}): string => parses(agileInfo(xml(parts)))

const bytes = (hex: string): Buffer => Buffer.from(hex.replace(/\s/g, ''), 'hex')

const EXAMPLE_3_8 = bytes(
    '0300020024000000a400000024000000000000000e6600000480000080000000' +
    '18000000e0bc3b07000000004d006900630072006f0073006f00660074002000' +
    '45006e00680061006e006300650064002000520053004100200061006e006400' +
    '20004100450053002000430072007900700074006f0067007200610070006800' +
    '690063002000500072006f007600690064006500720020002800500072006f00' +
    '74006f0074007900700065002900000010000000922550f6b64ffe5bd396df5e' +
    'e917da3abf86e18f649d17d0a541d945cefd960c1400000012ffdc88a1bd2623' +
    '5932271f730b8f794e45dab3ab0804f40bb95046d3914184'
)

const EXAMPLE_3_11 = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password">' +
    '<keyData saltSize="16" blockSize="16" keyBits="128" hashSize="20" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA1" saltValue="/a4iWqPyIvE2cUolJMKrIw=="/>' +
    '<dataIntegrity encryptedHmacKey="uwpAEFW1hQyD2O01kz1lhjevNw0ECyAA0u2OxDygsfY=" encryptedHmacValue="uf6HbJjtryJOjSFqrkqkNQY9NjNQUPI+xck8Q8y4mko="/>' +
    '<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">' +
    '<p:encryptedKey spinCount="100000" saltSize="16" blockSize="16" keyBits="128" hashSize="20" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA1" ' +
    'saltValue="pps6B1bmqCFXgopsm1rWnQ==" encryptedVerifierHashInput="JYU4Q0u2BhqzQA5D4J/voA==" encryptedVerifierHashValue="eB2jX5mvhBJ+9O7ffC+6X2Mydz2glHOXx0T9Pn6nK+w=" ' +
    'encryptedKeyValue="2F86HG+xV3nGa27DElgqgw=="/></keyEncryptor></keyEncryptors></encryption>'

test('[MS-OFFCRYPTO] 3.8: the EncryptionInfo stream of standard encryption', () => {
    const info = parseEncryptionInfo(EXAMPLE_3_8) as StandardEncryption
    assert.equal(info.kind, 'standard')
    assert.equal(info.keyBytes, 16)
    assert.deepEqual(info.salt, bytes('92 25 50 F6 B6 4F FE 5B D3 96 DF 5E E9 17 DA 3A'))
    assert.deepEqual(info.verifier, bytes('BF 86 E1 8F 64 9D 17 D0 A5 41 D9 45 CE FD 96 0C'))
    assert.deepEqual(info.verifierHash, bytes('12 FF DC 88 A1 BD 26 23 59 32 27 1F 73 0B 8F 79 4E 45 DA B3 AB 08 04 F4 0B B9 50 46 D3 91 41 84'))
})

test('[MS-OFFCRYPTO] 3.11: the password key encryptor of agile encryption', () => {
    for (const text of [EXAMPLE_3_11, EXAMPLE_3_11.replace(/"SHA1"/g, '"SHA-1"')]) {
        const info = parseEncryptionInfo(agileInfo(text)) as AgileEncryption
        assert.equal(info.kind, 'agile')
        assert.deepEqual([info.keyData.hash, info.keyData.hashSize, info.keyData.keyBytes], ['sha1', 20, 16])
        assert.equal(info.keyData.salt.toString('base64'), '/a4iWqPyIvE2cUolJMKrIw==')
        assert.equal(info.passwordKey.spinCount, 100000)
        assert.equal(info.passwordKey.salt.toString('base64'), 'pps6B1bmqCFXgopsm1rWnQ==')
        assert.equal(info.passwordKey.verifierInput.toString('base64'), 'JYU4Q0u2BhqzQA5D4J/voA==')
        assert.equal(info.passwordKey.verifierHash.length, 32)
        assert.equal(info.passwordKey.keyValue.toString('base64'), '2F86HG+xV3nGa27DElgqgw==')
        assert.equal(info.encryptedHmacKey.length, 32)
        assert.equal(info.encryptedHmacValue.toString('base64'), 'uf6HbJjtryJOjSFqrkqkNQY9NjNQUPI+xck8Q8y4mko=')
    }
})

test('the version selects the form of EncryptionInfo', () => {
    const version = (major: number, minor: number, rest: Buffer): Buffer => {
        const info = Buffer.concat([Buffer.alloc(4), rest])
        info.writeUInt16LE(major, 0)
        info.writeUInt16LE(minor, 2)
        return info
    }
    const standard = EXAMPLE_3_8.subarray(4)
    for (const major of [2, 3, 4]) assert.equal(parses(version(major, 2, standard)), 'OK')
    for (const [major, minor] of [[1, 2], [5, 2], [3, 3], [4, 3], [1, 1], [4, 5]]) assert.equal(parses(version(major, minor, standard)), 'UNSUPPORTED')
    for (let length = 0; length < 8; length++) assert.equal(parses(EXAMPLE_3_8.subarray(0, length)), 'BAD_ZIP')
    const reserved = agileInfo(xml())
    reserved[4] = 0
    assert.equal(parses(reserved), 'BAD_ZIP')
})

test('the stream has at most 65,536 bytes', () => {
    const padded = (size: number): Buffer => {
        const short = xml()
        const filler = size - agileInfo(short).length - 7
        return agileInfo(xml({ tail: `<!--${'x'.repeat(filler)}-->` }))
    }
    for (const size of [65535, 65536]) {
        assert.equal(padded(size).length, size)
        assert.equal(parses(padded(size)), 'OK')
    }
    assert.equal(padded(65537).length, 65537)
    assert.equal(parses(padded(65537)), 'LIMIT')
})

test('16 key encryptors at most, and exactly one with a password', () => {
    const other = '<keyEncryptor uri="urn:other"><c:encryptedKey xmlns:c="urn:certificate" encryptedKeyValue="x"/></keyEncryptor>'
    const count = (total: number): string => agile({ encryptors: other.repeat(total - 1) + passwordEncryptor() })
    assert.equal(count(15), 'OK')
    assert.equal(count(16), 'OK')
    assert.equal(count(17), 'LIMIT')
    assert.equal(agile({ encryptors: other }), 'UNSUPPORTED')
    assert.equal(agile({ encryptors: '' }), 'UNSUPPORTED')
    assert.equal(agile({ encryptors: passwordEncryptor() + passwordEncryptor() }), 'BAD_ZIP')
})

test('the spin count has a limit of 1,000,000, and the message gives it', () => {
    assert.equal(agile({ key: { spinCount: 999999 } }), 'OK')
    assert.equal(agile({ key: { spinCount: 1000000 } }), 'OK')
    assert.equal(agile({ key: { spinCount: 1000001 } }), 'LIMIT')
    assert.equal(agile({ key: { spinCount: 0 } }), 'OK')
    for (const spinCount of ['-1', '1e3', ' 5', '', 'x']) assert.equal(agile({ key: { spinCount } }), 'BAD_ZIP', spinCount)
    assert.throws(() => parseEncryptionInfo(agileInfo(xml({ key: { spinCount: 5000000 } }))), { message: 'The file asks for 5000000 key rounds. The limit is 1000000.' })
    assert.equal(agile({ key: { spinCount: '9'.repeat(30000) } }), 'LIMIT')
})

test('the salt has 1 to 64 bytes and the declared length', () => {
    for (const part of ['keyData', 'key'] as const) {
        const salt = (saltSize: number, real = saltSize): string => agile({
            [part]: { saltSize, saltValue: base64(real), encryptedVerifierHashInput: part === 'key' ? base64(64) : undefined }
        })
        assert.equal(salt(0), 'BAD_ZIP')
        for (const size of [1, 63, 64]) assert.equal(salt(size), 'OK', `${part} ${size}`)
        assert.equal(salt(65), 'UNSUPPORTED')
        assert.equal(salt(16, 15), 'BAD_ZIP')
        assert.equal(salt(16, 17), 'BAD_ZIP')
    }
})

test('key bits, block size, names and hash size', () => {
    for (const part of ['keyData', 'key'] as const) {
        const changed = (changes: Attributes): string => agile({ [part]: changes })
        for (const keyBits of [128, 192, 256]) assert.equal(changed({ keyBits }), 'OK')
        for (const keyBits of [127, 129, 191, 193, 255, 257, 0]) assert.equal(changed({ keyBits }), 'UNSUPPORTED', String(keyBits))
        for (const blockSize of [15, 17]) assert.equal(changed({ blockSize }), 'UNSUPPORTED')
        for (const [name, size] of [['SHA1', 20], ['SHA-1', 20], ['SHA256', 32], ['SHA-256', 32], ['SHA384', 48], ['SHA-384', 48], ['SHA512', 64], ['SHA-512', 64]] as const) {
            assert.equal(changed({ hashAlgorithm: name, hashSize: size }), 'OK', name)
            assert.equal(changed({ hashAlgorithm: name, hashSize: size - 1 }), 'BAD_ZIP', name)
            assert.equal(changed({ hashAlgorithm: name, hashSize: size + 1 }), 'BAD_ZIP', name)
        }
        for (const hashAlgorithm of ['MD5', 'sha512', 'SHA224', 'RIPEMD-160', '']) assert.equal(changed({ hashAlgorithm }), 'UNSUPPORTED', hashAlgorithm)
        for (const cipherAlgorithm of ['RC2', 'DES', '3DES', 'aes']) assert.equal(changed({ cipherAlgorithm }), 'UNSUPPORTED')
        assert.equal(changed({ cipherChaining: 'ChainingModeCFB' }), 'UNSUPPORTED')
        for (const missing of ['saltSize', 'blockSize', 'keyBits', 'hashSize', 'cipherAlgorithm', 'cipherChaining', 'hashAlgorithm', 'saltValue']) {
            assert.equal(changed({ [missing]: undefined }), 'BAD_ZIP', missing)
        }
    }
})

test('the name in the message has at most 64 characters', () => {
    assert.throws(() => parseEncryptionInfo(agileInfo(xml({ keyData: { cipherAlgorithm: 'A'.repeat(5000) } }))), {
        message: `The file uses the encryption "${'A'.repeat(64)}". The reader opens AES files of Excel 2007 and later.`
    })
})

test('the encrypted values have 16 to 128 bytes, a multiple of 16', () => {
    const fields: [keyof Parts, string][] = [
        ['integrity', 'encryptedHmacKey'], ['integrity', 'encryptedHmacValue'],
        ['key', 'encryptedVerifierHashInput'], ['key', 'encryptedVerifierHashValue'], ['key', 'encryptedKeyValue']
    ]
    for (const [part, name] of fields) {
        const sized = (size: number): string => agile({ [part]: { [name]: base64(size) } })
        for (const size of [112, 128]) assert.equal(sized(size), 'OK', `${name} ${size}`)
        for (const size of [0, 15, 17, 127, 129, 144, 30000]) assert.equal(sized(size), 'BAD_ZIP', `${name} ${size}`)
        for (const value of ['AAAAAAAAAAAAAAAAAAAAAA=*', 'AAAA AAAAAAAAAAAAAAAA==', 'AAAAAAAAAAAAAAAAAAAAAA', undefined]) {
            assert.equal(agile({ [part]: { [name]: value } }), 'BAD_ZIP', `${name} ${value}`)
        }
    }
})

test('each encrypted value is long enough for its plain value', () => {
    const sha1 = { hashAlgorithm: 'SHA1', hashSize: 20 }
    assert.equal(agile({ key: { saltSize: 17, saltValue: base64(17), encryptedVerifierHashInput: base64(16) } }), 'BAD_ZIP')
    assert.equal(agile({ key: { saltSize: 17, saltValue: base64(17), encryptedVerifierHashInput: base64(32) } }), 'OK')
    assert.equal(agile({ key: { encryptedVerifierHashValue: base64(48) } }), 'BAD_ZIP')
    assert.equal(agile({ key: { ...sha1, encryptedVerifierHashValue: base64(16) } }), 'BAD_ZIP')
    assert.equal(agile({ key: { ...sha1, encryptedVerifierHashValue: base64(32) } }), 'OK')
    assert.equal(agile({ key: { encryptedKeyValue: base64(16) } }), 'BAD_ZIP')
    assert.equal(agile({ keyData: { keyBits: 128 }, key: { encryptedKeyValue: base64(16) } }), 'OK')
    assert.equal(agile({ integrity: { encryptedHmacKey: base64(48) } }), 'BAD_ZIP')
    assert.equal(agile({ integrity: { encryptedHmacValue: base64(48) } }), 'BAD_ZIP')
})

test('the structure of the XML', () => {
    assert.equal(agile({ integrityElements: '' }), 'BAD_ZIP')
    assert.equal(agile({ keyDataElements: '' }), 'BAD_ZIP')
    assert.equal(agile({ keyDataElements: element('keyData', cipher()).repeat(2) }), 'BAD_ZIP')
    assert.equal(agile({ integrityElements: element('dataIntegrity', { encryptedHmacKey: base64(64), encryptedHmacValue: base64(64) }).repeat(2) }), 'BAD_ZIP')
    assert.equal(agile({ tail: '<encryption/>' }), 'BAD_ZIP')
    assert.equal(agile({ keyDataElements: element('keyData', cipher(), '<a/>') + '<unknown><keyData/></unknown>' }), 'OK')
    assert.equal(parses(agileInfo('<!DOCTYPE encryption [<!ENTITY a "b">]>' + xml())), 'BAD_ZIP')
    assert.equal(parses(agileInfo(xml().replace(ENCRYPTION_NAMESPACE, 'urn:other'))), 'BAD_ZIP')
    assert.equal(parses(agileInfo('')), 'BAD_ZIP')
    assert.equal(parses(agileInfo(xml().slice(0, -5))), 'BAD_ZIP')
    assert.equal(parses(agileInfo('<a>'.repeat(300))), 'BAD_ZIP')
})

function standardWith(change: (info: Buffer) => Buffer | void): string {
    const info = Buffer.from(EXAMPLE_3_8)
    return parses(change(info) ?? info)
}

function withHeaderSize(size: number): Buffer {
    const header = Buffer.alloc(size)
    EXAMPLE_3_8.copy(header, 0, 12, 12 + Math.min(size, 164))
    const info = Buffer.concat([EXAMPLE_3_8.subarray(0, 12), header, EXAMPLE_3_8.subarray(176)])
    info.writeUInt32LE(size, 8)
    return info
}

test('the header of standard encryption has 32 to 1,024 bytes inside the stream', () => {
    for (const size of [32, 33, 1023, 1024]) assert.equal(parses(withHeaderSize(size)), 'OK', String(size))
    for (const size of [31, 1025]) assert.equal(parses(withHeaderSize(size)), 'BAD_ZIP', String(size))
    const rest = EXAMPLE_3_8.length - 12
    assert.equal(standardWith(info => void info.writeUInt32LE(rest - 72, 8)), 'OK')
    assert.equal(standardWith(info => void info.writeUInt32LE(rest - 71, 8)), 'BAD_ZIP')
    assert.equal(standardWith(info => void info.writeUInt32LE(rest + 1, 8)), 'BAD_ZIP')
    assert.equal(standardWith(info => void info.writeUInt32LE(0xffffffff, 8)), 'BAD_ZIP')
    assert.equal(standardWith(info => info.subarray(0, info.length - 1)), 'BAD_ZIP')
    assert.equal(standardWith(info => info.subarray(0, 11)), 'BAD_ZIP')
})

test('standard encryption reads AES with SHA-1 only', () => {
    const set = (at: number, value: number): string => standardWith(info => void info.writeUInt32LE(value, at))
    for (const flags of [0x04, 0x20, 0x00, 0x34, 0x10]) assert.equal(set(12, flags), 'UNSUPPORTED', String(flags))
    assert.equal(set(12, 0x2c), 'OK')
    for (const algorithm of [0x660d, 0x6611, 0x6801, 0x660f, 0]) assert.equal(set(20, algorithm), 'UNSUPPORTED', String(algorithm))
    assert.equal(set(24, 0), 'OK')
    for (const hash of [0x8003, 0x800c]) assert.equal(set(24, hash), 'UNSUPPORTED')
    for (const keyBits of [127, 129, 192, 0]) assert.equal(set(28, keyBits), 'UNSUPPORTED', String(keyBits))
    for (const size of [15, 17]) assert.equal(set(176, size), 'BAD_ZIP')
    for (const size of [19, 21]) assert.equal(set(212, size), 'BAD_ZIP')
})

test('the plain size is 22 bytes or more and fits the encrypted stream', () => {
    const size = (plain: bigint, streamBytes: number): string => codeOf(() => {
        const start = Buffer.alloc(8)
        start.writeBigUInt64LE(plain)
        assert.equal(packagePlainSize(start, streamBytes), Number(plain))
    })
    assert.equal(size(21n, 1000), 'BAD_ZIP')
    assert.equal(size(22n, 1000), 'OK')
    assert.equal(size(23n, 1000), 'OK')
    for (const stream of [8 + 4096, 8 + 4096 + 15]) {
        assert.equal(size(4095n, stream), 'OK')
        assert.equal(size(4096n, stream), 'OK')
        assert.equal(size(4097n, stream), 'BAD_ZIP')
    }
    assert.equal(size(2n ** 63n, 1000), 'BAD_ZIP')
    assert.equal(size(2n ** 64n - 1n, 1000), 'BAD_ZIP')
    assert.equal(size(22n, 7), 'BAD_ZIP')
    assert.equal(codeOf(() => packagePlainSize(Buffer.alloc(7), 1000)), 'BAD_ZIP')
})

async function outcome(info: Buffer, password: string): Promise<string> {
    try {
        const parsed: EncryptionInfo = parseEncryptionInfo(info)
        await unlockPackage(parsed, password, OPEN)
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, inspect(error))
        return error.code
    }
    return 'OK'
}

test('one changed byte of agile EncryptionInfo gives XlsxReadError or the same open', async () => {
    const { info } = buildAgile('secret', { spinCount: 10, hash: 'SHA1', keyBits: 128 })
    const codes = new Set<string>()
    for (let at = 0; at < info.length; at++) {
        for (const mask of [0x01, 0x80]) {
            const changed = Buffer.from(info)
            changed[at] ^= mask
            codes.add(await outcome(changed, 'secret'))
        }
    }
    for (const code of ['BAD_ZIP', 'UNSUPPORTED', 'WRONG_PASSWORD']) assert.ok(codes.has(code), code)
})

test('one changed byte of standard EncryptionInfo gives XlsxReadError or the same open', async () => {
    const { info } = buildStandard('secret', { cspName: 'AES' })
    const codes = new Set<string>()
    for (let at = 0; at < info.length; at++) {
        const changed = Buffer.from(info)
        changed[at] ^= 0x01
        codes.add(await outcome(changed, 'secret'))
    }
    for (const code of ['OK', 'BAD_ZIP', 'UNSUPPORTED', 'WRONG_PASSWORD']) assert.ok(codes.has(code), code)
})
