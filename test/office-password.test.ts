import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { createHash, createHmac, timingSafeEqual } from 'crypto'
import { inspect } from 'util'
import { AgileEncryption, packagePlainSize, parseEncryptionInfo } from '../src/encryption-info'
import { clearPackageKey, decryptSegments, PackageKey, segmentIv, spinPasswordHash, unlockPackage } from '../src/office-password'
import { checkPassword, FIXED_PASSWORD, passwordsToTry } from '../src/password-rules'
import { XlsxReadError } from '../src/xlsx-read-error'
import { agileInfo, buildAgile, buildStandard, DEFAULT_PLAIN, EncryptedStreams } from './support/build-encrypted'

const OPEN = { closed: false }
const PASSWORDS = ['secret', 'ä€', 'pass \u{1F600} word']

async function open(streams: EncryptedStreams, password: string | undefined): Promise<PackageKey> {
    return unlockPackage(parseEncryptionInfo(streams.info), password, OPEN)
}

function plainOf(key: PackageKey, pkg: Buffer): Buffer {
    const size = packagePlainSize(pkg.subarray(0, 8), pkg.length)
    return decryptSegments(key, pkg.subarray(8, 8 + Math.ceil(size / 16) * 16), 0).subarray(0, size)
}

function hmacMatches(key: PackageKey, pkg: Buffer): boolean {
    assert.ok(key.kind === 'agile')
    return timingSafeEqual(createHmac(key.hash, key.hmacKey).update(pkg).digest(), key.hmacValue)
}

async function codeOf(run: () => Promise<unknown>): Promise<string> {
    try {
        await run()
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, inspect(error))
        return error.code
    }
    return 'OK'
}

test('agile: each hash and each key size opens with its password', async () => {
    for (const hash of ['SHA1', 'SHA256', 'SHA384', 'SHA512']) {
        for (const keyBits of [128, 192, 256]) {
            for (const password of PASSWORDS) {
                const streams = buildAgile(password, { hash, keyBits, spinCount: 100 })
                const key = await open(streams, password)
                assert.deepEqual(plainOf(key, streams.pkg), DEFAULT_PLAIN, `${hash} ${keyBits} ${password}`)
                assert.ok(hmacMatches(key, streams.pkg), `${hash} ${keyBits} ${password}`)
            }
        }
    }
})

test('agile: salts that are not a multiple of 16 bytes', async () => {
    for (const saltSize of [1, 15, 17, 64]) {
        const streams = buildAgile('secret', { saltSize, spinCount: 10 })
        const key = await open(streams, 'secret')
        assert.deepEqual(plainOf(key, streams.pkg), DEFAULT_PLAIN, String(saltSize))
        assert.ok(hmacMatches(key, streams.pkg))
    }
})

test('agile: spin counts around one slice, and the count of Excel', async () => {
    for (const spinCount of [0, 1, 4095, 4096, 4097, 8192, 100000]) {
        const streams = buildAgile('secret', { spinCount })
        assert.deepEqual(plainOf(await open(streams, 'secret'), streams.pkg), DEFAULT_PLAIN, String(spinCount))
    }
})

test('standard: AES with 128, 192 and 256 bits opens with its password', async () => {
    for (const keyBits of [128, 192, 256]) {
        for (const password of PASSWORDS) {
            const streams = buildStandard(password, { keyBits })
            assert.deepEqual(plainOf(await open(streams, password), streams.pkg), DEFAULT_PLAIN, `${keyBits} ${password}`)
        }
    }
})

test('each segment can be decrypted alone', async () => {
    const plain = Buffer.alloc(3 * 4096 + 100, 7)
    for (const streams of [buildAgile('secret', { plain, spinCount: 10 }), buildStandard('secret', { plain })]) {
        const key = await open(streams, 'secret')
        const body = streams.pkg.subarray(8)
        for (let segment = 0; segment < 4; segment++) {
            const part = decryptSegments(key, body.subarray(segment * 4096, (segment + 1) * 4096), segment)
            assert.deepEqual(part.subarray(0, Math.min(4096, plain.length - segment * 4096)), plain.subarray(segment * 4096, (segment + 1) * 4096))
        }
        assert.deepEqual(decryptSegments(key, body.subarray(4096, 3 * 4096), 1), plain.subarray(4096, 3 * 4096))
        assert.equal(decryptSegments(key, Buffer.alloc(0), 0).length, 0)
        assert.throws(() => decryptSegments(key, body.subarray(0, 17), 0), XlsxReadError)
        clearPackageKey(key)
        assert.ok(key.key.every(byte => byte === 0))
    }
})

test('the IV of a segment is the cut or filled hash of the salt and the number', () => {
    const salt = Buffer.alloc(16, 3)
    for (const hash of ['sha1', 'sha512'] as const) {
        const expected = createHash(hash).update(salt).update(Buffer.from([2, 1, 0, 0])).digest().subarray(0, 16)
        assert.deepEqual(segmentIv(hash, salt, 258), expected)
    }
})

test('the fixed password is tried after the password of the user, up to 100,000 rounds', () => {
    assert.deepEqual(passwordsToTry(99999, undefined), [FIXED_PASSWORD])
    assert.deepEqual(passwordsToTry(100000, 'a'), ['a', FIXED_PASSWORD])
    assert.deepEqual(passwordsToTry(100001, 'a'), ['a'])
    assert.deepEqual(passwordsToTry(100001, undefined), [])
    assert.deepEqual(passwordsToTry(100000, FIXED_PASSWORD), [FIXED_PASSWORD])
})

test('a file with the fixed password opens without a password and after a wrong one', async () => {
    const streams = buildAgile(FIXED_PASSWORD, { spinCount: 100000 })
    for (const password of [undefined, 'wrong', FIXED_PASSWORD]) assert.deepEqual(plainOf(await open(streams, password), streams.pkg), DEFAULT_PLAIN)
    const standard = buildStandard(FIXED_PASSWORD)
    assert.deepEqual(plainOf(await open(standard, undefined), standard.pkg), DEFAULT_PLAIN)
    const slow = buildAgile(FIXED_PASSWORD, { spinCount: 100001 })
    assert.equal(await codeOf(() => open(slow, undefined)), 'ENCRYPTED')
    assert.equal(await codeOf(() => open(slow, 'wrong')), 'WRONG_PASSWORD')
    assert.equal(await codeOf(() => open(slow, FIXED_PASSWORD)), 'OK')
})

test('no password gives ENCRYPTED, and a wrong one gives WRONG_PASSWORD', async () => {
    for (const streams of [buildAgile('secret'), buildStandard('secret')]) {
        await assert.rejects(open(streams, undefined), { code: 'ENCRYPTED', message: 'The file has a password. Give it with the option "password".' })
        for (const password of ['Secret', 'secret ', 'secre']) await assert.rejects(open(streams, password), { code: 'WRONG_PASSWORD', message: 'The password is wrong.' })
    }
})

test('a password with one and with two characters for é are different', async () => {
    const streams = buildAgile('\u00e9')
    assert.equal(await codeOf(() => open(streams, '\u00e9')), 'OK')
    assert.equal(await codeOf(() => open(streams, 'e\u0301')), 'WRONG_PASSWORD')
})

test('a password has 1 to 255 UTF-16 units and no lone surrogate', async () => {
    for (const password of ['a', 'a'.repeat(254), 'a'.repeat(255), '\u{1F600}'.repeat(127) + 'a']) checkPassword(password)
    for (const password of ['', 'a'.repeat(256), '\u{1F600}'.repeat(128), 'a\ud800', '\udc00a', '\udc00\ud800', undefined, null, 5, Buffer.from('a'), ['a']]) {
        assert.throws(() => checkPassword(password), TypeError, inspect(password))
    }
    const longest = 'ä'.repeat(255)
    for (const streams of [buildAgile(longest), buildStandard(longest)]) assert.equal(await codeOf(() => open(streams, longest)), 'OK')
    await assert.rejects(open(buildAgile('a'), 'a'.repeat(256)), TypeError)
    await assert.rejects(open(buildAgile('a'), ''), TypeError)
})

test('the key rounds give the event loop a turn after each slice of 4,096', async () => {
    let turns = 0
    let running = true
    const count = (): void => {
        turns++
        if (running) setImmediate(count)
    }
    setImmediate(count)
    await spinPasswordHash('sha1', Buffer.alloc(16), 'secret', 10 * 4096, OPEN)
    running = false
    assert.ok(turns >= 9, `${turns} turns`)
})

test('a close during the key rounds gives CLOSED at the next slice', async () => {
    const stop = { closed: false }
    let checks = 0
    const counted = { get closed(): boolean { checks++; return stop.closed } }
    setImmediate(() => { stop.closed = true })
    assert.equal(await codeOf(() => spinPasswordHash('sha512', Buffer.alloc(16), 'secret', 1000000, counted)), 'CLOSED')
    assert.ok(checks <= 4, `${checks} checks`)
    assert.equal(await codeOf(() => spinPasswordHash('sha1', Buffer.alloc(16), 'secret', 1, { closed: true })), 'CLOSED')
    assert.equal(await codeOf(() => unlockPackage(parseEncryptionInfo(buildStandard('a').info), 'a', { closed: true })), 'CLOSED')
})

test('no error of this unit holds the password', async () => {
    const password = 'Zq9#-the-secret-€'
    const forms = [password, 'Zq9#-the-secret', password.substring(4)]
    for (const encoding of ['utf8', 'utf16le'] as const) {
        const bytes = Buffer.from(password, encoding)
        forms.push(bytes.toString('hex'), bytes.toString('base64').substring(0, 16))
    }
    const errors: unknown[] = []
    const collect = async (run: () => unknown): Promise<void> => {
        try {
            await run()
        } catch (error) {
            errors.push(error)
            return
        }
        assert.fail('no error')
    }
    const streams = buildAgile('other')
    const info = parseEncryptionInfo(streams.info) as AgileEncryption
    await collect(() => unlockPackage(info, password, OPEN))
    await collect(() => open(buildStandard('other'), password))
    await collect(() => unlockPackage(info, password, { closed: true }))
    const stop = { closed: false }
    setImmediate(() => { stop.closed = true })
    await collect(() => spinPasswordHash('sha1', Buffer.alloc(16), password, 1000000, stop))
    await collect(() => checkPassword(password + 'a'.repeat(255)))
    await collect(() => checkPassword(password + '\ud800'))
    await collect(() => checkPassword([password]))
    await collect(() => unlockPackage(info, password + '\udc00', OPEN))
    await collect(() => parseEncryptionInfo(agileInfo('<broken')))
    const own = buildAgile(password)
    const opened = await open(own, password)
    await collect(() => decryptSegments(opened, own.pkg.subarray(8, 25), 0))
    for (const error of errors) {
        assert.ok(error instanceof XlsxReadError || error instanceof TypeError, inspect(error))
        assert.equal((error as Error & { cause?: unknown }).cause, undefined)
        const everything = inspect(error, { showHidden: true, depth: 10 }) + (error as Error).stack + (error as Error).message
        for (const form of forms) assert.ok(!everything.includes(form), everything)
    }
    assert.equal(errors.length, 10)
})
