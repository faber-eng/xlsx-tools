import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { parseEncryptionInfo } from '../src/encryption-info'
import { unlockPackage } from '../src/office-password'
import { XlsxReadError } from '../src/xlsx-read-error'
import { agileInfo, buildAgile, buildStandard } from './support/build-encrypted'

const ITERATIONS = Number(process.env.ENCRYPTION_FUZZ_ITERATIONS ?? 2000)
const SEED = Number(process.env.ENCRYPTION_FUZZ_SEED ?? 0x0ff1ce)
const MUTANT_PROCESSOR_LIMIT_MS = 5000
const MUTANT_HEAP_LIMIT = 64 * 1024 * 1024
const MAX_FUZZ_SPIN = 1000
/** The rounds of standard encryption are fixed, so only some of its mutants derive a key. */
const STANDARD_UNLOCK_EVERY = 40
const SHOWN_FAILURES = 5
const OPEN = { closed: false }

class Prng {
    constructor(private state: number) {}

    next(): number {
        this.state = (this.state + 0x6d2b79f5) >>> 0
        let t = this.state
        t = Math.imul(t ^ (t >>> 15), t | 1)
        t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
        return ((t ^ (t >>> 14)) >>> 0) / 4294967296
    }

    below(limit: number): number {
        return Math.floor(this.next() * limit)
    }

    pick<T>(items: readonly T[]): T {
        return items[this.below(items.length)]
    }
}

const NUMBERS = ['0', '1', '15', '16', '17', '20', '31', '32', '64', '65', '128', '192', '256', '1000', '1000001', '4294967295', '99999999999999999999', '-1', '1e3', ' 1', '']
const VALUES = ['', 'AA==', 'AAAA', '====', 'A'.repeat(21) + '==', 'A'.repeat(24), 'A'.repeat(172), 'A'.repeat(176), 'A'.repeat(60000), '*', 'AAAAAAAAAAAAAAAAAAAAA A==']
const NAMES = ['AES', 'RC2', 'ChainingModeCBC', 'ChainingModeCFB', 'SHA1', 'SHA-1', 'SHA256', 'SHA384', 'SHA512', 'MD5', '__proto__', 'constructor', 'x'.repeat(2000), '']
const INSERTIONS = [
    '<keyData/>', '<dataIntegrity/>', '<keyEncryptors>', '</keyEncryptors>', '<keyEncryptor>', '</keyEncryptor>', '<p:encryptedKey/>', '<encryption>', '</encryption>',
    '<keyEncryptor></keyEncryptor>'.repeat(17), '<a>'.repeat(300), '<!--', '-->', '<![CDATA[', ']]>', '<?x ', '?>', '<!DOCTYPE x [<!ENTITY a "b">]>',
    '&a;', '&#0;', '&#xD800;', '&', '<', '>', '"', "'", '=', '/', ':', ' ', '\u0000', 'é', ' xmlns="urn:x"', ' xmlns=""', ' xmlns:p="urn:x"', '<q:a/>', ' spinCount="1"'
]
const BYTES = [0, 1, 2, 3, 4, 0x0f, 0x10, 0x20, 0x24, 0x3c, 0x40, 0x7f, 0x80, 0xff]
const WORDS = [0, 1, 15, 16, 20, 31, 32, 33, 1024, 1025, 0x24, 0x660e, 0x660f, 0x6610, 0x6801, 0x8004, 0x7fffffff, 0xffffffff]

function replaceOne(text: string, pattern: RegExp, rng: Prng, make: (match: RegExpExecArray) => string): string {
    const matches: RegExpExecArray[] = []
    pattern.lastIndex = 0
    for (let match = pattern.exec(text); match !== null; match = pattern.exec(text)) matches.push(match)
    if (matches.length === 0) return text
    const match = rng.pick(matches)
    return text.substring(0, match.index) + make(match) + text.substring(match.index + match[0].length)
}

function mutateXml(text: string, rng: Prng): string {
    switch (rng.below(7)) {
        case 0: return replaceOne(text, /(spinCount|saltSize|blockSize|keyBits|hashSize)="[^"]*"/g, rng, match => `${match[1]}="${rng.pick(NUMBERS)}"`)
        case 1: return replaceOne(text, /(saltValue|encrypted\w+)="[^"]*"/g, rng, match => `${match[1]}="${rng.pick(VALUES)}"`)
        case 2: return replaceOne(text, /(cipher\w+|hashAlgorithm)="[^"]*"/g, rng, match => `${match[1]}="${rng.pick(NAMES)}"`)
        case 3: return replaceOne(text, /<[^<>]*>/g, rng, match => rng.pick(['', match[0] + match[0]]))
        case 4: return replaceOne(text, /\s\w+="[^"]*"/g, rng, match => rng.pick(['', match[0] + match[0]]))
        default: {
            const at = rng.below(text.length + 1)
            return text.substring(0, at) + rng.pick(INSERTIONS) + text.substring(at + rng.below(3) * rng.below(30))
        }
    }
}

function mutateBytes(info: Buffer, rng: Prng): Buffer {
    let result = Buffer.from(info)
    const count = 1 + rng.below(6)
    for (let change = 0; change < count && result.length > 8; change++) {
        const at = rng.below(rng.below(3) === 0 ? 32 : result.length) % result.length
        switch (rng.below(6)) {
            case 0: result[at] ^= 1 << rng.below(8); break
            case 1: result[at] = rng.pick(BYTES); break
            case 2: result.writeUInt32LE(rng.pick(WORDS), Math.min(at & ~3, result.length - 4)); break
            case 3: result = result.subarray(0, at); break
            case 4: result = Buffer.concat([result.subarray(0, at), result.subarray(at + rng.below(40))]); break
            default: result = Buffer.concat([result.subarray(0, at), result.subarray(rng.below(result.length)), result.subarray(at)])
        }
    }
    return result
}

/** A spin count between the cap and the limit would only measure the hash. A count above the limit stays, because it has no rounds. */
function capSpin(info: Buffer): Buffer {
    const text = info.toString('latin1')
    const capped = text.replace(/spinCount="([0-9]+)"/g, (all, digits) => (Number(digits) > MAX_FUZZ_SPIN && Number(digits) <= 1000000 ? `spinCount="${MAX_FUZZ_SPIN}"` : all))
    return capped === text ? info : Buffer.from(capped, 'latin1')
}

const codes = new Map<string, number>()

async function exercise(info: Buffer, unlockStandard: boolean, password: string | undefined): Promise<void> {
    try {
        const parsed = parseEncryptionInfo(info)
        if (parsed.kind === 'agile') assert.ok(parsed.passwordKey.spinCount <= MAX_FUZZ_SPIN, `spin count ${parsed.passwordKey.spinCount}`)
        if (parsed.kind === 'agile' || unlockStandard) await unlockPackage(parsed, password, OPEN)
        codes.set('OK', (codes.get('OK') ?? 0) + 1)
    } catch (error) {
        if (!(error instanceof XlsxReadError)) throw error
        codes.set(error.code, (codes.get(error.code) ?? 0) + 1)
    }
}

function dump(iteration: number, info: Buffer): void {
    const directory = process.env.ENCRYPTION_FUZZ_DUMP
    if (!directory) return
    fs.mkdirSync(directory, { recursive: true })
    fs.writeFileSync(path.join(directory, `mutant-${SEED}-${iteration}.bin`), info)
}

test(`mutated EncryptionInfo streams end in XlsxReadError or an open (${ITERATIONS} mutants, seed ${SEED})`, { timeout: 7200000 }, async () => {
    const agile = [
        buildAgile('secret', { spinCount: MAX_FUZZ_SPIN }).info,
        buildAgile('secret', { hash: 'SHA1', keyBits: 128, spinCount: 10 }).info,
        buildAgile('secret', { hash: 'SHA-384', keyBits: 192, spinCount: 10, saltSize: 17 }).info
    ]
    const standard = [buildStandard('secret').info, buildStandard('secret', { keyBits: 256, cspName: 'AES' }).info]
    for (const info of [...agile, ...standard]) await unlockPackage(parseEncryptionInfo(info), 'secret', OPEN)

    const rng = new Prng(SEED)
    const failures: string[] = []
    let count = 0
    let slowest = 0
    let largest = 0
    let standardParsed = 0
    for (let iteration = 0; iteration < ITERATIONS; iteration++) {
        const kind = rng.below(10)
        let info: Buffer
        if (kind < 6) {
            let text = rng.pick(agile).toString('utf8', 8)
            for (let change = 1 + rng.below(rng.below(4) === 0 ? 5 : 2); change > 0; change--) text = mutateXml(text, rng)
            info = agileInfo(text)
        } else {
            info = mutateBytes(rng.pick(kind < 8 ? agile : standard), rng)
        }
        info = capSpin(info)
        const unlockStandard = kind >= 8 && ++standardParsed % STANDARD_UNLOCK_EVERY === 0
        const password = rng.pick(['secret', 'secret', 'wrong', undefined])
        const heap = process.memoryUsage().heapUsed
        const started = process.cpuUsage()
        try {
            await exercise(info, unlockStandard, password)
            const used = process.cpuUsage(started)
            const milliseconds = Math.round((used.user + used.system) / 1000)
            const grown = process.memoryUsage().heapUsed - heap
            slowest = Math.max(slowest, milliseconds)
            largest = Math.max(largest, grown)
            assert.ok(milliseconds < MUTANT_PROCESSOR_LIMIT_MS, `${milliseconds} ms of processor time`)
            assert.ok(grown < MUTANT_HEAP_LIMIT, `${grown} bytes of heap growth`)
        } catch (error) {
            count++
            dump(iteration, info)
            if (failures.length < SHOWN_FAILURES) failures.push(`mutant ${iteration}: ${(error as Error).stack?.substring(0, 1200)}`)
        }
    }
    if (process.env.ENCRYPTION_FUZZ_REPORT) console.log(JSON.stringify({ seed: SEED, mutants: ITERATIONS, failures: count, slowest, largest, codes: Object.fromEntries(codes) }))
    assert.equal(count, 0, `${count} of ${ITERATIONS} mutants failed\n${failures.join('\n')}`)
    for (const code of ['OK', 'BAD_ZIP', 'UNSUPPORTED', 'LIMIT', 'WRONG_PASSWORD', 'ENCRYPTED']) assert.ok(codes.has(code), `no mutant ended with ${code}`)
})
