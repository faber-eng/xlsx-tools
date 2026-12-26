import { createDecipheriv, createHash, createHmac } from 'crypto'

/**
 * Reads an encrypted .xlsx file with agile encryption, written from [MS-CFB] and [MS-OFFCRYPTO]. It does not use the code under
 * test, and it checks more than a reader needs: the marks of the FAT, the tree of the directory and each size.
 */

const FREE = 0xffffffff
const END = 0xfffffffe
const FAT = 0xfffffffd
const DIFAT = 0xfffffffc
const NONE = 0xffffffff

export interface CompoundContent {
    /** Each stream by its path, for example `\x06DataSpaces/Version`. */
    streams: Map<string, Buffer>
    fatSectors: number
    difatSectors: number
    directoryEntries: number
}

export interface Decrypted extends CompoundContent {
    plain: Buffer
    spinCount: number
    keySalt: Buffer
    passwordSalt: Buffer
    packageKey: Buffer
    infoXml: string
}

function expect(condition: boolean, message: string): void {
    if (!condition) throw new Error(`The compound file is wrong: ${message}`)
}

export function readCompound(file: Buffer): CompoundContent {
    expect(file.subarray(0, 8).toString('hex') === 'd0cf11e0a1b11ae1', 'signature')
    expect(file.subarray(8, 24).every(byte => byte === 0), 'class ID')
    expect(file.readUInt16LE(24) === 0x3e && file.readUInt16LE(26) === 3, 'version')
    expect(file.readUInt16LE(28) === 0xfffe, 'byte order')
    expect(file.readUInt16LE(30) === 9 && file.readUInt16LE(32) === 6, 'sector shifts')
    expect(file.readUInt32LE(40) === 0, 'number of directory sectors')
    expect(file.readUInt32LE(56) === 4096, 'cutoff')
    expect(file.length % 512 === 0, 'length')
    const sectors = file.length / 512 - 1
    const sector = (index: number): Buffer => {
        expect(index < sectors, `sector ${index} of ${sectors}`)
        return file.subarray((index + 1) * 512, (index + 2) * 512)
    }

    const fatCount = file.readUInt32LE(44)
    const difatCount = file.readUInt32LE(72)
    const fatLocations: number[] = []
    for (let index = 0; index < 109; index++) fatLocations.push(file.readUInt32LE(76 + index * 4))
    const difatLocations: number[] = []
    let difat = file.readUInt32LE(68)
    for (let index = 0; index < difatCount; index++) {
        difatLocations.push(difat)
        const data = sector(difat)
        for (let position = 0; position < 127; position++) fatLocations.push(data.readUInt32LE(position * 4))
        difat = data.readUInt32LE(508)
    }
    expect(difat === END, 'end of the DIFAT chain')
    expect(fatLocations.slice(fatCount).every(value => value === FREE), 'unused DIFAT entries')
    const fat: number[] = []
    for (let index = 0; index < fatCount; index++) {
        const data = sector(fatLocations[index])
        for (let position = 0; position < 128; position++) fat.push(data.readUInt32LE(position * 4))
    }
    for (const location of difatLocations) expect(fat[location] === DIFAT, 'DIFAT mark')
    for (let index = 0; index < fatCount; index++) expect(fat[fatLocations[index]] === FAT, 'FAT mark')
    expect(fat.length >= sectors && fat.length - sectors < 128, 'size of the FAT')
    expect(fat.slice(sectors).every(value => value === FREE), 'entries past the end')

    const used = new Set<number>()
    const chain = (start: number): number[] => {
        const list: number[] = []
        for (let index = start; index !== END; index = fat[index]) {
            expect(index < sectors && !used.has(index), `chain at ${index}`)
            used.add(index)
            list.push(index)
        }
        return list
    }
    const joined = (start: number): Buffer => Buffer.concat(chain(start).map(sector))

    const directory = joined(file.readUInt32LE(48))
    const miniFatChain = file.readUInt32LE(60) === END ? Buffer.alloc(0) : joined(file.readUInt32LE(60))
    expect(miniFatChain.length === file.readUInt32LE(64) * 512, 'number of mini FAT sectors')

    interface Entry { name: string, type: number, color: number, left: number, right: number, child: number, start: number, size: number }
    const entries: Entry[] = []
    for (let at = 0; at < directory.length; at += 128) {
        const data = directory.subarray(at, at + 128)
        const nameBytes = data.readUInt16LE(64)
        const type = data.readUInt8(66)
        if (type === 0) {
            expect(data.readUInt32LE(68) === NONE && data.readUInt32LE(72) === NONE && data.readUInt32LE(76) === NONE, 'pointers of an unused entry')
        } else {
            expect(data.subarray(80, 116).every(byte => byte === 0), 'class ID, state and times')
            expect(data.readUInt32LE(124) === 0, 'high part of a size')
            expect(data.readUInt16LE(nameBytes - 2) === 0, 'end of a name')
        }
        entries.push({
            name: data.toString('utf16le', 0, Math.max(0, nameBytes - 2)), type, color: data.readUInt8(67),
            left: data.readUInt32LE(68), right: data.readUInt32LE(72), child: data.readUInt32LE(76),
            start: data.readUInt32LE(116), size: data.readUInt32LE(120)
        })
    }
    const root = entries[0]
    expect(root.type === 5 && root.name === 'Root Entry', 'root')
    const miniStream = root.size === 0 ? Buffer.alloc(0) : joined(root.start)
    expect(miniStream.length >= root.size && root.size % 64 === 0, 'size of the mini stream')

    const miniUsed = new Set<number>()
    const content = (entry: Entry): Buffer => {
        if (entry.size >= 4096) {
            const data = joined(entry.start)
            expect(data.length === Math.ceil(entry.size / 512) * 512, `chain length of ${entry.name}`)
            return data.subarray(0, entry.size)
        }
        const pieces: Buffer[] = []
        for (let index = entry.start; index !== END; index = miniFatChain.readUInt32LE(index * 4)) {
            expect(index * 64 < root.size && !miniUsed.has(index), `mini chain of ${entry.name}`)
            miniUsed.add(index)
            pieces.push(miniStream.subarray(index * 64, (index + 1) * 64))
        }
        expect(pieces.length === Math.ceil(entry.size / 64), `mini chain length of ${entry.name}`)
        return Buffer.concat(pieces).subarray(0, entry.size)
    }

    const streams = new Map<string, Buffer>()
    const less = (first: string, second: string): boolean =>
        first.length !== second.length ? first.length < second.length : first.toUpperCase() < second.toUpperCase()
    let reached = 1
    const storage = (top: number, prefix: string): void => {
        const names: string[] = []
        const walk = (index: number): void => {
            if (index === NONE) return
            const entry = entries[index]
            expect(entry !== undefined && entry.color === 1, 'black node')
            walk(entry.left)
            names.push(entry.name)
            reached++
            if (entry.type === 1) storage(entry.child, `${prefix}${entry.name}/`)
            else streams.set(prefix + entry.name, content(entry))
            walk(entry.right)
        }
        walk(top)
        for (let index = 1; index < names.length; index++) expect(less(names[index - 1], names[index]), `order of ${names.join(', ')}`)
    }
    storage(root.child, '')
    expect(reached === entries.filter(entry => entry.type !== 0).length, 'each entry is in the tree one time')
    for (let index = 0; index < sectors; index++) {
        expect(used.has(index) || fat[index] === FAT || fat[index] === DIFAT, `sector ${index} has no owner`)
    }
    return { streams, fatSectors: fatCount, difatSectors: difatCount, directoryEntries: reached }
}

function sha512(...parts: Buffer[]): Buffer {
    const hash = createHash('sha512')
    for (const part of parts) hash.update(part)
    return hash.digest()
}

function number(value: number): Buffer {
    const bytes = Buffer.alloc(4)
    bytes.writeUInt32LE(value)
    return bytes
}

function decrypt(key: Buffer, iv: Buffer, data: Buffer): Buffer {
    const decipher = createDecipheriv('aes-256-cbc', key, iv)
    decipher.setAutoPadding(false)
    return Buffer.concat([decipher.update(data), decipher.final()])
}

function attribute(element: string, name: string): string {
    const found = new RegExp(` ${name}="([^"]*)"`).exec(element)
    if (found === null) throw new Error(`EncryptionInfo has no ${name}`)
    return found[1]
}

function bytesOf(element: string, name: string): Buffer {
    return Buffer.from(attribute(element, name), 'base64')
}

/** Throws `wrong password` when the verifier does not match, and an error when the HMAC or the layout is wrong. */
export function decryptFile(file: Buffer, password: string): Decrypted {
    const compound = readCompound(file)
    const info = compound.streams.get('EncryptionInfo') as Buffer
    const pkg = compound.streams.get('EncryptedPackage') as Buffer
    if (info.subarray(0, 8).toString('hex') !== '0400040040000000') throw new Error('not agile')
    const infoXml = info.toString('utf8', 8)
    const keyData = /<keyData [^>]*>/.exec(infoXml)![0]
    const integrity = /<dataIntegrity [^>]*>/.exec(infoXml)![0]
    const encryptedKey = /<p:encryptedKey [^>]*>/.exec(infoXml)![0]
    for (const element of [keyData, encryptedKey]) {
        const values = ['saltSize', 'blockSize', 'keyBits', 'hashSize', 'cipherAlgorithm', 'cipherChaining', 'hashAlgorithm'].map(name => attribute(element, name))
        if (values.join() !== '16,16,256,64,AES,ChainingModeCBC,SHA512') throw new Error(`unexpected algorithm: ${values.join()}`)
    }

    const spinCount = Number(attribute(encryptedKey, 'spinCount'))
    const passwordSalt = bytesOf(encryptedKey, 'saltValue')
    let last = sha512(passwordSalt, Buffer.from(password, 'utf16le'))
    for (let round = 0; round < spinCount; round++) last = sha512(number(round), last)
    const open = (blockKey: string, name: string): Buffer =>
        decrypt(sha512(last, Buffer.from(blockKey, 'hex')).subarray(0, 32), passwordSalt, bytesOf(encryptedKey, name))
    const verifier = open('fea7d2763b4b9e79', 'encryptedVerifierHashInput').subarray(0, 16)
    const expected = open('d7aa0f6d3061344e', 'encryptedVerifierHashValue')
    if (!sha512(verifier).equals(expected.subarray(0, 64))) throw new Error('wrong password')
    const packageKey = open('146e0be7abacd0d6', 'encryptedKeyValue').subarray(0, 32)

    const keySalt = bytesOf(keyData, 'saltValue')
    const integrityValue = (blockKey: string, name: string): Buffer =>
        decrypt(packageKey, sha512(keySalt, Buffer.from(blockKey, 'hex')).subarray(0, 16), bytesOf(integrity, name)).subarray(0, 64)
    const hmacKey = integrityValue('5fb2ad010cb9e1f6', 'encryptedHmacKey')
    const hmacValue = integrityValue('a0677f02b22c8433', 'encryptedHmacValue')
    if (!createHmac('sha512', hmacKey).update(pkg).digest().equals(hmacValue)) throw new Error('the HMAC is wrong')

    const size = Number(pkg.readBigUInt64LE(0))
    if (pkg.length !== 8 + Math.ceil(size / 16) * 16) throw new Error(`the stream has ${pkg.length} bytes for a package of ${size}`)
    const segments: Buffer[] = []
    for (let segment = 0; 8 + segment * 4096 < pkg.length; segment++) {
        const iv = sha512(keySalt, number(segment)).subarray(0, 16)
        segments.push(decrypt(packageKey, iv, pkg.subarray(8 + segment * 4096, 8 + (segment + 1) * 4096)))
    }
    return { ...compound, plain: Buffer.concat(segments).subarray(0, size), spinCount, keySalt, passwordSalt, packageKey, infoXml }
}
