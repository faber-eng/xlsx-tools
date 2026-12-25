import { createHash, createHmac, timingSafeEqual } from 'crypto'
import { Readable } from 'stream'
import { CompoundFile, EncryptionStreams, StreamBytes } from './cfb-reader'
import { MAX_ENCRYPTION_INFO_BYTES, packagePlainSize, parseEncryptionInfo } from './encryption-info'
import { AgilePackageKey, clearPackageKey, decryptSegments, PackageKey, SEGMENT_BYTES, unlockPackage } from './office-password'
import { damagedEncryption } from './password-rules'
import { RandomAccess, ShortReadError } from './random-access'
import { XlsxReadError } from './xlsx-read-error'
import { ByteSource, RawReader, StreamRegistry } from './zip-reader'

/** The table of hashes has one entry for each block. The first block starts after the plain size. */
const BLOCK_BYTES = 65536
const SIZE_BYTES = 8
const HASH_BYTES = 16
const CIPHER_BLOCK_BYTES = 16
const BLOCKS_PER_TURN = 16

interface CheckedBlock {
    readonly index: number
    readonly data: Buffer
}

interface BlockHolder {
    held: CheckedBlock | undefined
}

function blockHash(data: Buffer): Buffer {
    return createHash('sha256').update(data).digest().subarray(0, HASH_BYTES)
}

/**
 * The plain bytes of the package of an encrypted file. It decrypts at each read, and no plain byte goes to the disk. For agile
 * encryption it checks each block of 64 KiB against the table from the HMAC pass before it decrypts it.
 */
export class EncryptedSource implements ByteSource {
    private closing: Promise<void> | undefined
    private failure: XlsxReadError | undefined
    private last: CheckedBlock | undefined

    private constructor(
        private readonly access: RandomAccess,
        private readonly bytes: StreamBytes,
        private readonly packageKey: PackageKey,
        private readonly table: Buffer | undefined,
        readonly size: number
    ) {}

    /** It owns `access` after it returns. When it throws, the caller closes `access`. */
    static async open(access: RandomAccess, file: CompoundFile, password: string | undefined): Promise<EncryptedSource> {
        const streams = file.encryption as EncryptionStreams
        if (streams.info.size > MAX_ENCRYPTION_INFO_BYTES) {
            throw new XlsxReadError('LIMIT', `The EncryptionInfo stream has more than ${MAX_ENCRYPTION_INFO_BYTES} bytes.`)
        }
        const info = parseEncryptionInfo(await readWhole(file, streams))
        const packageKey = await unlockPackage(info, password, { closed: false })
        try {
            const stream = await file.streamBytes(streams.encryptedPackage)
            file.releaseTables()
            if (stream.size < SIZE_BYTES) throw damagedEncryption()
            const start = Buffer.alloc(SIZE_BYTES)
            await readStream(stream, start, SIZE_BYTES, 0)
            if (packageKey.kind === 'standard') return new EncryptedSource(access, stream, packageKey, undefined, packagePlainSize(start, stream.size))
            const table = await checkPackage(packageKey, stream, start)
            return new EncryptedSource(access, stream, packageKey, table, packagePlainSize(start, stream.size))
        } catch (error) {
            clearPackageKey(packageKey)
            throw error
        }
    }

    async read(position: number, length: number): Promise<Buffer> {
        return this.plain(position, length, { held: undefined })
    }

    stream(start: number, endInclusive: number): Readable {
        const holder: BlockHolder = { held: undefined }
        const source = this
        async function* pieces(): AsyncGenerator<Buffer> {
            for (let position = start; position <= endInclusive;) {
                const next = Math.min((Math.floor(position / BLOCK_BYTES) + 1) * BLOCK_BYTES, endInclusive + 1)
                yield await source.plain(position, next - position, holder)
                position = next
            }
        }
        return Readable.from(pieces(), { objectMode: false })
    }

    async openReader(): Promise<RawReader> {
        const holder: BlockHolder = { held: undefined }
        return {
            read: (position, length) => this.plain(position, length, holder),
            close: () => Promise.resolve()
        }
    }

    close(): Promise<void> {
        if (this.closing === undefined) {
            this.clear()
            this.closing = this.access.close()
        }
        return this.closing
    }

    private clear(): void {
        clearPackageKey(this.packageKey)
        this.last = undefined
    }

    private checkUsable(): void {
        if (this.closing !== undefined) throw new XlsxReadError('CLOSED', 'The workbook is closed')
        if (this.failure !== undefined) throw this.failure
    }

    private fail(error: unknown): never {
        this.checkUsable()
        this.failure = error instanceof XlsxReadError ? error : new XlsxReadError('IO', `Cannot read the encrypted file: ${(error as Error).message}`, error)
        this.clear()
        throw this.failure
    }

    private async plain(position: number, length: number, holder: BlockHolder): Promise<Buffer> {
        this.checkUsable()
        if (position + length > this.size) throw new XlsxReadError('BAD_ZIP', 'The file ends before the end of a zip record')
        if (length === 0) return Buffer.alloc(0)
        try {
            return this.table === undefined ? await this.plainUnchecked(position, length) : await this.plainChecked(position, length, holder)
        } catch (error) {
            this.fail(error)
        }
    }

    private async plainUnchecked(position: number, length: number): Promise<Buffer> {
        const from = position - position % CIPHER_BLOCK_BYTES
        const to = Math.ceil((position + length) / CIPHER_BLOCK_BYTES) * CIPHER_BLOCK_BYTES
        const data = Buffer.allocUnsafe(to - from)
        await readStream(this.bytes, data, data.length, SIZE_BYTES + from)
        this.checkUsable()
        return decryptSegments(this.packageKey, data, 0).subarray(position - from, position - from + length)
    }

    private async plainChecked(position: number, length: number, holder: BlockHolder): Promise<Buffer> {
        const end = position + length
        let result: Buffer | undefined
        for (let at = position; at < end;) {
            const index = Math.floor(at / BLOCK_BYTES)
            const data = await this.block(index, holder)
            this.checkUsable()
            const blockStart = index * BLOCK_BYTES
            const blockEnd = Math.min(end, blockStart + BLOCK_BYTES)
            const from = at - blockStart - (at - blockStart) % SEGMENT_BYTES
            const to = Math.ceil((blockEnd - blockStart) / CIPHER_BLOCK_BYTES) * CIPHER_BLOCK_BYTES
            const plain = decryptSegments(this.packageKey, data.subarray(from, to), (blockStart + from) / SEGMENT_BYTES)
            const piece = plain.subarray(at - blockStart - from, blockEnd - blockStart - from)
            if (piece.length === length) return piece
            result ??= Buffer.allocUnsafe(length)
            piece.copy(result, at - position)
            at = blockEnd
        }
        return result as Buffer
    }

    /** The result is checked and never changes, so readers can share it. */
    private async block(index: number, holder: BlockHolder): Promise<Buffer> {
        if (holder.held?.index !== index) {
            if (this.last?.index === index) {
                holder.held = this.last
            } else {
                const offset = SIZE_BYTES + index * BLOCK_BYTES
                const data = Buffer.allocUnsafe(Math.min(BLOCK_BYTES, this.bytes.size - offset))
                await readStream(this.bytes, data, data.length, offset)
                this.checkUsable()
                const expected = (this.table as Buffer).subarray(index * HASH_BYTES, (index + 1) * HASH_BYTES)
                if (!blockHash(data).equals(expected)) throw damagedEncryption()
                holder.held = this.last = { index, data }
            }
        }
        return holder.held.data
    }
}

async function readStream(stream: StreamBytes, target: Buffer, length: number, offset: number): Promise<void> {
    try {
        await stream.readInto(target, length, offset)
    } catch (error) {
        if (error instanceof ShortReadError) throw damagedEncryption()
        throw error
    }
}

async function readWhole(file: CompoundFile, streams: EncryptionStreams): Promise<Buffer> {
    const registry: StreamRegistry = { streams: new Set(), closed: false }
    const pieces: Buffer[] = []
    for await (const piece of file.chunks(streams.info, 0, registry, undefined)) pieces.push(Buffer.from(piece))
    return Buffer.concat(pieces)
}

/** Reads the whole stream one time, compares the HMAC, and gives the table of hashes. */
async function checkPackage(packageKey: AgilePackageKey, stream: StreamBytes, start: Buffer): Promise<Buffer> {
    const hmac = createHmac(packageKey.hash, packageKey.hmacKey).update(start)
    const blocks = Math.ceil((stream.size - SIZE_BYTES) / BLOCK_BYTES)
    const table = Buffer.alloc(blocks * HASH_BYTES)
    const buffer = Buffer.allocUnsafe(Math.min(BLOCK_BYTES, stream.size - SIZE_BYTES))
    for (let index = 0; index < blocks; index++) {
        const offset = SIZE_BYTES + index * BLOCK_BYTES
        const data = buffer.subarray(0, Math.min(BLOCK_BYTES, stream.size - offset))
        await readStream(stream, data, data.length, offset)
        hmac.update(data)
        blockHash(data).copy(table, index * HASH_BYTES)
        if (index % BLOCKS_PER_TURN === BLOCKS_PER_TURN - 1) await new Promise(resolve => setImmediate(resolve))
    }
    if (!timingSafeEqual(hmac.digest(), packageKey.hmacValue)) throw damagedEncryption()
    return table
}
