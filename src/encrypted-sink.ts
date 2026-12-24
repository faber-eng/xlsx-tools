import { createCipheriv, createHmac, randomBytes } from 'crypto'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { promisify } from 'util'
import { ByteSink } from './byte-sink'
import { writeCompoundFile } from './cfb-writer'
import { dataSpaces, encryptionInfo, HMAC_KEY_BYTES, PACKAGE_KEY_BYTES, SALT_BYTES, sealPackageKey, SealedPasswordKey } from './encryption-writer'
import { LeftoverFileError, mentionLeftover } from './file-output'
import { SEGMENT_BYTES, segmentIv } from './office-password'
import { SpoolCipher } from './spool-cipher'
import { WorkbookLimitError } from './workbook-limits'

/** Mutable for tests. A compound file with sectors of 512 bytes ends at 2 GB, with its own tables. */
export const ENCRYPTED_LIMITS = { maxPackageBytes: 2097152000 }

const SPOOL_PREFIX = 'xlsx-tools-encrypt-'
const BUFFER_BYTES = 64 * 1024
const SIZE_BYTES = 8

const readAsync = promisify(fs.read)

/**
 * Takes the bytes of an .xlsx package and writes an encrypted .xlsx file to the output at the close. The package waits in a temporary
 * file that holds only encrypted bytes, because its size is at the start of the message of the HMAC. So the output gets its first
 * byte only at the close.
 */
export class EncryptingSink implements ByteSink {
    /** For the other temporary files of the same export. The sink clears it at the end. */
    readonly spoolCipher = new SpoolCipher()
    private readonly output: ByteSink
    private readonly packageKey = randomBytes(PACKAGE_KEY_BYTES)
    private readonly keySalt = randomBytes(SALT_BYTES)
    private readonly plain = Buffer.alloc(BUFFER_BYTES)
    private readonly encrypted = Buffer.alloc(BUFFER_BYTES)
    private readonly derivation: Promise<void>
    private passwordKey: SealedPasswordKey | undefined
    private derivationError: unknown
    private folder: string | undefined
    private descriptor: number | undefined
    private filled = 0
    private size = 0
    private spooled = 0
    private bytesSinceTurn = 0
    private failure: Error | undefined
    private stopped = false
    private closing: Promise<void> | undefined

    constructor(openOutput: () => ByteSink, password: string, tempDir: string | undefined) {
        this.folder = fs.mkdtempSync(path.join(path.resolve(tempDir ?? os.tmpdir()), SPOOL_PREFIX))
        try {
            this.descriptor = fs.openSync(path.join(this.folder, 'package'), 'wx+', 0o600)
            this.output = openOutput()
        } catch (error) {
            try {
                this.removeSpool()
            } catch (leftover) {
                mentionLeftover(error, leftover)
            }
            throw error
        }
        this.derivation = this.derive(password)
    }

    write(chunk: Uint8Array): void {
        this.throwFailure()
        if (this.closing !== undefined) throw new Error('The output file is closed')
        const limit = ENCRYPTED_LIMITS.maxPackageBytes
        if (this.size + chunk.length > limit) {
            this.failure = new WorkbookLimitError(`The .xlsx package would be more than ${limit} bytes. A file with a password cannot be bigger. Write fewer rows or use more files.`)
            throw this.failure
        }
        this.size += chunk.length
        for (let at = 0; at < chunk.length;) {
            const count = Math.min(chunk.length - at, BUFFER_BYTES - this.filled)
            this.plain.set(chunk.subarray(at, at + count), this.filled)
            this.filled += count
            at += count
            if (this.filled === BUFFER_BYTES) this.spoolBuffer()
        }
    }

    /** It also gives the event loop a turn now and then, so that the key derivation and a server go on during a long export. */
    async flushed(): Promise<void> {
        this.throwFailure()
        await this.output.flushed()
        if (this.bytesSinceTurn >= BUFFER_BYTES) {
            this.bytesSinceTurn = 0
            await new Promise(resolve => setImmediate(resolve))
        }
        this.throwFailure()
    }

    close(): Promise<void> {
        this.closing ??= this.finish()
        return this.closing
    }

    /** Before the close, this removes the temporary file before it returns. */
    async abort(error?: Error): Promise<void> {
        this.failure ??= error ?? new Error('The export stopped before it was complete')
        this.stopped = true
        if (this.closing !== undefined) {
            await this.output.abort(error)
            await this.closing.catch(() => {})
            return
        }
        let leftover: unknown
        try {
            this.dispose()
        } catch (cleanUpError) {
            leftover = cleanUpError
        }
        await this.output.abort(error)
        if (leftover !== undefined) throw leftover
    }

    /** It never rejects, because nothing waits for it before `close`, and after an abort nothing waits for it at all. */
    private async derive(password: string): Promise<void> {
        const sink = this
        try {
            this.passwordKey = await sealPackageKey(password, this.packageKey, { get closed() { return sink.stopped } })
        } catch (error) {
            this.derivationError = error
        }
    }

    private throwFailure(): void {
        if (this.failure !== undefined) throw this.failure
    }

    /** Encrypts the buffer in segments of 4,096 bytes. Only the last buffer of a package is not full. */
    private spoolBuffer(): void {
        const length = Math.ceil(this.filled / 16) * 16
        this.plain.fill(0, this.filled, length)
        const firstSegment = this.spooled / SEGMENT_BYTES
        for (let at = 0; at < length; at += SEGMENT_BYTES) {
            const iv = segmentIv('sha512', this.keySalt, firstSegment + at / SEGMENT_BYTES)
            const cipher = createCipheriv('aes-256-cbc', this.packageKey, iv)
            cipher.setAutoPadding(false)
            cipher.update(this.plain.subarray(at, Math.min(at + SEGMENT_BYTES, length))).copy(this.encrypted, at)
            cipher.final()
        }
        try {
            for (let written = 0; written < length;) {
                written += fs.writeSync(this.descriptor as number, this.encrypted, written, length - written, this.spooled + written)
            }
        } catch (error) {
            this.failure = error as Error
            throw error
        }
        this.spooled += length
        this.bytesSinceTurn += length
        this.filled = 0
    }

    private async finish(): Promise<void> {
        try {
            await this.derivation
            this.throwFailure()
            if (this.derivationError !== undefined) throw this.derivationError
            if (this.filled > 0) this.spoolBuffer()
            await this.writeEncryptedFile()
            this.dispose()
            await this.output.close()
        } catch (error) {
            this.failure ??= error as Error
            try {
                this.dispose()
            } catch (leftover) {
                mentionLeftover(error, leftover)
            }
            throw error
        }
    }

    private async writeEncryptedFile(): Promise<void> {
        const passwordKey = this.passwordKey as SealedPasswordKey
        const hmacKey = randomBytes(HMAC_KEY_BYTES)
        const hmac = createHmac('sha512', hmacKey)
        let hmacValue: Buffer = Buffer.alloc(HMAC_KEY_BYTES)
        const info = (): Buffer => encryptionInfo(passwordKey, this.packageKey, this.keySalt, hmacKey, hmacValue)
        const size = Buffer.alloc(SIZE_BYTES)
        size.writeBigUInt64LE(BigInt(this.size))
        const spooled = this.spooled
        const read = (position: number, block: Buffer) => this.readSpool(position, block)
        const output = this.output
        const reusable = output.settled === undefined ? undefined : Buffer.allocUnsafe(BUFFER_BYTES)
        async function* encryptedPackage(): AsyncGenerator<Buffer> {
            hmac.update(size)
            yield size
            for (let position = 0; position < spooled; position += BUFFER_BYTES) {
                if (reusable !== undefined) await output.settled?.()
                const block = (reusable ?? Buffer.allocUnsafe(BUFFER_BYTES)).subarray(0, Math.min(BUFFER_BYTES, spooled - position))
                await read(position, block)
                hmac.update(block)
                yield block
            }
            hmacValue = hmac.digest()
        }
        try {
            await writeCompoundFile([
                dataSpaces(),
                { name: 'EncryptedPackage', size: SIZE_BYTES + spooled, chunks: encryptedPackage },
                { name: 'EncryptionInfo', size: info().length, chunks: () => [info()] }
            ], async chunk => {
                this.throwFailure()
                this.output.write(chunk)
                await this.output.flushed()
                this.throwFailure()
            })
        } finally {
            hmacKey.fill(0)
        }
    }

    private async readSpool(position: number, block: Buffer): Promise<void> {
        this.throwFailure()
        for (let filled = 0; filled < block.length;) {
            const { bytesRead } = await readAsync(this.descriptor as number, block, filled, block.length - filled, position + filled)
            if (bytesRead === 0) throw new Error('The temporary file of the encrypted package is shorter than expected')
            filled += bytesRead
        }
    }

    private dispose(): void {
        this.stopped = true
        this.packageKey.fill(0)
        this.plain.fill(0)
        this.spoolCipher.clear()
        this.removeSpool()
    }

    private removeSpool(): void {
        const descriptor = this.descriptor
        this.descriptor = undefined
        if (descriptor !== undefined) {
            try {
                fs.closeSync(descriptor)
            } catch {}
        }
        const folder = this.folder
        if (folder === undefined) return
        try {
            fs.rmSync(folder, { recursive: true, force: true, maxRetries: 10, retryDelay: 25 })
        } catch (error) {
            throw new LeftoverFileError(folder, error)
        }
        this.folder = undefined
    }
}

/** The one check of an export: without a password, the writer gets the output as it is. */
export function openOutput(open: () => ByteSink, password: string | undefined, tempDir?: string): ByteSink {
    return password === undefined ? open() : new EncryptingSink(open, password, tempDir)
}
