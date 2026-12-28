import { randomBytes } from 'crypto'
import * as fs from 'fs'
import * as path from 'path'
import { absolutePath } from './absolute-path'
import { ByteSink, WritableSink } from './byte-sink'

const MAX_LINKS = 40
const MAX_NAME_ATTEMPTS = 5
const MAX_QUEUED_BYTES = 64 * 1024
const MAX_BUFFERS_PER_WRITE = 1024
const RETRY_MS = 2000
const RETRY_DELAY_MS = 50
const STICKY = 0o1000
const OTHERS_CAN_WRITE = 0o002
const PERMISSIONS = 0o777
const OPEN_DESCRIPTOR_PATH = /^\/(?:proc\/(?:self|thread-self|\d+)\/(?:task\/\d+\/)?fd\/\d+|dev\/fd\/\d+|dev\/std(?:in|out|err))$/
const SYNC_NOT_SUPPORTED = new Set(['EINVAL', 'ENOTSUP', 'EOPNOTSUPP', 'ENOSYS'])
const FILE_IN_USE = new Set(['EPERM', 'EACCES', 'EBUSY'])
const STREAM_ADVICE = 'To write directly into the file, pass fs.createWriteStream(path) as the output. A failed export then destroys the old file.'

const isWindows = process.platform === 'win32'

interface FileError extends Error {
    code?: string
    path?: string
}

function codeOf(error: unknown): string | undefined {
    return (error as FileError).code
}

function outputError(code: string | undefined, file: string, message: string, cause?: unknown): FileError {
    const error: FileError = new Error(message, cause === undefined ? undefined : { cause })
    if (code !== undefined) error.code = code
    error.path = file
    return error
}

/** The temporary file or folder stays on the disk, because its removal failed. */
export class LeftoverFileError extends Error {
    constructor(readonly file: string, cause: unknown, kind: 'file' | 'folder' = 'file') {
        super(`The library could not remove the temporary ${kind} ${file}: ${(cause as Error).message}`, { cause })
        this.name = 'LeftoverFileError'
    }
}

export function removeFolder(folder: string): void {
    try {
        fs.rmSync(folder, { recursive: true, force: true, maxRetries: 10, retryDelay: 25 })
    } catch (error) {
        throw new LeftoverFileError(folder, error, 'folder')
    }
}

/** Adds the path of a temporary file that stays to the error that the caller gets. */
export function mentionLeftover(error: unknown, cleanUpError: unknown): void {
    if (!(cleanUpError instanceof LeftoverFileError) || !(error instanceof Error) || error.message.includes(cleanUpError.file)) return
    try {
        error.message += ` ${cleanUpError.message}`
    } catch {
        // The caller can stop the export with a frozen error. That error stays as it is.
    }
}

interface Target {
    file: string
    old: fs.Stats | undefined
    direct: boolean
}

/** `statSync` with `throwIfNoEntry: false` also hides ENOTDIR on Linux, and `lstatSync` does not. A thrown error for each new file costs time. */
function statIfPresent(file: string): fs.Stats | undefined {
    const entry = fs.lstatSync(file, { throwIfNoEntry: false })
    if (entry === undefined || !entry.isSymbolicLink()) return entry
    try {
        return fs.statSync(file)
    } catch (error) {
        if (codeOf(error) === 'ENOENT') return undefined
        throw error
    }
}

/** `path.join` removes `..` from the text. The system follows a folder link first, so it can reach a different folder. */
function inFolderOf(file: string, name: string): string {
    const folder = path.dirname(file)
    return folder.endsWith(path.sep) ? folder + name : folder + path.sep + name
}

/** Linux refuses such a link in its own walk (`fs.protected_symlinks`). This walk needs the same rule, or another user can send a root job to a different file. */
function assertTrustedLink(link: string, owner: number): void {
    const userId = process.geteuid?.()
    if (userId === undefined || userId === owner) return
    const folder = fs.statSync(path.dirname(link))
    if ((folder.mode & STICKY) === 0 || (folder.mode & OTHERS_CAN_WRITE) === 0 || folder.uid === owner) return
    throw outputError('EACCES', link, `The library does not follow the link ${link}. It belongs to a different user, and each user can make links in its folder.`)
}

function linkTarget(file: string): string | undefined {
    try {
        const stat = fs.lstatSync(file, { throwIfNoEntry: false })
        if (stat === undefined || !stat.isSymbolicLink()) return undefined
        assertTrustedLink(file, stat.uid)
        return fs.readlinkSync(file)
    } catch (error) {
        if (codeOf(error) === 'ENOENT') return undefined
        throw error
    }
}

/** The folders stay as they are, because the rename follows links in folders. */
function findTarget(output: string): Target {
    if (isWindows && output.startsWith('\\\\.\\')) return { file: output, old: undefined, direct: true }
    const old = statIfPresent(output)
    if (old !== undefined && old.isDirectory()) throw outputError('EISDIR', output, `The output is a folder: ${output}`)
    if (old !== undefined && !old.isFile()) return { file: output, old, direct: true }
    let file = output
    for (let step = 0; step <= MAX_LINKS; step++) {
        if (OPEN_DESCRIPTOR_PATH.test(file)) return { file: output, old, direct: true }
        const link = linkTarget(file)
        if (link === undefined) return { file, old, direct: false }
        file = path.isAbsolute(link) ? link : inFolderOf(file, link)
    }
    throw outputError('ELOOP', output, `The output has too many symbolic links: ${output}`)
}

function assertNamesFile(output: string): void {
    if (output !== '' && !(isWindows ? /[\\/]$/ : /\/$/).test(output)) return
    fs.closeSync(fs.openSync(output, 'r+'))
    throw outputError('ENOENT', output, `The output is not a file path: ${output}`)
}

function openOldFile(target: Target, output: string): number {
    try {
        return fs.openSync(target.file, fs.constants.O_WRONLY)
    } catch (error) {
        throw outputError(codeOf(error), output, `The library cannot write to the output file ${output}: ${(error as Error).message}`, error)
    }
}

function assertCanReplace(target: Target, output: string): void {
    const userId = process.geteuid?.()
    if (target.old === undefined || userId === undefined || userId === 0 || userId === target.old.uid) return
    const folder = fs.statSync(path.dirname(target.file))
    if ((folder.mode & STICKY) === 0 || userId === folder.uid) return
    throw outputError('EPERM', output, `The library cannot replace the output file ${output}. The folder has the sticky bit, and the file belongs to a different user. ${STREAM_ADVICE}`)
}

function createTemporaryFile(target: Target, output: string): { file: string, descriptor: number } {
    for (let attempt = 1; ; attempt++) {
        const file = inFolderOf(target.file, `.xlsx-tools-${randomBytes(8).toString('hex')}.tmp`)
        try {
            return { file, descriptor: fs.openSync(file, 'wx', target.old === undefined ? 0o666 : 0o600) }
        } catch (error) {
            const code = codeOf(error)
            if (code === 'EEXIST' && attempt < MAX_NAME_ATTEMPTS) continue
            if (code === 'ENOENT' || code === 'ENOTDIR') throw outputError(code, output, `The folder of the output file does not exist: ${output}`, error)
            const advice = target.old === undefined ? '' : ` ${STREAM_ADVICE}`
            throw outputError(code, output, `The library needs a temporary file in the folder of the output file ${output}, and cannot make it: ${(error as Error).message}.${advice}`, error)
        }
    }
}

function mountOf(descriptor: number): string | undefined {
    try {
        return /^mnt_id:\s*(\d+)/m.exec(fs.readFileSync(`/proc/self/fdinfo/${descriptor}`, 'utf8'))?.[1]
    } catch {
        return undefined
    }
}

function isMounted(target: Target, old: number, temporary: number): boolean {
    if (isWindows) return false
    const oldMount = mountOf(old)
    const temporaryMount = mountOf(temporary)
    if (oldMount !== undefined && temporaryMount !== undefined) return oldMount !== temporaryMount
    return fs.fstatSync(old).dev !== fs.statSync(path.dirname(target.file)).dev
}

function attempt(action: () => void): void {
    try {
        action()
    } catch {
        // `applyAccess` reads the result from the file, because some mounts refuse these calls with codes that say nothing.
    }
}

function sameAccess(first: fs.Stats, second: fs.Stats): boolean {
    return (first.mode & PERMISSIONS) === (second.mode & PERMISSIONS) && first.uid === second.uid && first.gid === second.gid
}

/**
 * Gives the new file the group, the owner and the mode of the old file, in this order: a change of the owner can clear bits.
 * When the group or the owner stays different, a class of users can move to another class. The bits then get smaller, so nobody gets more access.
 */
function applyAccess(descriptor: number, old: fs.Stats, output: string): void {
    if (isWindows) return
    const made = fs.fstatSync(descriptor)
    if (made.gid !== old.gid) attempt(() => fs.fchownSync(descriptor, made.uid, old.gid))
    if (made.uid !== old.uid) attempt(() => fs.fchownSync(descriptor, old.uid, fs.fstatSync(descriptor).gid))
    const owned = fs.fstatSync(descriptor)
    const user = (old.mode >> 6) & 7
    let group = (old.mode >> 3) & 7
    let others = old.mode & 7
    if (owned.gid !== old.gid) group = others = group & others
    if (owned.uid !== old.uid) {
        group &= user
        others &= user
    }
    const allowed = (user << 6) | (group << 3) | others
    attempt(() => fs.fchmodSync(descriptor, allowed))
    const result = fs.fstatSync(descriptor)
    if ((result.mode & PERMISSIONS & ~allowed) === 0 || sameAccess(result, old)) return
    throw outputError('EPERM', output, `The library cannot give the new file the access rights of the output file ${output}. More people could read it. ${STREAM_ADVICE}`)
}

async function retryWhileInUse(action: () => Promise<void>): Promise<void> {
    const deadline = Date.now() + RETRY_MS
    for (;;) {
        try {
            return await action()
        } catch (error) {
            if (!isWindows || !FILE_IN_USE.has(codeOf(error) ?? '') || Date.now() >= deadline) throw error
        }
        await new Promise(resolve => setTimeout(resolve, RETRY_DELAY_MS))
    }
}

function writeAll(descriptor: number, chunks: Uint8Array[], done: (error: Error | null) => void): void {
    fs.writev(descriptor, chunks, (error, written) => {
        if (error) return done(error)
        let index = 0
        while (index < chunks.length && written >= chunks[index].length) written -= chunks[index++].length
        if (index === chunks.length) return done(null)
        const rest = chunks.slice(index)
        rest[0] = rest[0].subarray(written)
        writeAll(descriptor, rest, done)
    })
}

function writeAllNow(descriptor: number, chunk: Uint8Array): void {
    let offset = 0
    while (offset < chunk.length) offset += fs.writeSync(descriptor, chunk, offset, chunk.length - offset)
}

export interface FileOutputOptions {
    /** Each write call writes to the disk before it returns, for callers that cannot wait. An abort then also removes the temporary file before it returns. */
    syncWrites?: boolean
}

/**
 * Writes to a temporary file in the folder of the output, and renames it over the output at the end. Until the rename, the output path keeps the old file.
 * The state changes to `committed` directly before the rename. An abort before that wins. An abort after that waits for the result and does not change it.
 */
class ReplacingFileSink implements ByteSink {
    readonly isPath = true
    private state: 'open' | 'committed' | 'aborted' = 'open'
    private failure: Error | undefined
    private queue: Uint8Array[] = []
    private queuedBytes = 0
    private writing = false
    private waiters: (() => void)[] = []
    private closing: Promise<void> | undefined
    private removal: Promise<void> | undefined
    private descriptor: number | undefined
    private access: fs.Stats | undefined

    constructor(private readonly target: Target, private readonly temporary: string, descriptor: number, private readonly output: string, private readonly syncWrites: boolean) {
        this.descriptor = descriptor
        this.access = target.old
    }

    write(chunk: Uint8Array): void {
        if (this.failure !== undefined) throw this.failure
        if (this.closing !== undefined) throw new Error('The output file is closed')
        if (chunk.length === 0) return
        if (this.syncWrites) {
            this.writeNow(chunk)
            return
        }
        this.queue.push(chunk)
        this.queuedBytes += chunk.length
        this.pump()
    }

    async flushed(): Promise<void> {
        if (this.queuedBytes >= MAX_QUEUED_BYTES) await this.idle()
        if (this.failure !== undefined) throw this.failure
    }

    settled(): Promise<void> {
        return this.idle()
    }

    close(): Promise<void> {
        this.closing ??= this.finish()
        return this.closing
    }

    async abort(error?: Error): Promise<void> {
        if (this.state === 'open') {
            this.state = 'aborted'
            this.failure ??= error ?? new Error('The export stopped before it was complete')
        }
        if (this.closing !== undefined) await this.closing.catch(() => {})
        if (this.state === 'aborted') await this.discard()
    }

    private writeNow(chunk: Uint8Array): void {
        try {
            writeAllNow(this.descriptor as number, chunk)
        } catch (error) {
            this.failure = error as Error
            throw error
        }
    }

    private pump(): void {
        if (this.writing) return
        if (this.queue.length === 0 || this.failure !== undefined) {
            const waiters = this.waiters
            this.waiters = []
            for (const wake of waiters) wake()
            return
        }
        const batch = this.queue.splice(0, MAX_BUFFERS_PER_WRITE)
        this.writing = true
        writeAll(this.descriptor as number, batch, error => {
            this.writing = false
            for (const chunk of batch) this.queuedBytes -= chunk.length
            if (error) this.failure ??= error
            this.pump()
        })
    }

    private async idle(): Promise<void> {
        while (this.writing) await new Promise<void>(resolve => { this.waiters.push(resolve) })
    }

    private async finish(): Promise<void> {
        try {
            await this.idle()
            this.throwFailure()
            const replacesOldFile = this.refreshAccess()
            if (replacesOldFile) await this.sync()
            await this.closeDescriptor()
            this.throwFailure()
            this.state = 'committed'
            await this.replace()
        } catch (error) {
            await this.discard().catch(leftover => mentionLeftover(error, leftover))
            throw error
        }
    }

    private throwFailure(): void {
        if (this.failure !== undefined) throw this.failure
    }

    /** Reads the path again, because another program can make the file during the export. Returns `true` when an old file exists. */
    private refreshAccess(): boolean {
        const now = statIfPresent(this.target.file)
        if (now === undefined) return false
        if (!now.isFile() || (this.access !== undefined && sameAccess(now, this.access))) return true
        applyAccess(this.descriptor as number, now, this.output)
        this.access = now
        return true
    }

    /** Without this wait, a power failure after the rename can leave an empty file where the old file was. A new path has no old file to lose, and the wait costs time for each file. */
    private sync(): Promise<void> {
        return new Promise((resolve, reject) => {
            fs.fsync(this.descriptor as number, error => {
                if (error && !SYNC_NOT_SUPPORTED.has(error.code ?? '')) reject(error)
                else resolve()
            })
        })
    }

    private closeDescriptor(): Promise<void> {
        const descriptor = this.descriptor
        if (descriptor === undefined) return Promise.resolve()
        this.descriptor = undefined
        return new Promise((resolve, reject) => fs.close(descriptor, error => { if (error) reject(error); else resolve() }))
    }

    private async replace(): Promise<void> {
        try {
            await retryWhileInUse(() => fs.promises.rename(this.temporary, this.target.file))
        } catch (error) {
            const code = codeOf(error)
            const reason = isWindows && FILE_IN_USE.has(code ?? '') ? 'Another program has the file open, or you have no right to replace it' : (error as Error).message
            throw outputError(code, this.output, `The library cannot replace the output file ${this.output}. The old file did not change. ${reason}.`, error)
        }
    }

    private discard(): Promise<void> {
        this.removal ??= this.removeTemporary()
        return this.removal
    }

    private async removeTemporary(): Promise<void> {
        if (this.syncWrites && this.removeNow()) return
        await this.idle()
        this.queue = []
        await this.closeDescriptor().catch(() => {})
        try {
            await retryWhileInUse(() => fs.promises.unlink(this.temporary))
        } catch (error) {
            if (codeOf(error) !== 'ENOENT') throw new LeftoverFileError(this.temporary, error)
        }
    }

    private removeNow(): boolean {
        const descriptor = this.descriptor
        this.descriptor = undefined
        if (descriptor !== undefined) attempt(() => fs.closeSync(descriptor))
        try {
            fs.unlinkSync(this.temporary)
            return true
        } catch (error) {
            return codeOf(error) === 'ENOENT'
        }
    }
}

/** Writes to a device or a pipe before each call returns. */
class DirectSyncSink implements ByteSink {
    private descriptor: number | undefined

    constructor(file: string) {
        this.descriptor = fs.openSync(file, 'w')
    }

    write(chunk: Uint8Array): void {
        if (this.descriptor === undefined) throw new Error('The output file is closed')
        writeAllNow(this.descriptor, chunk)
    }

    flushed(): Promise<void> {
        return Promise.resolve()
    }

    async close(): Promise<void> {
        const descriptor = this.descriptor
        this.descriptor = undefined
        if (descriptor !== undefined) fs.closeSync(descriptor)
    }

    abort(): Promise<void> {
        return this.close()
    }
}

function removeAfterFailedStart(file: string, descriptor: number, error: unknown): void {
    attempt(() => fs.closeSync(descriptor))
    try {
        fs.unlinkSync(file)
    } catch (removalError) {
        if (codeOf(removalError) !== 'ENOENT') mentionLeftover(error, new LeftoverFileError(file, removalError))
    }
}

/**
 * Opens an output path. A normal file is replaced at the end, so a failed export keeps the old file.
 * A device or a pipe has no old bytes to keep: the sink writes into it, and a failure does not remove it.
 */
export function openFileOutput(file: string, options: FileOutputOptions = {}): ByteSink {
    const syncWrites = options.syncWrites === true
    const output = absolutePath(file)
    assertNamesFile(output)
    const target = findTarget(output)
    if (target.direct) return syncWrites ? new DirectSyncSink(output) : new WritableSink(fs.createWriteStream(output))
    const old = target.old === undefined ? undefined : openOldFile(target, output)
    try {
        assertCanReplace(target, output)
        const { file: temporary, descriptor } = createTemporaryFile(target, output)
        try {
            if (old !== undefined && isMounted(target, old, descriptor)) {
                throw outputError('EBUSY', output, `The library cannot replace the output file ${output}, because the file is a mount. Mount its folder. ${STREAM_ADVICE}`)
            }
            if (target.old !== undefined) applyAccess(descriptor, target.old, output)
        } catch (error) {
            removeAfterFailedStart(temporary, descriptor, error)
            throw error
        }
        return new ReplacingFileSink(target, temporary, descriptor, output, syncWrites)
    } finally {
        if (old !== undefined) fs.closeSync(old)
    }
}
