import { RandomAccess, READ_BLOCK_BYTES, ShortReadError } from './random-access'
import { XlsxReadError } from './xlsx-read-error'
import { StreamRegistry } from './zip-reader'

export const CFB_HEADER_BYTES = 512
export const CFB_MAX_FAT_SECTORS = 65536
export const CFB_MAX_DIRECTORY_ENTRIES = 65536
export const CFB_MINI_STREAM_CUTOFF = 4096

const CFB_HEADER_DIFAT_ENTRIES = 109
const DIRECTORY_ENTRY_BYTES = 128
const MINI_SECTOR_BYTES = 64
const MAXREGSECT = 0xfffffffa
const ENDOFCHAIN = 0xfffffffe
const NOSTREAM = 0xffffffff

const TYPE_STREAM = 2
const TYPE_ROOT = 5

const NAME_OTHER = 0
const NAME_WORKBOOK = 1
const NAME_BOOK = 2
const NAME_ENCRYPTED_PACKAGE = 3
const NAME_ENCRYPTION_INFO = 4

export interface ReadBudget {
    readonly limit: number
    remaining: number
}

export interface CfbStream {
    readonly name: string
    readonly size: number
    readonly startSector: number
    readonly mini: boolean
}

function badXls(message: string): XlsxReadError {
    return new XlsxReadError('BAD_XLS', message)
}

function sectorText(sector: number): string {
    return sector > MAXREGSECT ? `0x${sector.toString(16).toUpperCase().padStart(8, '0')}` : String(sector)
}

function sectorError(sector: number): XlsxReadError {
    return badXls(`The compound file refers to sector ${sectorText(sector)}, which is outside the file.`)
}

function loopError(chain: string): XlsxReadError {
    return badXls(`The compound file has a loop in the ${chain} chain.`)
}

function headerError(reason: string): XlsxReadError {
    return badXls(`The compound file header is not valid: ${reason}.`)
}

function nameKind(name: Buffer, nameBytes: number): number {
    if (nameBytes < 2 || nameBytes > 64) return NAME_OTHER
    const characters = (nameBytes >> 1) - 1
    if (characters < 4 || characters > 16) return NAME_OTHER
    let text = ''
    for (let index = 0; index < characters; index++) {
        const unit = name.readUInt16LE(index * 2)
        if (unit > 127) return NAME_OTHER
        text += String.fromCharCode(unit | (unit >= 65 && unit <= 90 ? 32 : 0))
    }
    switch (text) {
        case 'workbook': return NAME_WORKBOOK
        case 'book': return NAME_BOOK
        case 'encryptedpackage': return NAME_ENCRYPTED_PACKAGE
        case 'encryptioninfo': return NAME_ENCRYPTION_INFO
        default: return NAME_OTHER
    }
}

class DirectoryTable {
    count = 0
    types = new Uint8Array(128)
    lefts = new Uint32Array(128)
    rights = new Uint32Array(128)
    children = new Uint32Array(128)
    starts = new Uint32Array(128)
    sizes = new Float64Array(128)
    kinds = new Uint8Array(128)

    private grow(): void {
        const capacity = this.types.length * 2
        const types = new Uint8Array(capacity)
        types.set(this.types)
        this.types = types
        const kinds = new Uint8Array(capacity)
        kinds.set(this.kinds)
        this.kinds = kinds
        const lefts = new Uint32Array(capacity)
        lefts.set(this.lefts)
        this.lefts = lefts
        const rights = new Uint32Array(capacity)
        rights.set(this.rights)
        this.rights = rights
        const children = new Uint32Array(capacity)
        children.set(this.children)
        this.children = children
        const starts = new Uint32Array(capacity)
        starts.set(this.starts)
        this.starts = starts
        const sizes = new Float64Array(capacity)
        sizes.set(this.sizes)
        this.sizes = sizes
    }

    add(entry: Buffer, offset: number, version: number): void {
        if (this.count >= CFB_MAX_DIRECTORY_ENTRIES) {
            throw new XlsxReadError('LIMIT', `The compound file has more than ${CFB_MAX_DIRECTORY_ENTRIES} directory entries.`)
        }
        if (this.count === this.types.length) this.grow()
        const index = this.count++
        const type = entry[offset + 66]
        this.types[index] = type
        this.kinds[index] = type === TYPE_STREAM ? nameKind(entry.subarray(offset, offset + 64), entry.readUInt16LE(offset + 64)) : NAME_OTHER
        this.lefts[index] = entry.readUInt32LE(offset + 68)
        this.rights[index] = entry.readUInt32LE(offset + 72)
        this.children[index] = entry.readUInt32LE(offset + 76)
        this.starts[index] = entry.readUInt32LE(offset + 116)
        const low = entry.readUInt32LE(offset + 120)
        if (version === 3) {
            this.sizes[index] = low
        } else {
            const high = entry.readUInt32LE(offset + 124)
            this.sizes[index] = high > 0x1fffff ? Number.MAX_SAFE_INTEGER + 1 : high * 4294967296 + low
        }
    }
}

/**
 * Random access to the streams of a compound file (the container of an .xls file). It keeps the
 * header, the list of FAT sectors (4 bytes each, 65,536 at most) and one FAT sector. It never loads a stream.
 */
export class CompoundFile {
    private fatCache: Buffer | undefined
    private fatCacheIndex = -1

    private constructor(
        private readonly access: RandomAccess,
        private readonly sectorSize: number,
        private readonly sectorCount: number,
        private readonly fatSectors: Uint32Array,
        private readonly miniFatStart: number,
        private readonly miniFatCount: number,
        private readonly rootStart: number,
        private readonly rootSize: number,
        readonly workbook: CfbStream
    ) {}

    static async open(access: RandomAccess): Promise<CompoundFile> {
        if (access.size < CFB_HEADER_BYTES) throw badXls('The compound file is too small. Its header needs 512 bytes.')
        const header = Buffer.alloc(CFB_HEADER_BYTES)
        await readAt(access, header, CFB_HEADER_BYTES, 0, -1)
        const version = header.readUInt16LE(26)
        if (version !== 3 && version !== 4) throw headerError(`the version ${version} is not 3 or 4`)
        if (header.readUInt16LE(28) !== 0xfffe) throw headerError('the byte order mark is not FFFE')
        const shift = header.readUInt16LE(30)
        if (shift !== (version === 3 ? 9 : 12)) throw headerError('the sector size is not 512 or 4096 bytes')
        if (header.readUInt16LE(32) !== 6) throw headerError('the mini sector size is not 64 bytes')
        if (header.readUInt32LE(56) !== CFB_MINI_STREAM_CUTOFF) throw headerError('the mini stream cutoff is not 4096 bytes')
        const sectorSize = 1 << shift
        const sectorCount = Math.max(0, Math.ceil((access.size - sectorSize) / sectorSize))

        const fatCount = header.readUInt32LE(44)
        if (fatCount > CFB_MAX_FAT_SECTORS) throw new XlsxReadError('LIMIT', `The compound file has more than ${CFB_MAX_FAT_SECTORS} FAT sectors.`)
        if (fatCount > sectorCount) throw badXls(`The compound file declares ${fatCount} FAT sectors, but it has only ${sectorCount}.`)
        const directoryStart = header.readUInt32LE(48)
        if (directoryStart >= sectorCount) throw sectorError(directoryStart)
        const miniFatStart = header.readUInt32LE(60)
        const miniFatCount = header.readUInt32LE(64)
        if (miniFatCount > sectorCount) throw headerError('the MiniFAT sector count is larger than the file')
        if (miniFatCount > 0 && miniFatStart >= sectorCount) throw sectorError(miniFatStart)
        const difatStart = header.readUInt32LE(68)
        const difatCount = header.readUInt32LE(72)
        if (difatCount > sectorCount) throw headerError('the DIFAT sector count is larger than the file')

        const fatSectors = await CompoundFile.readFatSectorList(access, header, sectorSize, sectorCount, fatCount, difatStart, difatCount)
        const probe = new CompoundFile(access, sectorSize, sectorCount, fatSectors, miniFatStart, miniFatCount, 0, 0,
            { name: 'Workbook', size: 0, startSector: ENDOFCHAIN, mini: false })
        return probe.scanDirectory(directoryStart, version)
    }

    private static async readFatSectorList(
        access: RandomAccess, header: Buffer, sectorSize: number, sectorCount: number,
        fatCount: number, difatStart: number, difatCount: number
    ): Promise<Uint32Array> {
        const fatSectors = new Uint32Array(fatCount)
        let collected = 0
        const fromHeader = Math.min(CFB_HEADER_DIFAT_ENTRIES, fatCount)
        for (; collected < fromHeader; collected++) {
            const sector = header.readUInt32LE(76 + collected * 4)
            if (sector >= sectorCount) throw sectorError(sector)
            fatSectors[collected] = sector
        }
        if (collected === fatCount) return fatSectors
        const visited = new Uint8Array((sectorCount + 7) >> 3)
        const sectorBuffer = Buffer.alloc(sectorSize)
        const entriesPerSector = (sectorSize >> 2) - 1
        let difatSector = difatStart
        let visits = 0
        while (collected < fatCount) {
            if (difatSector === ENDOFCHAIN) throw badXls(`The compound file declares ${fatCount} FAT sectors, but it has only ${collected}.`)
            if (visits >= difatCount) throw loopError('DIFAT')
            if (difatSector >= sectorCount) throw sectorError(difatSector)
            markVisited(visited, difatSector, 'DIFAT')
            visits++
            sectorBuffer.fill(0)
            await readSectorInto(access, sectorBuffer, difatSector, sectorSize)
            for (let index = 0; index < entriesPerSector && collected < fatCount; index++) {
                const sector = sectorBuffer.readUInt32LE(index * 4)
                if (sector >= sectorCount) throw sectorError(sector)
                fatSectors[collected++] = sector
            }
            difatSector = sectorBuffer.readUInt32LE(sectorSize - 4)
        }
        return fatSectors
    }

    private async scanDirectory(firstSector: number, version: number): Promise<CompoundFile> {
        const table = new DirectoryTable()
        const visited = new Uint8Array((this.sectorCount + 7) >> 3)
        const sectorBuffer = Buffer.alloc(this.sectorSize)
        const entriesPerSector = this.sectorSize / DIRECTORY_ENTRY_BYTES
        let sector = firstSector
        for (;;) {
            if (sector >= this.sectorCount) throw sectorError(sector)
            markVisited(visited, sector, 'directory')
            sectorBuffer.fill(0)
            await readSectorInto(this.access, sectorBuffer, sector, this.sectorSize)
            for (let index = 0; index < entriesPerSector; index++) table.add(sectorBuffer, index * DIRECTORY_ENTRY_BYTES, version)
            const following = await this.next(sector)
            if (following === ENDOFCHAIN) break
            if (following >= this.sectorCount) throw sectorError(following)
            sector = following
        }
        if (table.types[0] !== TYPE_ROOT) throw headerError('the first directory entry is not the root')

        const limit = this.sectorCount * this.sectorSize
        const rootSize = table.sizes[0]
        if (rootSize > limit) throw badXls(`The stream Root Entry declares ${rootSize} bytes, more than the file can hold.`)

        const seen = new Uint8Array((table.count + 7) >> 3)
        const stack: number[] = []
        if (table.children[0] !== NOSTREAM) stack.push(table.children[0])
        let workbook = -1
        let book = -1
        let encrypted = false
        while (stack.length > 0) {
            const id = stack.pop() as number
            if (id >= table.count) throw badXls(`The compound file directory refers to entry ${id}, which does not exist.`)
            markVisited(seen, id, 'directory')
            const kind = table.kinds[id]
            if (kind === NAME_WORKBOOK && workbook === -1) workbook = id
            else if (kind === NAME_BOOK && book === -1) book = id
            else if (kind === NAME_ENCRYPTED_PACKAGE || kind === NAME_ENCRYPTION_INFO) encrypted = true
            if (table.lefts[id] !== NOSTREAM) stack.push(table.lefts[id])
            if (table.rights[id] !== NOSTREAM) stack.push(table.rights[id])
        }
        if (workbook === -1) {
            if (encrypted) throw new XlsxReadError('ENCRYPTED', 'The file is an encrypted .xlsx file. The reader does not open files with a password.')
            if (book !== -1) {
                throw new XlsxReadError('UNSUPPORTED',
                    'The file is an Excel 5.0 or 95 workbook (BIFF5). The reader opens only Excel 97-2003 .xls files (BIFF8). Open the file in Excel and save it as .xlsx.')
            }
            throw new XlsxReadError('MISSING_PART', 'The compound file has no Workbook stream. It is not an .xls file.')
        }
        const size = table.sizes[workbook]
        if (size > limit) throw badXls(`The stream Workbook declares ${size} bytes, more than the file can hold.`)
        const stream: CfbStream = { name: 'Workbook', size, startSector: table.starts[workbook], mini: size < CFB_MINI_STREAM_CUTOFF }
        return new CompoundFile(this.access, this.sectorSize, this.sectorCount, this.fatSectors,
            this.miniFatStart, this.miniFatCount, table.starts[0], rootSize, stream)
    }

    private async next(sector: number): Promise<number> {
        const entriesPerSector = this.sectorSize >> 2
        const fatIndex = Math.floor(sector / entriesPerSector)
        if (fatIndex >= this.fatSectors.length) throw sectorError(sector)
        let cache = this.fatCache
        if (this.fatCacheIndex !== fatIndex || cache === undefined) {
            cache = Buffer.alloc(this.sectorSize)
            await readSectorInto(this.access, cache, this.fatSectors[fatIndex], this.sectorSize)
            this.fatCache = cache
            this.fatCacheIndex = fatIndex
        }
        return cache.readUInt32LE((sector - fatIndex * entriesPerSector) * 4)
    }

    /**
     * Yields the stream bytes from `offset` in pieces of 64 KiB at most. A piece from a file source
     * lives in a buffer that the next piece overwrites. The caller must finish with a piece before it asks for the next one.
     */
    async *chunks(stream: CfbStream, offset: number, registry: StreamRegistry, budget: ReadBudget | undefined): AsyncGenerator<Buffer, void, undefined> {
        if (offset >= stream.size) return
        if (stream.mini) {
            if (registry.closed) throw closedError()
            const data = await this.readMini(stream)
            const piece = data.subarray(offset)
            if (budget !== undefined) spend(budget, piece.length)
            yield piece
            return
        }
        const sectorSize = this.sectorSize
        const visited = new Uint8Array((this.sectorCount + 7) >> 3)
        const maxRunSectors = Math.max(1, Math.floor(READ_BLOCK_BYTES / sectorSize))
        const skipped = Math.floor(offset / sectorSize)
        let first = stream.startSector
        for (let index = 0; index < skipped; index++) {
            if (first >= this.sectorCount) throw sectorError(first)
            markVisited(visited, first, stream.name)
            const following = await this.next(first)
            if (following === ENDOFCHAIN) throw shortError(stream)
            first = following
        }
        let remaining = stream.size - skipped * sectorSize
        let intra = offset - skipped * sectorSize
        let block: Buffer | undefined
        while (remaining > 0) {
            if (first >= this.sectorCount) throw sectorError(first)
            markVisited(visited, first, stream.name)
            let count = 1
            let last = first
            let following = ENDOFCHAIN
            for (;;) {
                if (count * sectorSize >= remaining) break
                following = await this.next(last)
                if (count >= maxRunSectors || following !== last + 1) break
                if (following >= this.sectorCount) throw sectorError(following)
                markVisited(visited, following, stream.name)
                last = following
                count++
            }
            if (registry.closed) throw closedError()
            const take = Math.min(count * sectorSize, remaining)
            const position = (first + 1) * sectorSize
            let data = viewAt(this.access, position, take, first)
            if (data === undefined) {
                if (block === undefined) block = Buffer.allocUnsafe(READ_BLOCK_BYTES)
                await readAt(this.access, block, take, position, first)
                data = block.subarray(0, take)
            }
            const piece = data.subarray(intra)
            intra = 0
            remaining -= take
            if (budget !== undefined) spend(budget, piece.length)
            yield piece
            if (remaining > 0) {
                if (following === ENDOFCHAIN) throw shortError(stream)
                first = following
            }
        }
    }

    private async readMini(stream: CfbStream): Promise<Buffer> {
        const perFatSector = this.sectorSize >> 2
        const miniFatEntries = this.miniFatCount * perFatSector
        const miniSectorsInStream = Math.floor(this.rootSize / MINI_SECTOR_BYTES)
        const needed = Math.ceil(stream.size / MINI_SECTOR_BYTES)
        const data = Buffer.alloc(stream.size)
        const visited = new Uint8Array((this.sectorCount + 7) >> 3)
        const seen: number[] = []
        let mini = stream.startSector
        for (let index = 0; index < needed; index++) {
            if (mini >= miniFatEntries || mini >= miniSectorsInStream) throw sectorError(mini)
            if (seen.includes(mini)) throw loopError('mini stream')
            seen.push(mini)
            const rootOffset = mini * MINI_SECTOR_BYTES
            const sector = await this.sectorAtIndex(this.rootStart, Math.floor(rootOffset / this.sectorSize), 'mini stream', visited)
            const length = Math.min(MINI_SECTOR_BYTES, stream.size - index * MINI_SECTOR_BYTES)
            const part = data.subarray(index * MINI_SECTOR_BYTES, index * MINI_SECTOR_BYTES + length)
            await readAt(this.access, part, length, (sector + 1) * this.sectorSize + (rootOffset % this.sectorSize), sector)
            const fatSector = await this.sectorAtIndex(this.miniFatStart, Math.floor(mini / perFatSector), 'MiniFAT', visited)
            const table = Buffer.alloc(this.sectorSize)
            await readSectorInto(this.access, table, fatSector, this.sectorSize)
            const following = table.readUInt32LE((mini % perFatSector) * 4)
            if (index < needed - 1) {
                if (following === ENDOFCHAIN) throw shortError(stream)
                mini = following
            }
        }
        return data
    }

    private async sectorAtIndex(start: number, index: number, chain: string, visited: Uint8Array): Promise<number> {
        visited.fill(0)
        let sector = start
        for (let step = 0; step < index; step++) {
            if (sector >= this.sectorCount) throw sectorError(sector)
            markVisited(visited, sector, chain)
            sector = await this.next(sector)
        }
        if (sector >= this.sectorCount) throw sectorError(sector)
        return sector
    }
}

function closedError(): XlsxReadError {
    return new XlsxReadError('CLOSED', 'The workbook is closed')
}

function shortError(stream: CfbStream): XlsxReadError {
    return badXls(`The stream ${stream.name} ends before its declared size of ${stream.size} bytes.`)
}

function spend(budget: ReadBudget, bytes: number): void {
    budget.remaining -= bytes
    if (budget.remaining < 0) throw budgetError(budget)
}

export function budgetError(budget: ReadBudget): XlsxReadError {
    return new XlsxReadError('LIMIT', `The reader read more than ${budget.limit} bytes from the .xls streams. This is the maxUncompressedBytes limit.`)
}

function markVisited(visited: Uint8Array, sector: number, chain: string): void {
    const byte = sector >>> 3
    const bit = 1 << (sector & 7)
    if ((visited[byte] & bit) !== 0) throw loopError(chain)
    visited[byte] |= bit
}

function viewAt(access: RandomAccess, position: number, length: number, sector: number): Buffer | undefined {
    try {
        return access.view(position, length)
    } catch (error) {
        if (error instanceof ShortReadError) throw badXls(`The compound file ends inside sector ${sector}.`)
        throw error
    }
}

async function readAt(access: RandomAccess, target: Buffer, length: number, position: number, sector: number): Promise<void> {
    try {
        await access.readInto(target, length, position)
    } catch (error) {
        if (error instanceof ShortReadError) throw badXls(`The compound file ends inside sector ${sector < 0 ? 0 : sector}.`)
        throw error
    }
}

async function readSectorInto(access: RandomAccess, target: Buffer, sector: number, sectorSize: number): Promise<void> {
    const position = (sector + 1) * sectorSize
    const length = Math.min(sectorSize, access.size - position)
    if (length > 0) await readAt(access, target, length, position, sector)
}
