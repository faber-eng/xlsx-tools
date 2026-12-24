import { damagedEncryption } from './encryption-info'
import { RandomAccess, READ_BLOCK_BYTES, ShortReadError } from './random-access'
import { XlsxReadError } from './xlsx-read-error'
import { StreamRegistry } from './zip-reader'

export const CFB_HEADER_BYTES = 512
export const CFB_MAX_FAT_SECTORS = 65536
export const CFB_MAX_DIRECTORY_ENTRIES = 65536
export const CFB_MINI_STREAM_CUTOFF = 4096
export const CFB_RESIDENT_FAT_BYTES = 8 * 1024 * 1024

const CFB_HEADER_DIFAT_ENTRIES = 109
const SECTORS_PER_TURN = 65536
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

const NO_WORKBOOK: CfbStream = { name: 'Workbook', size: 0, startSector: ENDOFCHAIN, mini: false }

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

/** The two streams of a file that [MS-OFFCRYPTO] encrypted. */
export interface EncryptionStreams {
    readonly info: CfbStream
    readonly encryptedPackage: CfbStream
}

/** Random access to one stream. It does not need the FAT. `readInto` throws `ShortReadError` when the file is shorter. */
export interface StreamBytes {
    readonly size: number
    readInto(target: Buffer, length: number, offset: number): Promise<void>
}

class MiniStreamBytes implements StreamBytes {
    readonly size: number

    constructor(private readonly data: Buffer) {
        this.size = data.length
    }

    async readInto(target: Buffer, length: number, offset: number): Promise<void> {
        this.data.copy(target, 0, offset, offset + length)
    }
}

/** The sectors of a stream as runs: 8 bytes for each run. */
class SectorRuns implements StreamBytes {
    constructor(
        private readonly access: RandomAccess,
        private readonly sectorSize: number,
        readonly size: number,
        private readonly indexes: Uint32Array,
        private readonly sectors: Uint32Array
    ) {}

    async readInto(target: Buffer, length: number, offset: number): Promise<void> {
        let run = 0
        for (let low = 0, high = this.indexes.length - 1; low <= high;) {
            const middle = (low + high) >> 1
            if (this.indexes[middle] * this.sectorSize <= offset) {
                run = middle
                low = middle + 1
            } else {
                high = middle - 1
            }
        }
        for (let filled = 0; filled < length; run++) {
            const start = this.indexes[run] * this.sectorSize
            const end = run + 1 < this.indexes.length ? this.indexes[run + 1] * this.sectorSize : this.size
            const at = offset + filled
            const take = Math.min(length - filled, end - at)
            await this.access.readInto(target.subarray(filled, filled + take), take, (this.sectors[run] + 1) * this.sectorSize + at - start)
            filled += take
        }
    }
}

/** For a file with so many runs that one number for each sector is smaller. */
class SectorList implements StreamBytes {
    constructor(
        private readonly access: RandomAccess,
        private readonly sectorSize: number,
        readonly size: number,
        private readonly sectors: Uint32Array
    ) {}

    async readInto(target: Buffer, length: number, offset: number): Promise<void> {
        for (let filled = 0; filled < length;) {
            const at = offset + filled
            let index = Math.floor(at / this.sectorSize)
            const first = this.sectors[index]
            const intra = at - index * this.sectorSize
            let available = this.sectorSize - intra
            while (available < length - filled && this.sectors[index + 1] === this.sectors[index] + 1) {
                index++
                available += this.sectorSize
            }
            const take = Math.min(length - filled, available)
            await this.access.readInto(target.subarray(filled, filled + take), take, (first + 1) * this.sectorSize + intra)
            filled += take
        }
    }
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
 * Random access to the streams of a compound file (the container of an .xls file and of an encrypted .xlsx file). It keeps the
 * header, the list of FAT sectors (4 bytes each, 65,536 at most) and the FAT (8 MiB at most, else one sector).
 * It never loads a stream. It holds the sector list of the Workbook stream (4 bytes for each sector of the stream, so the file size divided by 128 at most).
 */
export class CompoundFile {
    private fatTable: Buffer | undefined
    private fatCache: Buffer | undefined
    private fatCacheIndex = -1
    private readonly sectorLists = new Map<CfbStream, Promise<Uint32Array>>()
    private readonly miniData = new Map<CfbStream, Promise<Buffer>>()

    private constructor(
        private readonly access: RandomAccess,
        private readonly sectorSize: number,
        private readonly sectorCount: number,
        private readonly fatSectors: Uint32Array,
        private readonly miniFatStart: number,
        private readonly miniFatCount: number,
        private readonly rootStart: number,
        private readonly rootSize: number,
        readonly workbook: CfbStream,
        /** Set for an encrypted package. `workbook` is then an empty stream. */
        readonly encryption: EncryptionStreams | undefined
    ) {}

    static async open(access: RandomAccess, residentFatBytes = CFB_RESIDENT_FAT_BYTES): Promise<CompoundFile> {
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
        // Some writers declare more MiniFAT sectors than the chain has. POI and calamine follow the chain, so the count is only an upper bound.
        const miniFatCount = Math.min(header.readUInt32LE(64), sectorCount)
        if (miniFatCount > 0 && miniFatStart >= sectorCount) throw sectorError(miniFatStart)
        const difatStart = header.readUInt32LE(68)
        const difatCount = header.readUInt32LE(72)
        if (difatCount > sectorCount) throw headerError('the DIFAT sector count is larger than the file')

        const fatSectors = await CompoundFile.readFatSectorList(access, header, sectorSize, sectorCount, fatCount, difatStart, difatCount)
        const probe = new CompoundFile(access, sectorSize, sectorCount, fatSectors, miniFatStart, miniFatCount, 0, 0,
            NO_WORKBOOK, undefined)
        await probe.loadResidentFat(residentFatBytes)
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
        let info = -1
        let encryptedPackage = -1
        while (stack.length > 0) {
            const id = stack.pop() as number
            if (id >= table.count) throw badXls(`The compound file directory refers to entry ${id}, which does not exist.`)
            markVisited(seen, id, 'directory')
            const kind = table.kinds[id]
            if (kind === NAME_WORKBOOK && workbook === -1) workbook = id
            else if (kind === NAME_BOOK && book === -1) book = id
            else if (kind === NAME_ENCRYPTION_INFO && info === -1) info = id
            else if (kind === NAME_ENCRYPTED_PACKAGE && encryptedPackage === -1) encryptedPackage = id
            if (table.lefts[id] !== NOSTREAM) stack.push(table.lefts[id])
            if (table.rights[id] !== NOSTREAM) stack.push(table.rights[id])
        }
        const streamOf = (id: number, name: string): CfbStream => {
            const size = table.sizes[id]
            if (size > limit) throw badXls(`The stream ${name} declares ${size} bytes, more than the file can hold.`)
            return { name, size, startSector: table.starts[id], mini: size < CFB_MINI_STREAM_CUTOFF }
        }
        let stream = NO_WORKBOOK
        let encryption: EncryptionStreams | undefined
        if (workbook !== -1) {
            stream = streamOf(workbook, 'Workbook')
        } else if (info !== -1 && encryptedPackage !== -1) {
            encryption = { info: streamOf(info, 'EncryptionInfo'), encryptedPackage: streamOf(encryptedPackage, 'EncryptedPackage') }
        } else {
            if (info !== -1 || encryptedPackage !== -1) throw damagedEncryption()
            if (book !== -1) {
                throw new XlsxReadError('UNSUPPORTED',
                    'The file is an Excel 5.0 or 95 workbook (BIFF5). The reader opens only Excel 97-2003 .xls files (BIFF8). Open the file in Excel and save it as .xlsx.')
            }
            throw new XlsxReadError('MISSING_PART', 'The compound file has no Workbook stream. It is not an .xls file.')
        }
        const opened = new CompoundFile(this.access, this.sectorSize, this.sectorCount, this.fatSectors,
            this.miniFatStart, this.miniFatCount, table.starts[0], rootSize, stream, encryption)
        opened.fatTable = this.fatTable
        return opened
    }

    /**
     * Gives access to one stream that stays valid after `releaseTables`. A stream in the mini stream is copied to memory,
     * 4,095 bytes at most.
     */
    async streamBytes(stream: CfbStream): Promise<StreamBytes> {
        if (stream.mini) return new MiniStreamBytes(await this.cachedMini(stream))
        const count = Math.ceil(stream.size / this.sectorSize)
        const visited = new Uint8Array((this.sectorCount + 7) >> 3)
        let indexes: Uint32Array = new Uint32Array(16)
        let firsts: Uint32Array = new Uint32Array(16)
        let runs = 0
        let list: Uint32Array | undefined
        let sector = stream.startSector
        let previous = -2
        for (let index = 0; index < count; index++) {
            if (sector >= this.sectorCount) throw sectorError(sector)
            markVisited(visited, sector, stream.name)
            if (list !== undefined) {
                list[index] = sector
            } else if (sector !== previous + 1) {
                if ((runs + 1) * 2 > count) {
                    list = new Uint32Array(count)
                    for (let run = 0; run < runs; run++) {
                        const end = run + 1 < runs ? indexes[run + 1] : index
                        for (let at = indexes[run]; at < end; at++) list[at] = firsts[run] + at - indexes[run]
                    }
                    list[index] = sector
                } else {
                    if (runs === indexes.length) {
                        indexes = doubled(indexes)
                        firsts = doubled(firsts)
                    }
                    indexes[runs] = index
                    firsts[runs++] = sector
                }
            }
            previous = sector
            if (this.fatTable !== undefined && index % SECTORS_PER_TURN === SECTORS_PER_TURN - 1) await nextTurn()
            const following = await this.next(sector)
            if (index + 1 < count) {
                if (following === ENDOFCHAIN) throw shortError(stream)
                sector = following
            }
        }
        if (list !== undefined) return new SectorList(this.access, this.sectorSize, stream.size, list)
        return new SectorRuns(this.access, this.sectorSize, stream.size, indexes.slice(0, runs), firsts.slice(0, runs))
    }

    /** Frees the FAT and the cached streams. Call it when no more `chunks` or `streamBytes` calls follow. */
    releaseTables(): void {
        this.fatTable = undefined
        this.fatCache = undefined
        this.fatCacheIndex = -1
        this.sectorLists.clear()
        this.miniData.clear()
    }

    /**
     * A FAT of 8 MiB or less (a file of 1 GiB or less with 512-byte sectors) stays in memory. A hostile chain that
     * jumps between FAT sectors then costs no read for each step. A bigger FAT uses one cached sector.
     */
    private async loadResidentFat(limit: number): Promise<void> {
        const bytes = this.fatSectors.length * this.sectorSize
        if (bytes === 0 || bytes > limit) return
        const table = Buffer.alloc(bytes)
        for (let index = 0; index < this.fatSectors.length; index++) {
            const sector = this.fatSectors[index]
            const position = (sector + 1) * this.sectorSize
            const length = Math.min(this.sectorSize, this.access.size - position)
            if (length > 0) await readAt(this.access, table.subarray(index * this.sectorSize, (index + 1) * this.sectorSize), length, position, sector)
        }
        this.fatTable = table
    }

    private async next(sector: number): Promise<number> {
        if (this.fatTable !== undefined) {
            if (sector * 4 >= this.fatTable.length) throw sectorError(sector)
            return this.fatTable.readUInt32LE(sector * 4)
        }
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
    async *chunks(stream: CfbStream, offset: number, registry: StreamRegistry, budget: ReadBudget | undefined, end = stream.size): AsyncGenerator<Buffer, void, undefined> {
        const limit = Math.min(end, stream.size)
        if (offset >= limit) return
        if (stream.mini) {
            if (registry.closed) throw closedError()
            const data = await this.cachedMini(stream)
            const piece = data.subarray(offset, limit)
            if (budget !== undefined) spend(budget, piece.length)
            yield piece
            return
        }
        const sectorSize = this.sectorSize
        const sectors = await this.cachedSectorList(stream)
        const maxRunSectors = Math.max(1, Math.floor(READ_BLOCK_BYTES / sectorSize))
        let index = Math.floor(offset / sectorSize)
        let remaining = limit - index * sectorSize
        let intra = offset - index * sectorSize
        let block: Buffer | undefined
        while (remaining > 0) {
            const first = sectors[index]
            let count = 1
            while (count < maxRunSectors && count * sectorSize < remaining && sectors[index + count] === first + count) count++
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
            index += count
            if (budget !== undefined) spend(budget, piece.length)
            yield piece
        }
    }

    private cachedSectorList(stream: CfbStream): Promise<Uint32Array> {
        let list = this.sectorLists.get(stream)
        if (list === undefined) {
            list = this.chainSectors(stream.startSector, Math.ceil(stream.size / this.sectorSize), stream.name, stream)
            this.sectorLists.set(stream, list)
            list.catch(() => { this.sectorLists.delete(stream) })
        }
        return list
    }

    private cachedMini(stream: CfbStream): Promise<Buffer> {
        let data = this.miniData.get(stream)
        if (data === undefined) {
            data = this.readMini(stream)
            this.miniData.set(stream, data)
            data.catch(() => { this.miniData.delete(stream) })
        }
        return data
    }

    /**
     * Walks a chain one time and gives its first `count` sectors. `count` is at most the sector count of the file,
     * so the list and the visited bitset have the same bound, and the walk reads each FAT entry at most one time.
     */
    private async chainSectors(start: number, count: number, chain: string, stream?: CfbStream, upToCount = false): Promise<Uint32Array> {
        const sectors = new Uint32Array(count)
        if (count === 0) return sectors
        const visited = new Uint8Array((this.sectorCount + 7) >> 3)
        let sector = start
        for (let index = 0; index < count; index++) {
            if (sector >= this.sectorCount) throw sectorError(sector)
            markVisited(visited, sector, chain)
            sectors[index] = sector
            if (this.fatTable !== undefined && index % SECTORS_PER_TURN === SECTORS_PER_TURN - 1) await nextTurn()
            const following = await this.next(sector)
            if (index + 1 < count) {
                if (following === ENDOFCHAIN) {
                    if (upToCount) return sectors.subarray(0, index + 1)
                    throw stream === undefined ? shortChainError(chain) : shortError(stream)
                }
                sector = following
            }
        }
        return sectors
    }

    private async readMini(stream: CfbStream): Promise<Buffer> {
        const perFatSector = this.sectorSize >> 2
        const miniFatSectors = await this.chainSectors(this.miniFatStart, this.miniFatCount, 'MiniFAT', undefined, true)
        const miniFatEntries = miniFatSectors.length * perFatSector
        const miniSectorsInStream = Math.floor(this.rootSize / MINI_SECTOR_BYTES)
        const needed = Math.ceil(stream.size / MINI_SECTOR_BYTES)
        const chain = new Uint32Array(needed)
        let table: Buffer | undefined
        let tableIndex = -1
        let mini = stream.startSector
        let lastRootIndex = 0
        for (let index = 0; index < needed; index++) {
            if (mini >= miniFatEntries || mini >= miniSectorsInStream) throw sectorError(mini)
            for (let before = 0; before < index; before++) {
                if (chain[before] === mini) throw loopError('mini stream')
            }
            chain[index] = mini
            const rootIndex = Math.floor(mini * MINI_SECTOR_BYTES / this.sectorSize)
            if (rootIndex > lastRootIndex) lastRootIndex = rootIndex
            const fatIndex = Math.floor(mini / perFatSector)
            if (table === undefined || tableIndex !== fatIndex) {
                if (table === undefined) table = Buffer.alloc(this.sectorSize)
                await readSectorInto(this.access, table, miniFatSectors[fatIndex], this.sectorSize)
                tableIndex = fatIndex
            }
            const following = table.readUInt32LE((mini % perFatSector) * 4)
            if (index < needed - 1) {
                if (following === ENDOFCHAIN) throw shortError(stream)
                mini = following
            }
        }
        const rootSectors = await this.chainSectors(this.rootStart, lastRootIndex + 1, 'mini stream')
        const data = Buffer.alloc(stream.size)
        for (let index = 0; index < needed; index++) {
            const rootOffset = chain[index] * MINI_SECTOR_BYTES
            const sector = rootSectors[Math.floor(rootOffset / this.sectorSize)]
            const length = Math.min(MINI_SECTOR_BYTES, stream.size - index * MINI_SECTOR_BYTES)
            const part = data.subarray(index * MINI_SECTOR_BYTES, index * MINI_SECTOR_BYTES + length)
            await readAt(this.access, part, length, (sector + 1) * this.sectorSize + (rootOffset % this.sectorSize), sector)
        }
        return data
    }
}

/** With the FAT in memory, a long chain walk runs in microtasks only and starves timers and I/O. */
function nextTurn(): Promise<void> {
    return new Promise(resolve => setImmediate(resolve))
}

function doubled(values: Uint32Array): Uint32Array {
    const larger = new Uint32Array(values.length * 2)
    larger.set(values)
    return larger
}

function shortChainError(chain: string): XlsxReadError {
    return badXls(`The compound file has a ${chain} chain that ends too early.`)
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
