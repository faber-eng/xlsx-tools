/** Writes a compound file of version 3 [MS-CFB] from start to end. It computes each FAT and DIFAT sector when it writes it, and holds no table. */

const SECTOR_BYTES = 512
const MINI_SECTOR_BYTES = 64
const MINI_STREAM_CUTOFF = 4096
const ENTRIES_PER_SECTOR = SECTOR_BYTES / 4
const HEADER_DIFAT_ENTRIES = 109
const DIFAT_ENTRIES = ENTRIES_PER_SECTOR - 1
const DIRECTORY_ENTRY_BYTES = 128
const SECTORS_PER_WRITE = 128

const DIFAT_SECTOR = 0xfffffffc
const FAT_SECTOR = 0xfffffffd
const END_OF_CHAIN = 0xfffffffe
const FREE_SECTOR = 0xffffffff
const NO_ENTRY = 0xffffffff

const TYPE_STORAGE = 1
const TYPE_STREAM = 2
const TYPE_ROOT = 5
const BLACK = 1

export interface CfbStream {
    name: string
    size: number
    /** Gives exactly `size` bytes. The write function can keep each chunk. */
    chunks: () => AsyncIterable<Buffer> | Iterable<Buffer>
}

export interface CfbStorage {
    name: string
    children: CfbNode[]
}

export type CfbNode = CfbStream | CfbStorage

export type CfbWrite = (chunk: Buffer) => Promise<void>

interface Entry {
    name: string
    type: number
    left: number
    right: number
    child: number
    start: number
    size: number
    stream?: CfbStream
}

interface Chain {
    first: number
    count: number
}

interface Layout {
    difat: number
    fat: number
    chains: Chain[]
    total: number
}

function isStorage(node: CfbNode): node is CfbStorage {
    return (node as CfbStorage).children !== undefined
}

function newEntry(name: string, type: number, size: number, stream?: CfbStream): Entry {
    return { name, type, left: NO_ENTRY, right: NO_ENTRY, child: NO_ENTRY, start: 0, size, stream }
}

/** The order of siblings [MS-CFB 2.6.4]: the shorter name first, then the upper case text. */
function compareNames(first: string, second: string): number {
    if (first.length !== second.length) return first.length - second.length
    const left = first.toUpperCase()
    const right = second.toUpperCase()
    return left === right ? 0 : left < right ? -1 : 1
}

/** A balanced binary search tree. Gives the index of its top entry. */
function linkSiblings(entries: Entry[], sorted: number[], first: number, end: number): number {
    if (first >= end) return NO_ENTRY
    const middle = (first + end) >> 1
    const entry = entries[sorted[middle]]
    entry.left = linkSiblings(entries, sorted, first, middle)
    entry.right = linkSiblings(entries, sorted, middle + 1, end)
    return sorted[middle]
}

function addChildren(entries: Entry[], parent: number, children: CfbNode[]): void {
    const added: number[] = []
    for (let index = 0; index < children.length; index++) {
        const node = children[index]
        added.push(entries.length)
        entries.push(isStorage(node) ? newEntry(node.name, TYPE_STORAGE, 0) : newEntry(node.name, TYPE_STREAM, node.size, node))
    }
    for (let index = 0; index < children.length; index++) {
        const node = children[index]
        if (isStorage(node)) addChildren(entries, added[index], node.children)
    }
    const sorted = added.slice().sort((first, second) => compareNames(entries[first].name, entries[second].name))
    entries[parent].child = linkSiblings(entries, sorted, 0, sorted.length)
}

/** The FAT covers its own sectors and the DIFAT sectors, so both counts grow until they fit. */
function layOut(chainSectors: number[]): Layout {
    let content = 0
    for (let index = 0; index < chainSectors.length; index++) content += chainSectors[index]
    let fat = 0
    let difat = 0
    for (;;) {
        const fatNeeded = Math.ceil((content + fat + difat) / ENTRIES_PER_SECTOR)
        const difatNeeded = fatNeeded > HEADER_DIFAT_ENTRIES ? Math.ceil((fatNeeded - HEADER_DIFAT_ENTRIES) / DIFAT_ENTRIES) : 0
        if (fatNeeded === fat && difatNeeded === difat) break
        fat = fatNeeded
        difat = difatNeeded
    }
    const chains: Chain[] = []
    let next = difat + fat
    for (let index = 0; index < chainSectors.length; index++) {
        chains.push({ first: next, count: chainSectors[index] })
        next += chainSectors[index]
    }
    return { difat, fat, chains, total: next }
}

function fatEntry(layout: Layout, sector: number): number {
    if (sector < layout.difat) return DIFAT_SECTOR
    if (sector < layout.difat + layout.fat) return FAT_SECTOR
    if (sector >= layout.total) return FREE_SECTOR
    for (let index = 0; index < layout.chains.length; index++) {
        const chain = layout.chains[index]
        if (sector < chain.first + chain.count) return sector === chain.first + chain.count - 1 ? END_OF_CHAIN : sector + 1
    }
    return FREE_SECTOR
}

function chainStart(chain: Chain): number {
    return chain.count === 0 ? END_OF_CHAIN : chain.first
}

function headerSector(layout: Layout, directory: Chain, miniFat: Chain): Buffer {
    const header = Buffer.alloc(SECTOR_BYTES)
    header.write('d0cf11e0a1b11ae1', 0, 'hex')
    header.writeUInt16LE(0x3e, 24)
    header.writeUInt16LE(3, 26)
    header.writeUInt16LE(0xfffe, 28)
    header.writeUInt16LE(9, 30)
    header.writeUInt16LE(6, 32)
    header.writeUInt32LE(layout.fat, 44)
    header.writeUInt32LE(chainStart(directory), 48)
    header.writeUInt32LE(MINI_STREAM_CUTOFF, 56)
    header.writeUInt32LE(chainStart(miniFat), 60)
    header.writeUInt32LE(miniFat.count, 64)
    header.writeUInt32LE(layout.difat > 0 ? 0 : END_OF_CHAIN, 68)
    header.writeUInt32LE(layout.difat, 72)
    for (let index = 0; index < HEADER_DIFAT_ENTRIES; index++) {
        header.writeUInt32LE(index < layout.fat ? layout.difat + index : FREE_SECTOR, 76 + index * 4)
    }
    return header
}

async function writeSectors(count: number, fill: (sector: Buffer, index: number) => void, write: CfbWrite): Promise<void> {
    for (let first = 0; first < count; first += SECTORS_PER_WRITE) {
        const sectors = Math.min(SECTORS_PER_WRITE, count - first)
        const block = Buffer.alloc(sectors * SECTOR_BYTES)
        for (let index = 0; index < sectors; index++) fill(block.subarray(index * SECTOR_BYTES, (index + 1) * SECTOR_BYTES), first + index)
        await write(block)
    }
}

function writeDifat(layout: Layout, write: CfbWrite): Promise<void> {
    return writeSectors(layout.difat, (sector, index) => {
        for (let position = 0; position < DIFAT_ENTRIES; position++) {
            const fatIndex = HEADER_DIFAT_ENTRIES + index * DIFAT_ENTRIES + position
            sector.writeUInt32LE(fatIndex < layout.fat ? layout.difat + fatIndex : FREE_SECTOR, position * 4)
        }
        sector.writeUInt32LE(index === layout.difat - 1 ? END_OF_CHAIN : index + 1, DIFAT_ENTRIES * 4)
    }, write)
}

function writeFat(layout: Layout, write: CfbWrite): Promise<void> {
    return writeSectors(layout.fat, (sector, index) => {
        const first = index * ENTRIES_PER_SECTOR
        for (let position = 0; position < ENTRIES_PER_SECTOR; position++) sector.writeUInt32LE(fatEntry(layout, first + position), position * 4)
    }, write)
}

async function writeStream(stream: CfbStream, write: CfbWrite): Promise<void> {
    let written = 0
    for await (const chunk of stream.chunks()) {
        written += chunk.length
        await write(chunk)
    }
    if (written !== stream.size) throw new Error(`The stream ${stream.name} of the compound file has ${written} bytes, not ${stream.size}`)
}

function writeDirectoryEntry(target: Buffer, entry: Entry | undefined): void {
    target.writeUInt32LE(entry?.left ?? NO_ENTRY, 68)
    target.writeUInt32LE(entry?.right ?? NO_ENTRY, 72)
    target.writeUInt32LE(entry?.child ?? NO_ENTRY, 76)
    if (entry === undefined) return
    target.write(entry.name, 0, 'utf16le')
    target.writeUInt16LE((entry.name.length + 1) * 2, 64)
    target.writeUInt8(entry.type, 66)
    target.writeUInt8(BLACK, 67)
    target.writeUInt32LE(entry.start, 116)
    target.writeUInt32LE(entry.size, 120)
}

/**
 * Writes the children of the root entry. Streams of 4,096 bytes or more come first, in the order of the tree, then the mini stream
 * with the smaller ones. So a small stream can depend on the bytes of a large one, or of a small one before it.
 */
export async function writeCompoundFile(children: CfbNode[], write: CfbWrite): Promise<void> {
    const entries: Entry[] = [newEntry('Root Entry', TYPE_ROOT, 0)]
    addChildren(entries, 0, children)

    const large: Entry[] = []
    const small: Entry[] = []
    const miniNext: number[] = []
    for (let index = 0; index < entries.length; index++) {
        const entry = entries[index]
        if (entry.stream === undefined) continue
        if (entry.size >= MINI_STREAM_CUTOFF) {
            large.push(entry)
            continue
        }
        small.push(entry)
        const count = Math.ceil(entry.size / MINI_SECTOR_BYTES)
        entry.start = count === 0 ? END_OF_CHAIN : miniNext.length
        for (let sector = 1; sector <= count; sector++) miniNext.push(sector === count ? END_OF_CHAIN : miniNext.length + 1)
    }

    const directorySectors = Math.ceil(entries.length * DIRECTORY_ENTRY_BYTES / SECTOR_BYTES)
    const miniFatSectors = Math.ceil(miniNext.length / ENTRIES_PER_SECTOR)
    const miniStreamSectors = Math.ceil(miniNext.length * MINI_SECTOR_BYTES / SECTOR_BYTES)
    const chainSectors: number[] = []
    for (let index = 0; index < large.length; index++) chainSectors.push(Math.ceil(large[index].size / SECTOR_BYTES))
    chainSectors.push(directorySectors, miniFatSectors, miniStreamSectors)
    const layout = layOut(chainSectors)
    const directory = layout.chains[large.length]
    const miniFat = layout.chains[large.length + 1]
    for (let index = 0; index < large.length; index++) large[index].start = layout.chains[index].first
    entries[0].start = chainStart(layout.chains[large.length + 2])
    entries[0].size = miniNext.length * MINI_SECTOR_BYTES

    await write(headerSector(layout, directory, miniFat))
    await writeDifat(layout, write)
    await writeFat(layout, write)
    for (let index = 0; index < large.length; index++) {
        const entry = large[index]
        await writeStream(entry.stream as CfbStream, write)
        const rest = entry.size % SECTOR_BYTES
        if (rest > 0) await write(Buffer.alloc(SECTOR_BYTES - rest))
    }

    const entriesPerSector = SECTOR_BYTES / DIRECTORY_ENTRY_BYTES
    await writeSectors(directorySectors, (sector, index) => {
        for (let position = 0; position < entriesPerSector; position++) {
            writeDirectoryEntry(sector.subarray(position * DIRECTORY_ENTRY_BYTES, (position + 1) * DIRECTORY_ENTRY_BYTES), entries[index * entriesPerSector + position])
        }
    }, write)
    await writeSectors(miniFatSectors, (sector, index) => {
        for (let position = 0; position < ENTRIES_PER_SECTOR; position++) {
            const miniSector = index * ENTRIES_PER_SECTOR + position
            sector.writeUInt32LE(miniSector < miniNext.length ? miniNext[miniSector] : FREE_SECTOR, position * 4)
        }
    }, write)

    const mini = Buffer.alloc(miniStreamSectors * SECTOR_BYTES)
    for (let index = 0; index < small.length; index++) {
        const entry = small[index]
        let at = entry.start * MINI_SECTOR_BYTES
        await writeStream(entry.stream as CfbStream, async chunk => {
            chunk.copy(mini, at)
            at += chunk.length
        })
    }
    if (mini.length > 0) await write(mini)
}
