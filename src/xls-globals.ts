import {
    BIFF_MAX_SUBSTREAM_DEPTH, BiffRecordHandler, BiffRecordReader, REC_BOF, REC_BOUNDSHEET, REC_CONTINUE, REC_DATEMODE, REC_EOF,
    REC_FILEPASS, REC_FORMAT, REC_SST, REC_XF, UnicodeStringAssembler, readUnicodeString, shortRecord
} from './biff-records'
import { CompoundFile, ReadBudget } from './cfb-reader'
import { DateStyleFlags, MAX_CUSTOM_NUMBER_FORMATS, MAX_STYLE_ENTRIES } from './read-styles'
import { isBuiltinDateFormat, isDateFormatCode } from './read-values'
import { SharedStringTable } from './shared-strings'
import { decryptedChunks } from './xls-decryptor'
import { XlsKeys, parseFilePass, unlockXls } from './xls-encryption'
import { MAX_SHEETS, SheetInfo, SheetState } from './xlsx-reader'
import { XlsxReadError } from './xlsx-read-error'
import { StreamRegistry } from './zip-reader'

const BIFF8_VERSION = 0x0600
const BOF_GLOBALS = 0x0005
export const SHEET_KIND_WORKSHEET = 0
const SHEET_KIND_CHART = 2

export interface XlsGlobals {
    sheets: SheetInfo[]
    sheetOffsets: number[]
    sheetKinds: number[]
    sheetEnds: number[]
    date1904: boolean
    dataOffset: number
    encryption: XlsEncryption | undefined
}

export interface XlsEncryption {
    keys: XlsKeys
    /** The first byte after the FILEPASS record. */
    encryptedFrom: number
}

export interface XlsGlobalsData {
    strings: SharedStringTable | undefined
    dateStyles: DateStyleFlags
}

function biff5Error(): XlsxReadError {
    return new XlsxReadError('UNSUPPORTED',
        'The file is an Excel 5.0 or 95 workbook (BIFF5). The reader opens only Excel 97-2003 .xls files (BIFF8). Open the file in Excel and save it as .xlsx.')
}

function startError(): XlsxReadError {
    return new XlsxReadError('BAD_XLS', 'The Workbook stream does not start with a workbook BOF record.')
}

abstract class GlobalsHandlerBase implements BiffRecordHandler {
    done = false
    protected depth = 0

    abstract record(id: number, data: Buffer, start: number, length: number, streamOffset: number): void

    protected enter(streamOffset: number): void {
        this.depth++
        if (this.depth > BIFF_MAX_SUBSTREAM_DEPTH) {
            throw new XlsxReadError('BAD_XLS', `The workbook globals have substreams nested more than ${BIFF_MAX_SUBSTREAM_DEPTH} levels deep (byte ${streamOffset}).`)
        }
    }

    protected leave(): void {
        this.depth--
        if (this.depth === 0) this.done = true
    }
}

class OpenHandler extends GlobalsHandlerBase {
    readonly sheets: SheetInfo[] = []
    readonly sheetOffsets: number[] = []
    readonly sheetKinds: number[] = []
    date1904 = false
    dataOffset = -1
    globalsEnd = 0
    filePass: Buffer | undefined
    encryptedFrom = 0
    private started = false

    record(id: number, data: Buffer, start: number, length: number, streamOffset: number): void {
        if (!this.started) {
            if (id !== REC_BOF) throw startError()
            this.checkBof(data, start, length, streamOffset)
            this.started = true
            this.depth = 1
            return
        }
        if (id === REC_BOF) {
            this.enter(streamOffset)
        } else if (id === REC_EOF) {
            this.leave()
            if (this.done) this.globalsEnd = streamOffset + 4 + length
        } else if (this.depth === 1) {
            this.globalRecord(id, data, start, length, streamOffset)
        }
    }

    private checkBof(data: Buffer, start: number, length: number, streamOffset: number): void {
        if (length < 4) throw shortRecord(REC_BOF, streamOffset)
        if (data.readUInt16LE(start) !== BIFF8_VERSION) throw biff5Error()
        if (data.readUInt16LE(start + 2) !== BOF_GLOBALS) throw startError()
    }

    private globalRecord(id: number, data: Buffer, start: number, length: number, streamOffset: number): void {
        switch (id) {
            case REC_FILEPASS:
                if (this.filePass !== undefined) throw new XlsxReadError('BAD_XLS', 'The .xls file has two FILEPASS records.')
                this.filePass = Buffer.from(data.subarray(start, start + length))
                this.encryptedFrom = streamOffset + 4 + length
                this.done = true
                break
            case REC_DATEMODE:
                if (length < 2) throw shortRecord(id, streamOffset)
                this.date1904 = data.readUInt16LE(start) === 1
                break
            case REC_BOUNDSHEET:
                this.boundSheet(data, start, length, streamOffset)
                break
            case REC_FORMAT:
            case REC_XF:
            case REC_SST:
                if (this.dataOffset === -1) this.dataOffset = streamOffset
                break
        }
    }

    private boundSheet(data: Buffer, start: number, length: number, streamOffset: number): void {
        if (length < 8) throw shortRecord(REC_BOUNDSHEET, streamOffset)
        const kind = data[start + 5]
        if (kind !== 0 && kind !== 1 && kind !== 2) return
        if (this.sheets.length >= MAX_SHEETS) throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_SHEETS} sheets`)
        const count = data[start + 6]
        const high = (data[start + 7] & 1) !== 0
        const byteCount = high ? count * 2 : count
        if (8 + byteCount > length) throw shortRecord(REC_BOUNDSHEET, streamOffset)
        const hidden = data[start + 4] & 3
        const state: SheetState = hidden === 1 ? 'hidden' : hidden === 2 ? 'veryHidden' : 'visible'
        this.sheetOffsets.push(data.readUInt32LE(start))
        this.sheetKinds.push(kind)
        this.sheets.push({
            name: data.toString(high ? 'utf16le' : 'latin1', start + 8, start + 8 + byteCount),
            index: this.sheets.length,
            state,
            type: kind === SHEET_KIND_WORKSHEET ? 'worksheet' : kind === SHEET_KIND_CHART ? 'chartsheet' : 'other'
        })
    }
}

class DataHandler extends GlobalsHandlerBase {
    strings: SharedStringTable | undefined
    private readonly customFormats = new Map<number, boolean>()
    private xfFormats = new Uint16Array(256)
    xfCount = 0
    private readonly assembler: UnicodeStringAssembler
    private sstOpen = false

    constructor(private readonly maxSharedStringBytes: number) {
        super()
        this.depth = 1
        this.assembler = new UnicodeStringAssembler(text => (this.strings as SharedStringTable).add(text), 'The shared string table ends inside a string.')
    }

    record(id: number, data: Buffer, start: number, length: number, streamOffset: number): void {
        if (this.sstOpen && id !== REC_CONTINUE) {
            this.assembler.end()
            this.sstOpen = false
        }
        switch (id) {
            case REC_BOF: this.enter(streamOffset); break
            case REC_EOF: this.leave(); break
            case REC_CONTINUE:
                if (this.sstOpen) this.assembler.continue(data, start, length)
                break
            case REC_FORMAT:
                if (this.depth === 1) this.format(data, start, length, streamOffset)
                break
            case REC_XF:
                if (this.depth === 1) this.xf(data, start, length, streamOffset)
                break
            case REC_SST:
                if (this.depth !== 1) break
                if (length < 8) throw shortRecord(id, streamOffset)
                if (this.strings === undefined) this.strings = new SharedStringTable(this.maxSharedStringBytes)
                this.sstOpen = true
                this.assembler.begin(data, start + 8, length - 8)
                break
        }
    }

    dateStyleFlags(): DateStyleFlags {
        const flags = new DateStyleFlags()
        for (let index = 0; index < this.xfCount; index++) {
            const format = this.xfFormats[index]
            const custom = this.customFormats.get(format)
            flags.add(custom === undefined ? isBuiltinDateFormat(format) : custom)
        }
        return flags
    }

    private format(data: Buffer, start: number, length: number, streamOffset: number): void {
        if (length < 2) throw shortRecord(REC_FORMAT, streamOffset)
        if (this.customFormats.size >= MAX_CUSTOM_NUMBER_FORMATS) {
            throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_CUSTOM_NUMBER_FORMATS} number formats`)
        }
        const code = readUnicodeString(data, start + 2, start + length, REC_FORMAT, streamOffset)
        this.customFormats.set(data.readUInt16LE(start), isDateFormatCode(code))
    }

    private xf(data: Buffer, start: number, length: number, streamOffset: number): void {
        if (length < 4) throw shortRecord(REC_XF, streamOffset)
        if (this.xfCount >= MAX_STYLE_ENTRIES) {
            throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_STYLE_ENTRIES} cell styles`)
        }
        if (this.xfCount === this.xfFormats.length) {
            const larger = new Uint16Array(this.xfFormats.length * 2)
            larger.set(this.xfFormats)
            this.xfFormats = larger
        }
        this.xfFormats[this.xfCount++] = data.readUInt16LE(start + 2)
    }
}

/** The pieces of the Workbook stream from `offset`, decrypted for a file with a password. */
export function workbookChunks(
    file: CompoundFile, offset: number, registry: StreamRegistry, budget: ReadBudget | undefined, encryption: XlsEncryption | undefined, end?: number
): AsyncGenerator<Buffer, void, undefined> {
    const chunks = file.chunks(file.workbook, offset, registry, budget, end)
    return encryption === undefined ? chunks : decryptedChunks(chunks, encryption.keys, encryption.encryptedFrom, offset)
}

async function runPass(
    file: CompoundFile, offset: number, handler: BiffRecordHandler, registry: StreamRegistry, budget: ReadBudget | undefined,
    encryption: XlsEncryption | undefined
): Promise<void> {
    const reader = new BiffRecordReader(handler, file.workbook.name, offset)
    const chunks = workbookChunks(file, offset, registry, budget, encryption)
    try {
        for await (const chunk of chunks) {
            reader.write(chunk)
            if (handler.done) return
        }
        reader.end()
    } finally {
        await chunks.return(undefined)
    }
    throw new XlsxReadError('BAD_XLS', 'The Workbook stream ends before the end of the workbook globals.')
}

/**
 * Gives the end byte of each sheet: the start of the next sheet in offset order, or the end of the stream.
 * The ranges do not overlap, so a read of all sheets reads each byte of the stream one time at most.
 */
function sheetRanges(sheets: SheetInfo[], offsets: number[], globalsEnd: number, streamSize: number): number[] {
    const order: number[] = []
    for (let index = 0; index < sheets.length; index++) {
        const offset = offsets[index]
        if (offset >= streamSize) {
            throw new XlsxReadError('BAD_XLS', `The sheet "${sheets[index].name}" starts at byte ${offset}, outside the Workbook stream.`)
        }
        if (offset < globalsEnd) {
            throw new XlsxReadError('BAD_XLS',
                `The sheet "${sheets[index].name}" starts at byte ${offset}, inside the workbook globals (they end at byte ${globalsEnd}).`)
        }
        order.push(index)
    }
    order.sort((a, b) => offsets[a] - offsets[b])
    const ends: number[] = new Array(sheets.length)
    for (let position = 0; position < order.length; position++) {
        const index = order[position]
        if (position + 1 === order.length) {
            ends[index] = streamSize
            continue
        }
        const next = order[position + 1]
        if (offsets[next] === offsets[index]) {
            throw new XlsxReadError('BAD_XLS',
                `The sheets "${sheets[index].name}" and "${sheets[next].name}" start at the same byte ${offsets[index]} of the Workbook stream.`)
        }
        ends[index] = offsets[next]
    }
    return ends
}

/**
 * Reads the workbook globals: the sheet list, the date system and the start of the string and style records. It decodes no strings.
 * A FILEPASS record stops the first pass. After the check of the password, a second pass reads the rest decrypted.
 */
export async function readXlsGlobals(
    file: CompoundFile, registry: StreamRegistry, budget: ReadBudget | undefined, password: string | undefined
): Promise<XlsGlobals> {
    const handler = new OpenHandler()
    await runPass(file, 0, handler, registry, budget, undefined)
    const encryption: XlsEncryption | undefined = handler.filePass === undefined
        ? undefined
        : { keys: unlockXls(parseFilePass(handler.filePass), password), encryptedFrom: handler.encryptedFrom }
    try {
        if (encryption !== undefined) {
            handler.done = false
            await runPass(file, encryption.encryptedFrom, handler, registry, budget, encryption)
        }
        return {
            sheets: handler.sheets,
            sheetOffsets: handler.sheetOffsets,
            sheetKinds: handler.sheetKinds,
            sheetEnds: sheetRanges(handler.sheets, handler.sheetOffsets, handler.globalsEnd, file.workbook.size),
            date1904: handler.date1904,
            dataOffset: handler.dataOffset,
            encryption
        }
    } catch (error) {
        encryption?.keys.clear()
        throw error
    }
}

/** Reads the shared strings, the number formats and the cell styles. The format map and the style list are dropped at the end. */
export async function loadXlsGlobalsData(
    file: CompoundFile, globals: XlsGlobals, maxSharedStringBytes: number, registry: StreamRegistry, budget: ReadBudget | undefined
): Promise<XlsGlobalsData> {
    if (globals.dataOffset === -1) return { strings: undefined, dateStyles: new DateStyleFlags() }
    const handler = new DataHandler(maxSharedStringBytes)
    await runPass(file, globals.dataOffset, handler, registry, budget, globals.encryption)
    handler.strings?.finish()
    return { strings: handler.strings, dateStyles: handler.dateStyleFlags() }
}
