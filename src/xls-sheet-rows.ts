import {
    BIFF_MAX_SUBSTREAM_DEPTH, BiffRecordHandler, REC_ARRAY, REC_BLANK, REC_BOF, REC_BOOLERR, REC_CONTINUE, REC_DBCELL, REC_EOF, REC_FORMULA,
    REC_LABEL, REC_LABELSST, REC_MULBLANK, REC_MULRK, REC_NUMBER, REC_RK, REC_ROW, REC_RSTRING, REC_SHRFMLA, REC_STRING,
    REC_TABLE, UnicodeStringAssembler, decodeRk, errorText, readUnicodeString, shortRecord
} from './biff-records'
import { CellValue } from './cell-values'
import { serialToDate } from './read-values'
import { MAX_ROW_TEXT_CHARS, RowConversion, textLimitError } from './sheet-rows'
import { XlsxReadError } from './xlsx-read-error'
import { columnName } from './xml'

export const XLS_MAX_COLUMNS = 256
export const XLS_MAX_ROWS = 65536
export const XLS_MAX_PENDING_ROWS = 1024
const FLUSHED: CellValue[] = []

const BOF_WORKSHEET = 0x0010
const NO_PENDING = -1

/**
 * Turns the cell records of one sheet into rows. A row of values waits in a sort window of 1,024 rows
 * at most, because a writer can put the cells of a row apart. Excel writes the rows of a block of 32
 * together, so the window holds one block. The rows of one input block wait in the queue until the
 * caller drains it.
 */
export class XlsSheetRows implements BiffRecordHandler {
    done = false
    readonly queueNumbers: number[] = []
    readonly queueValues: CellValue[][] = []
    readonly queueGaps: number[] = []

    private started = false
    private depth = 0
    private readonly present = new Uint8Array(XLS_MAX_ROWS >> 3)
    private readonly windowRows: number[] = []
    private readonly windowValues: CellValue[][] = []
    private readonly windowChars: number[] = []
    private windowStart = 0
    private windowTotalChars = 0
    private lastEmitted = -1
    private lastQueued = 0
    private pendingRow = NO_PENDING
    private pendingColumn = 0
    private stringOpen = false
    private readonly assembler: UnicodeStringAssembler

    constructor(private readonly conversion: RowConversion, private readonly sheetName: string) {
        this.assembler = new UnicodeStringAssembler(text => this.formulaText(text),
            `The sheet "${sheetName}" has a formula text that ends inside a string.`)
    }

    drain(): void {
        this.queueNumbers.length = 0
        this.queueValues.length = 0
        this.queueGaps.length = 0
    }

    record(id: number, data: Buffer, start: number, length: number, streamOffset: number): void {
        if (!this.started) {
            this.firstRecord(id, data, start, length, streamOffset)
            return
        }
        if (this.stringOpen && id !== REC_CONTINUE) {
            this.assembler.end()
            this.stringOpen = false
        }
        if (id === REC_BOF) {
            this.depth++
            if (this.depth > BIFF_MAX_SUBSTREAM_DEPTH) {
                throw new XlsxReadError('BAD_XLS', `The sheet "${this.sheetName}" has substreams nested more than ${BIFF_MAX_SUBSTREAM_DEPTH} levels deep.`)
            }
            return
        }
        if (id === REC_EOF) {
            this.depth--
            if (this.depth === 0) this.finish()
            return
        }
        if (this.depth !== 1) return
        switch (id) {
            case REC_ROW:
                if (length < 2) throw shortRecord(id, streamOffset)
                this.markPresent(data.readUInt16LE(start))
                break
            case REC_BLANK: this.blank(data, start, length, streamOffset); break
            case REC_MULBLANK: this.mulBlank(data, start, length, streamOffset); break
            case REC_NUMBER: this.number(data, start, length, streamOffset); break
            case REC_RK: this.rk(data, start, length, streamOffset); break
            case REC_MULRK: this.mulRk(data, start, length, streamOffset); break
            case REC_LABELSST: this.labelSst(data, start, length, streamOffset); break
            case REC_LABEL:
            case REC_RSTRING: this.label(id, data, start, length, streamOffset); break
            case REC_BOOLERR: this.boolErr(data, start, length, streamOffset); break
            case REC_FORMULA: this.formula(data, start, length, streamOffset); break
            case REC_STRING: this.stringRecord(data, start, length); break
            case REC_CONTINUE:
                if (this.stringOpen) this.assembler.continue(data, start, length)
                break
            case REC_DBCELL:
                this.pendingRow = NO_PENDING
                this.flushAll()
                break
            case REC_SHRFMLA:
            case REC_ARRAY:
            case REC_TABLE:
                break
        }
    }

    private firstRecord(id: number, data: Buffer, start: number, length: number, streamOffset: number): void {
        if (id !== REC_BOF) throw new XlsxReadError('BAD_XLS', `The sheet "${this.sheetName}" does not start with a BOF record.`)
        if (length < 4) throw shortRecord(id, streamOffset)
        if (data.readUInt16LE(start + 2) !== BOF_WORKSHEET) {
            throw new XlsxReadError('UNSUPPORTED', `The sheet "${this.sheetName}" is not a worksheet. The reader reads only worksheets.`)
        }
        this.started = true
        this.depth = 1
    }

    private finish(): void {
        this.pendingRow = NO_PENDING
        this.flushAll()
        this.emitPresentBefore(XLS_MAX_ROWS)
        this.done = true
    }

    private markPresent(row: number): void {
        this.present[row >> 3] |= 1 << (row & 7)
    }

    private checkColumn(row: number, column: number): void {
        if (column >= XLS_MAX_COLUMNS) {
            throw new XlsxReadError('BAD_XLS', `Row ${row + 1} has a cell in column ${column + 1}, past the .xls limit of ${XLS_MAX_COLUMNS} columns.`)
        }
    }

    private blank(data: Buffer, start: number, length: number, streamOffset: number): void {
        if (length < 6) throw shortRecord(REC_BLANK, streamOffset)
        const row = data.readUInt16LE(start)
        this.pendingRow = NO_PENDING
        this.checkColumn(row, data.readUInt16LE(start + 2))
        this.markPresent(row)
    }

    private mulBlank(data: Buffer, start: number, length: number, streamOffset: number): void {
        const count = (length - 6) / 2
        if (length < 8 || !Number.isInteger(count)) throw shortRecord(REC_MULBLANK, streamOffset)
        const row = data.readUInt16LE(start)
        const first = data.readUInt16LE(start + 2)
        if (first + count - 1 !== data.readUInt16LE(start + length - 2)) throw shortRecord(REC_MULBLANK, streamOffset)
        this.pendingRow = NO_PENDING
        this.checkColumn(row, first + count - 1)
        this.markPresent(row)
    }

    private number(data: Buffer, start: number, length: number, streamOffset: number): void {
        if (length < 14) throw shortRecord(REC_NUMBER, streamOffset)
        const row = data.readUInt16LE(start)
        const column = data.readUInt16LE(start + 2)
        this.pendingRow = NO_PENDING
        this.checkColumn(row, column)
        this.put(row, column, this.numberValue(row, column, data.readUInt16LE(start + 4), data.readDoubleLE(start + 6)))
    }

    private rk(data: Buffer, start: number, length: number, streamOffset: number): void {
        if (length < 10) throw shortRecord(REC_RK, streamOffset)
        const row = data.readUInt16LE(start)
        const column = data.readUInt16LE(start + 2)
        this.pendingRow = NO_PENDING
        this.checkColumn(row, column)
        this.put(row, column, this.numberValue(row, column, data.readUInt16LE(start + 4), decodeRk(data.readUInt32LE(start + 6))))
    }

    private mulRk(data: Buffer, start: number, length: number, streamOffset: number): void {
        const count = (length - 6) / 6
        if (length < 12 || !Number.isInteger(count)) throw shortRecord(REC_MULRK, streamOffset)
        const row = data.readUInt16LE(start)
        const first = data.readUInt16LE(start + 2)
        if (first + count - 1 !== data.readUInt16LE(start + length - 2)) throw shortRecord(REC_MULRK, streamOffset)
        this.pendingRow = NO_PENDING
        this.checkColumn(row, first + count - 1)
        for (let index = 0; index < count; index++) {
            const position = start + 4 + index * 6
            this.put(row, first + index, this.numberValue(row, first + index, data.readUInt16LE(position), decodeRk(data.readUInt32LE(position + 2))))
        }
    }

    private labelSst(data: Buffer, start: number, length: number, streamOffset: number): void {
        if (length < 10) throw shortRecord(REC_LABELSST, streamOffset)
        const row = data.readUInt16LE(start)
        const column = data.readUInt16LE(start + 2)
        this.pendingRow = NO_PENDING
        this.checkColumn(row, column)
        const index = data.readUInt32LE(start + 6)
        const value = this.conversion.strings?.get(index)
        if (value === undefined) this.badCell(row, column, `it points to the shared string ${index}, which does not exist`)
        this.put(row, column, value)
    }

    private label(id: number, data: Buffer, start: number, length: number, streamOffset: number): void {
        if (length < 8) throw shortRecord(id, streamOffset)
        const row = data.readUInt16LE(start)
        const column = data.readUInt16LE(start + 2)
        this.pendingRow = NO_PENDING
        this.checkColumn(row, column)
        this.put(row, column, readUnicodeString(data, start + 6, start + length, id, streamOffset))
    }

    private boolErr(data: Buffer, start: number, length: number, streamOffset: number): void {
        if (length < 8) throw shortRecord(REC_BOOLERR, streamOffset)
        const row = data.readUInt16LE(start)
        const column = data.readUInt16LE(start + 2)
        this.pendingRow = NO_PENDING
        this.checkColumn(row, column)
        const code = data[start + 6]
        this.put(row, column, data[start + 7] === 0 ? code !== 0 : errorText(code))
    }

    private formula(data: Buffer, start: number, length: number, streamOffset: number): void {
        if (length < 14) throw shortRecord(REC_FORMULA, streamOffset)
        const row = data.readUInt16LE(start)
        const column = data.readUInt16LE(start + 2)
        this.pendingRow = NO_PENDING
        this.checkColumn(row, column)
        if (data.readUInt16LE(start + 12) !== 0xffff) {
            this.put(row, column, this.numberValue(row, column, data.readUInt16LE(start + 4), data.readDoubleLE(start + 6)))
            return
        }
        const detail = data[start + 8]
        switch (data[start + 6]) {
            case 0:
                this.markPresent(row)
                this.pendingRow = row
                this.pendingColumn = column
                break
            case 1: this.put(row, column, detail !== 0); break
            case 2: this.put(row, column, errorText(detail)); break
            case 3: this.put(row, column, ''); break
            default: this.markPresent(row)
        }
    }

    private stringRecord(data: Buffer, start: number, length: number): void {
        if (this.pendingRow === NO_PENDING) return
        this.stringOpen = true
        this.assembler.begin(data, start, length)
    }

    private formulaText(text: string): void {
        const row = this.pendingRow
        this.pendingRow = NO_PENDING
        if (row !== NO_PENDING) this.put(row, this.pendingColumn, text)
    }

    private numberValue(row: number, column: number, style: number, number: number): CellValue {
        if (!Number.isFinite(number)) this.badCell(row, column, 'the number is not finite')
        const dateStyles = this.conversion.dateStyles
        if (dateStyles !== undefined && dateStyles.isDate(style)) {
            const date = serialToDate(number, this.conversion.date1904, this.conversion.dateTimeZone)
            if (date !== undefined) return date
        }
        return number
    }

    private badCell(row: number, column: number, reason: string): never {
        throw new XlsxReadError('BAD_VALUE', `Cell ${columnName(column)}${row + 1} is not valid: ${reason}`)
    }

    private orderError(row: number): XlsxReadError {
        return new XlsxReadError('UNSUPPORTED',
            `The sheet "${this.sheetName}" has a cell in row ${row + 1} after row ${this.lastEmitted + 1}. The reader sorts ${XLS_MAX_PENDING_ROWS} rows at most. Open the file in Excel and save it again.`)
    }

    private locate(row: number): number {
        const rows = this.windowRows
        let low = this.windowStart
        let high = rows.length - 1
        if (high >= low && rows[high] === row) return high
        while (low <= high) {
            const middle = (low + high) >> 1
            const candidate = rows[middle]
            if (candidate === row) return middle
            if (candidate < row) low = middle + 1
            else high = middle - 1
        }
        return ~low
    }

    private put(row: number, column: number, value: CellValue): void {
        if (typeof value === 'string') {
            const budget = this.conversion.text
            if (budget !== undefined) {
                budget.used += value.length
                if (budget.used > budget.limit) throw textLimitError(budget)
            }
        }
        this.markPresent(row)
        if (row <= this.lastEmitted) throw this.orderError(row)
        let index = this.locate(row)
        if (index < 0) {
            if (this.windowRows.length - this.windowStart >= XLS_MAX_PENDING_ROWS) {
                this.flushLowest()
                if (row <= this.lastEmitted) throw this.orderError(row)
                index = this.locate(row)
            }
            index = ~index
            if (index === this.windowRows.length) {
                this.windowRows.push(row)
                this.windowValues.push([])
                this.windowChars.push(0)
            } else {
                this.windowRows.splice(index, 0, row)
                this.windowValues.splice(index, 0, [])
                this.windowChars.splice(index, 0, 0)
            }
        }
        const values = this.windowValues[index]
        let delta = 0
        if (column < values.length) {
            const old = values[column]
            if (typeof old === 'string') delta -= old.length
        } else {
            while (values.length < column) values.push(null)
            values.push(null)
        }
        values[column] = value
        if (typeof value === 'string') delta += value.length
        if (delta === 0) return
        this.windowChars[index] += delta
        this.windowTotalChars += delta
        while (this.windowTotalChars > MAX_ROW_TEXT_CHARS && this.windowRows.length - this.windowStart > 1) this.flushLowest()
    }

    private flushLowest(): void {
        const first = this.windowStart
        const row = this.windowRows[first]
        const values = this.windowValues[first]
        this.windowTotalChars -= this.windowChars[first]
        this.windowValues[first] = FLUSHED
        this.windowStart = first + 1
        // One shift() for each row can move the whole array each time, so the flushed rows go away together.
        if (this.windowStart === XLS_MAX_PENDING_ROWS) this.dropFlushed()
        this.emitRow(row, values)
    }

    private dropFlushed(): void {
        this.windowRows.splice(0, this.windowStart)
        this.windowValues.splice(0, this.windowStart)
        this.windowChars.splice(0, this.windowStart)
        this.windowStart = 0
    }

    private flushAll(): void {
        const count = this.windowRows.length
        for (let index = this.windowStart; index < count; index++) this.emitRow(this.windowRows[index], this.windowValues[index])
        this.windowRows.length = 0
        this.windowValues.length = 0
        this.windowChars.length = 0
        this.windowStart = 0
        this.windowTotalChars = 0
    }

    private emitRow(row: number, values: CellValue[]): void {
        this.emitPresentBefore(row)
        let length = values.length
        while (length > 0 && values[length - 1] === null) length--
        values.length = length
        this.queue(row, values)
    }

    private emitPresentBefore(limit: number): void {
        const present = this.present
        for (let row = this.lastEmitted + 1; row < limit; row++) {
            if ((present[row >> 3] & (1 << (row & 7))) !== 0) this.queue(row, [])
        }
    }

    private queue(row: number, values: CellValue[]): void {
        const number = row + 1
        this.queueNumbers.push(number)
        this.queueValues.push(values)
        this.queueGaps.push(this.conversion.blankRows ? number - this.lastQueued - 1 : 0)
        this.lastQueued = number
        this.lastEmitted = row
    }
}
