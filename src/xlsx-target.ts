import { Writable } from 'stream'
import { absolutePath } from './absolute-path'
import { conditionalFormatPlan } from './conditional-formats'
import { ConvertError } from './convert-error'
import { checkOutputPassword } from './password-rules'
import { protectionPlan } from './sheet-protection'
import { RowInput } from './table-layout'
import type { SheetLayoutOptions } from './workbook-writer'
import { XlsxWriteResult, XlsxWriter, XlsxWriterOptions, createXlsxWriter } from './xlsx-writer'

export type SheetOverflow = 'error' | 'newSheet'

export const BOLD_HEADER = { fontWeight: 'bold' } as const

const MAX_SHEET_NAME_CHARS = 31
const LAYOUT_KEYS = ['columnWidths', 'columns', 'freezeRows', 'autoFilter', 'maxRowHeight', 'autoWidth', 'maxColumnWidth', 'protection', 'conditionalFormats'] as const

export function assertSheetOverflow(value: unknown): SheetOverflow {
    if (value === undefined) return 'error'
    if (value !== 'error' && value !== 'newSheet') throw new ConvertError('BAD_OPTION', 'The sheetOverflow option must be "error" or "newSheet"')
    return value
}

/**
 * The xlsx side of a conversion. It makes the writer at the first row, so a failed input does not replace an existing output file.
 * With `sheetOverflow: 'newSheet'` it moves to a sheet named `Sheet1 (2)`, `Sheet1 (3)` and so on when a sheet is full, and it writes the header again.
 */
export class XlsxTarget {
    private writer: XlsxWriter | undefined
    private sheetNumber = 1
    private readonly destination: string | Writable

    constructor(
        destination: string | Writable,
        private readonly options: XlsxWriterOptions,
        private readonly overflow: SheetOverflow
    ) {
        if ((options as { sheetState?: unknown }).sheetState !== undefined) {
            throw new ConvertError('BAD_OPTION', 'A conversion writes one visible sheet. Remove the sheetState option.')
        }
        checkOutputPassword(options.password)
        protectionPlan(options.protection)
        const sheet = options.sheetName === undefined ? 'the first sheet' : `the sheet "${options.sheetName}"`
        const layout = options as SheetLayoutOptions
        layout.conditionalFormats = conditionalFormatPlan(layout.conditionalFormats, options.dateTimeZone, sheet)
        this.destination = typeof destination === 'string' ? absolutePath(destination) : destination
    }

    get started(): boolean {
        return this.writer !== undefined
    }

    get current(): XlsxWriter {
        if (this.writer === undefined) this.writer = createXlsxWriter(this.destination, this.options)
        return this.writer
    }

    /** True when a sheet cannot take `pending` more rows and the next sheet must start. With `sheetOverflow: 'error'` this is always false: the writer throws `SheetRowLimitError`. */
    needsNextSheet(pending: number): boolean {
        return this.overflow === 'newSheet' && this.current.remainingRows - pending <= 0
    }

    async nextSheet(header: RowInput | undefined): Promise<void> {
        const writer = this.current
        this.sheetNumber++
        const suffix = ` (${this.sheetNumber})`
        const base = this.options.sheetName ?? 'Sheet1'
        const layout: Record<string, unknown> = {}
        for (const key of LAYOUT_KEYS) {
            if (this.options[key] !== undefined) layout[key] = this.options[key]
        }
        await writer.addSheet(base.substring(0, MAX_SHEET_NAME_CHARS - suffix.length) + suffix, layout)
        if (header !== undefined) await writer.writeHeader([header])
        if (writer.remainingRows <= 0) {
            throw new ConvertError('BAD_OPTION', 'The maxRows option is too small: the header row fills a whole sheet')
        }
    }

    end(): Promise<XlsxWriteResult> {
        return this.current.end()
    }

    async abort(error: Error): Promise<void> {
        if (this.writer !== undefined) await this.writer.abort(error)
        else if (typeof this.destination !== 'string') {
            this.destination.once('error', () => {})
            this.destination.destroy(error)
        }
    }
}
