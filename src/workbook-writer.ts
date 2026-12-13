import { Zip, ZipDeflate, strToU8 } from 'fflate'
import { ByteSink } from './byte-sink'
import { CellStyle, DEFAULT_FONT_SIZE, StyleRegistry } from './style-registry'
import { cellReference, escapeXml } from './xml'

export const EXCEL_MAX_ROWS = 1048576
export const DEFAULT_WIDTH_SAMPLE_ROWS = 1000

const PENDING_FLUSH_LENGTH = 64 * 1024
const MIN_ROW_HEIGHT = 15
const MAX_ROW_HEIGHT = 409.5
export const MAX_CELL_TEXT_LENGTH = 32767
const CHARACTERS_PER_LINE = 30
const LINE_HEIGHT_FACTOR = 1.2
const MIN_COLUMN_CHARACTERS = 10
const MAX_COLUMN_CHARACTERS = 50
const MAX_DIGIT_WIDTH = 6

export interface GridCell {
    value: string | number | boolean | null
    style?: CellStyle
}

export interface WorkbookWriterOptions {
    sheetName?: string
    columnWidths?: readonly number[]
    widthSampleRows?: number
    maxRows?: number
}

export interface SheetOptions {
    position?: number
    columnWidths?: readonly number[]
}

export const MAX_COLUMN_WIDTH = 255

export function assertColumnWidths(widths: readonly number[] | undefined): void {
    if (widths === undefined) return
    for (let index = 0; index < widths.length; index++) {
        const width = widths[index]
        if (typeof width !== 'number' || !Number.isFinite(width) || width <= 0 || width > MAX_COLUMN_WIDTH) {
            throw new Error(`Column width ${index + 1} must be a number more than 0 and not more than ${MAX_COLUMN_WIDTH}`)
        }
    }
}

export interface SheetSummary {
    name: string
    rows: number
}

export interface WorkbookResult {
    rows: number
    sheets: SheetSummary[]
}

export class SheetRowLimitError extends Error {
    constructor(readonly limit: number, readonly attemptedRows: number) {
        super(`A sheet holds ${limit} rows at most. The export has ${attemptedRows} rows or more.`)
        this.name = 'SheetRowLimitError'
    }
}

interface SheetRecord {
    name: string
    sheetId: number
    rows: number
}

interface OpenSheet {
    record: SheetRecord
    entry: ZipDeflate
    merges: string[]
    sampleRows: GridCell[][] | undefined
    pending: string
}

const xmlDeclaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const spreadsheetNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const relationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const packageRelationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships'
const worksheetContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'

function sheetTarget(sheetId: number): string {
    return `worksheets/sheet${sheetId}.xml`
}

function workbookParts(tabs: SheetRecord[]): [string, string][] {
    let sheetOverrides = ''
    let sheetElements = ''
    let sheetRelationships = ''
    for (const tab of tabs) {
        sheetOverrides += `<Override PartName="/xl/${sheetTarget(tab.sheetId)}" ContentType="${worksheetContentType}"/>`
        sheetElements += `<sheet name="${escapeXml(tab.name)}" sheetId="${tab.sheetId}" r:id="rId${tab.sheetId}"/>`
        sheetRelationships += `<Relationship Id="rId${tab.sheetId}" Type="${relationshipNamespace}/worksheet" Target="${sheetTarget(tab.sheetId)}"/>`
    }
    return [
        ['xl/workbook.xml', xmlDeclaration
            + `<workbook xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}">`
            + `<sheets>${sheetElements}</sheets>`
            + '</workbook>'],
        ['xl/_rels/workbook.xml.rels', xmlDeclaration
            + `<Relationships xmlns="${packageRelationshipNamespace}">`
            + sheetRelationships
            + `<Relationship Id="rIdStyles" Type="${relationshipNamespace}/styles" Target="styles.xml"/>`
            + '</Relationships>'],
        ['_rels/.rels', xmlDeclaration
            + `<Relationships xmlns="${packageRelationshipNamespace}">`
            + `<Relationship Id="rId1" Type="${relationshipNamespace}/officeDocument" Target="xl/workbook.xml"/>`
            + '</Relationships>'],
        ['[Content_Types].xml', xmlDeclaration
            + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            + '<Default Extension="xml" ContentType="application/xml"/>'
            + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            + sheetOverrides
            + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            + '</Types>']
    ]
}

function displayLength(cell: GridCell): number {
    const value = cell.value
    if (value === null || value === '') return 0
    const length = String(value).length
    const numberFormat = cell.style?.numberFormat
    if (typeof value === 'number' && numberFormat) return Math.max(length, numberFormat.length)
    return length
}

function cellText(value: string | number): string {
    const text = String(value)
    return text.length > MAX_CELL_TEXT_LENGTH ? text.slice(0, MAX_CELL_TEXT_LENGTH) : text
}

const INVALID_SHEET_NAME_CHARACTERS = /[[\]:*?/\\]/

export function assertSheetName(name: string): void {
    const invalid = name.length === 0
        || name.length > 31
        || INVALID_SHEET_NAME_CHARACTERS.test(name)
        || name.startsWith("'")
        || name.endsWith("'")
        || name.toLowerCase() === 'history'
    if (invalid) {
        throw new Error(`Sheet name "${name}" is not valid. Use 1 to 31 characters, without [ ] : * ? / \\, without ' at the start or the end, and not "History".`)
    }
}

function assertSheetPosition(position: number): void {
    if (!Number.isInteger(position) || position < 0) {
        throw new Error(`The sheet position must be a whole number of 0 or more. The position is ${position}.`)
    }
}

export function rowHeight(cells: GridCell[]): number {
    let height = MIN_ROW_HEIGHT
    for (const cell of cells) {
        const length = displayLength(cell)
        if (length === 0) continue
        const lineHeight = (cell.style?.fontSize ?? DEFAULT_FONT_SIZE) * LINE_HEIGHT_FACTOR
        height = Math.max(height, lineHeight, Math.ceil(length / CHARACTERS_PER_LINE) * lineHeight)
    }
    return Math.min(height, MAX_ROW_HEIGHT)
}

export function columnWidths(rows: GridCell[][]): number[] {
    const longest: number[] = []
    for (const row of rows) {
        for (let columnIndex = 0; columnIndex < row.length; columnIndex++) {
            longest[columnIndex] = Math.max(longest[columnIndex] ?? 0, displayLength(row[columnIndex]))
        }
    }
    const widths: number[] = new Array(longest.length)
    for (let columnIndex = 0; columnIndex < longest.length; columnIndex++) {
        const characters = Math.min(Math.max((longest[columnIndex] ?? 0) + 2, MIN_COLUMN_CHARACTERS), MAX_COLUMN_CHARACTERS)
        widths[columnIndex] = Math.floor((characters * MAX_DIGIT_WIDTH + 5) / MAX_DIGIT_WIDTH * 256) / 256
    }
    return widths
}

export class WorkbookStreamWriter {
    private readonly zip: Zip
    private readonly styles = new StyleRegistry()
    private readonly tabs: SheetRecord[] = []
    private readonly defaultSheetName: string
    private readonly defaultColumnWidths: readonly number[] | undefined
    private readonly widthSampleRows: number
    private readonly maxRows: number
    private sheet: OpenSheet | undefined
    private createdSheets = 0
    private totalRows = 0
    private zipFailure: Error | undefined
    private state: 'open' | 'finished' | 'aborted' = 'open'

    constructor(private readonly sink: ByteSink, options: WorkbookWriterOptions = {}) {
        this.defaultSheetName = options.sheetName ?? 'Sheet1'
        assertColumnWidths(options.columnWidths)
        this.defaultColumnWidths = options.columnWidths
        this.widthSampleRows = Math.max(1, options.widthSampleRows ?? DEFAULT_WIDTH_SAMPLE_ROWS)
        this.maxRows = options.maxRows ?? EXCEL_MAX_ROWS

        this.zip = new Zip((error, chunk) => {
            if (error) {
                this.zipFailure = error
                return
            }
            sink.write(chunk)
        })
    }

    /** The number of rows in the open sheet. */
    get rowCount(): number {
        return this.sheet?.record.rows ?? 0
    }

    get totalRowCount(): number {
        return this.totalRows
    }

    get remainingRows(): number {
        return this.maxRows - this.rowCount
    }

    get sheetCount(): number {
        return this.tabs.length
    }

    get styleCount(): number {
        return this.styles.size
    }

    startSheet(name: string, options: SheetOptions = {}): void {
        this.assertOpen()
        assertSheetName(name)
        const lowerCaseName = name.toLowerCase()
        for (const tab of this.tabs) {
            if (tab.name.toLowerCase() === lowerCaseName) throw new Error(`A sheet with the name "${tab.name}" already exists`)
        }
        const position = options.position ?? this.tabs.length
        assertSheetPosition(position)
        assertColumnWidths(options.columnWidths)

        this.closeSheet()
        this.createdSheets++
        const record: SheetRecord = { name, sheetId: this.createdSheets, rows: 0 }
        this.tabs.splice(Math.min(position, this.tabs.length), 0, record)
        const entry = new ZipDeflate(`xl/${sheetTarget(record.sheetId)}`, { level: 6 })
        this.zip.add(entry)
        const sheet: OpenSheet = { record, entry, merges: [], sampleRows: [], pending: '' }
        this.sheet = sheet
        this.append(xmlDeclaration + `<worksheet xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}">`)
        if (options.columnWidths) this.startSheetData(sheet, options.columnWidths)
    }

    assertCanWrite(additionalRows: number): void {
        const rows = this.rowCount + additionalRows
        if (rows > this.maxRows) throw new SheetRowLimitError(this.maxRows, rows)
    }

    writeRow(cells: GridCell[]): void {
        const sheet = this.openSheet()
        this.assertCanWrite(1)
        sheet.record.rows++
        this.totalRows++

        if (sheet.sampleRows) {
            sheet.sampleRows.push(cells)
            if (sheet.sampleRows.length >= this.widthSampleRows) this.startSheetData(sheet)
            return
        }
        this.appendRow(cells, sheet.record.rows - 1)
    }

    addMerge(firstRow: number, firstColumn: number, lastRow: number, lastColumn: number): void {
        this.openSheet().merges.push(`${cellReference(firstRow, firstColumn)}:${cellReference(lastRow, lastColumn)}`)
    }

    flushed(): Promise<void> {
        return this.sink.flushed()
    }

    async finish(): Promise<WorkbookResult> {
        this.openSheet()
        this.closeSheet()

        this.addPart('xl/styles.xml', this.styles.toXml())
        for (const [path, content] of workbookParts(this.tabs)) this.addPart(path, content)
        this.zip.end()
        this.throwZipFailure()

        this.state = 'finished'
        try {
            await this.sink.close()
        } catch (error) {
            await this.sink.abort(error as Error).catch(() => {})
            throw error
        }
        const sheets: SheetSummary[] = []
        for (const tab of this.tabs) sheets.push({ name: tab.name, rows: tab.rows })
        return { rows: this.totalRows, sheets }
    }

    async abort(error?: Error): Promise<void> {
        if (this.state !== 'open') return
        this.state = 'aborted'
        this.sheet = undefined
        this.zip.terminate()
        await this.sink.abort(error)
    }

    private openSheet(): OpenSheet {
        this.assertOpen()
        if (!this.sheet) this.startSheet(this.defaultSheetName, { columnWidths: this.defaultColumnWidths })
        return this.currentSheet()
    }

    private currentSheet(): OpenSheet {
        if (!this.sheet) throw new Error('The writer has no open sheet')
        return this.sheet
    }

    private addPart(path: string, content: string): void {
        const entry = new ZipDeflate(path, { level: 6 })
        this.zip.add(entry)
        entry.push(strToU8(content), true)
    }

    private closeSheet(): void {
        const sheet = this.sheet
        if (!sheet) return
        if (sheet.sampleRows) this.startSheetData(sheet)

        this.append('</sheetData>')
        if (sheet.merges.length > 0) {
            this.append(`<mergeCells count="${sheet.merges.length}">`)
            for (const merge of sheet.merges) this.append(`<mergeCell ref="${merge}"/>`)
            this.append('</mergeCells>')
        }
        this.append('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>')
        this.flushPending(true)
        this.sheet = undefined
    }

    private startSheetData(sheet: OpenSheet, fixedWidths?: readonly number[]): void {
        const rows = sheet.sampleRows ?? []
        sheet.sampleRows = undefined

        const widths = fixedWidths ?? columnWidths(rows)
        if (widths.length > 0) {
            this.append('<cols>')
            for (let index = 0; index < widths.length; index++) {
                this.append(`<col min="${index + 1}" max="${index + 1}" width="${widths[index]}" customWidth="1"/>`)
            }
            this.append('</cols>')
        }
        this.append('<sheetData>')
        for (let index = 0; index < rows.length; index++) this.appendRow(rows[index], index)
    }

    private appendRow(cells: GridCell[], rowIndex: number): void {
        let xml = `<row r="${rowIndex + 1}" ht="${rowHeight(cells)}" customHeight="1">`
        for (let columnIndex = 0; columnIndex < cells.length; columnIndex++) {
            const cell = cells[columnIndex]
            const reference = cellReference(rowIndex, columnIndex)
            const styleIndex = this.styles.indexOf(cell.style)
            const value = cell.value
            if (value === null || value === '') {
                xml += `<c r="${reference}" s="${styleIndex}"/>`
            } else if (typeof value === 'number' && Number.isFinite(value)) {
                xml += `<c r="${reference}" s="${styleIndex}"><v>${value}</v></c>`
            } else if (typeof value === 'boolean') {
                xml += `<c r="${reference}" s="${styleIndex}" t="b"><v>${value ? 1 : 0}</v></c>`
            } else {
                xml += `<c r="${reference}" s="${styleIndex}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(cellText(value))}</t></is></c>`
            }
        }
        this.append(xml + '</row>')
    }

    private append(xml: string): void {
        const sheet = this.currentSheet()
        sheet.pending += xml
        if (sheet.pending.length >= PENDING_FLUSH_LENGTH) this.flushPending(false)
    }

    private flushPending(final: boolean): void {
        const sheet = this.currentSheet()
        sheet.entry.push(strToU8(sheet.pending), final)
        sheet.pending = ''
        this.throwZipFailure()
    }

    private throwZipFailure(): void {
        if (this.zipFailure) throw this.zipFailure
    }

    private assertOpen(): void {
        if (this.state !== 'open') throw new Error(`The writer is ${this.state}`)
    }
}
