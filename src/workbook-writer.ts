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
    value: string | number | null
    style?: CellStyle
}

export interface WorkbookWriterOptions {
    sheetName?: string
    widthSampleRows?: number
    maxRows?: number
}

export class SheetRowLimitError extends Error {
    constructor(readonly limit: number, readonly attemptedRows: number) {
        super(`A sheet holds ${limit} rows at most. The export has ${attemptedRows} rows or more.`)
        this.name = 'SheetRowLimitError'
    }
}

const xmlDeclaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const spreadsheetNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const relationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const packageRelationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships'

function staticParts(sheetName: string): [string, string][] {
    return [
        ['[Content_Types].xml', xmlDeclaration
            + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            + '<Default Extension="xml" ContentType="application/xml"/>'
            + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            + '</Types>'],
        ['_rels/.rels', xmlDeclaration
            + `<Relationships xmlns="${packageRelationshipNamespace}">`
            + `<Relationship Id="rId1" Type="${relationshipNamespace}/officeDocument" Target="xl/workbook.xml"/>`
            + '</Relationships>'],
        ['xl/workbook.xml', xmlDeclaration
            + `<workbook xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}">`
            + `<sheets><sheet name="${escapeXml(sheetName)}" sheetId="1" r:id="rId1"/></sheets>`
            + '</workbook>'],
        ['xl/_rels/workbook.xml.rels', xmlDeclaration
            + `<Relationships xmlns="${packageRelationshipNamespace}">`
            + `<Relationship Id="rId1" Type="${relationshipNamespace}/worksheet" Target="worksheets/sheet1.xml"/>`
            + `<Relationship Id="rId2" Type="${relationshipNamespace}/styles" Target="styles.xml"/>`
            + '</Relationships>']
    ]
}

function displayLength(value: GridCell['value']): number {
    return value === null || value === '' ? 0 : String(value).length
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

export function rowHeight(cells: GridCell[]): number {
    let height = MIN_ROW_HEIGHT
    for (const cell of cells) {
        const length = displayLength(cell.value)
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
            longest[columnIndex] = Math.max(longest[columnIndex] ?? 0, displayLength(row[columnIndex].value))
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
    private readonly sheet: ZipDeflate
    private readonly styles = new StyleRegistry()
    private readonly merges: string[] = []
    private readonly widthSampleRows: number
    private readonly maxRows: number
    private sampleRows: GridCell[][] | undefined = []
    private pending = ''
    private writtenRows = 0
    private zipFailure: Error | undefined
    private state: 'open' | 'finished' | 'aborted' = 'open'

    constructor(private readonly sink: ByteSink, options: WorkbookWriterOptions = {}) {
        this.widthSampleRows = Math.max(1, options.widthSampleRows ?? DEFAULT_WIDTH_SAMPLE_ROWS)
        this.maxRows = options.maxRows ?? EXCEL_MAX_ROWS

        this.zip = new Zip((error, chunk) => {
            if (error) {
                this.zipFailure = error
                return
            }
            sink.write(chunk)
        })

        for (const [path, content] of staticParts(options.sheetName ?? 'Sheet1')) {
            const entry = new ZipDeflate(path, { level: 6 })
            this.zip.add(entry)
            entry.push(strToU8(content), true)
        }

        this.sheet = new ZipDeflate('xl/worksheets/sheet1.xml', { level: 6 })
        this.zip.add(this.sheet)
        this.append(xmlDeclaration + `<worksheet xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}">`)
    }

    get rowCount(): number {
        return this.writtenRows
    }

    get styleCount(): number {
        return this.styles.size
    }

    assertCanWrite(additionalRows: number): void {
        if (this.writtenRows + additionalRows > this.maxRows) {
            throw new SheetRowLimitError(this.maxRows, this.writtenRows + additionalRows)
        }
    }

    writeRow(cells: GridCell[]): void {
        this.assertOpen()
        this.assertCanWrite(1)
        this.writtenRows++

        if (this.sampleRows) {
            this.sampleRows.push(cells)
            if (this.sampleRows.length >= this.widthSampleRows) this.startSheetData()
            return
        }
        this.appendRow(cells, this.writtenRows - 1)
    }

    addMerge(firstRow: number, firstColumn: number, lastRow: number, lastColumn: number): void {
        this.assertOpen()
        this.merges.push(`${cellReference(firstRow, firstColumn)}:${cellReference(lastRow, lastColumn)}`)
    }

    flushed(): Promise<void> {
        return this.sink.flushed()
    }

    async finish(): Promise<{ rows: number }> {
        this.assertOpen()
        if (this.sampleRows) this.startSheetData()

        this.append('</sheetData>')
        if (this.merges.length > 0) {
            this.append(`<mergeCells count="${this.merges.length}">`)
            for (const merge of this.merges) this.append(`<mergeCell ref="${merge}"/>`)
            this.append('</mergeCells>')
        }
        this.append('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>')
        this.flushPending(true)

        const stylesEntry = new ZipDeflate('xl/styles.xml', { level: 6 })
        this.zip.add(stylesEntry)
        stylesEntry.push(strToU8(this.styles.toXml()), true)
        this.zip.end()
        this.throwZipFailure()

        this.state = 'finished'
        try {
            await this.sink.close()
        } catch (error) {
            await this.sink.abort().catch(() => {})
            throw error
        }
        return { rows: this.writtenRows }
    }

    async abort(): Promise<void> {
        if (this.state !== 'open') return
        this.state = 'aborted'
        this.sampleRows = undefined
        this.pending = ''
        this.zip.terminate()
        await this.sink.abort()
    }

    private startSheetData(): void {
        const rows = this.sampleRows ?? []
        this.sampleRows = undefined

        const widths = columnWidths(rows)
        if (widths.length > 0) {
            this.append('<cols>')
            widths.forEach((width, index) => {
                this.append(`<col min="${index + 1}" max="${index + 1}" width="${width}" customWidth="1"/>`)
            })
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
            } else {
                xml += `<c r="${reference}" s="${styleIndex}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(cellText(value))}</t></is></c>`
            }
        }
        this.append(xml + '</row>')
    }

    private append(xml: string): void {
        this.pending += xml
        if (this.pending.length >= PENDING_FLUSH_LENGTH) this.flushPending(false)
    }

    private flushPending(final: boolean): void {
        this.sheet.push(strToU8(this.pending), final)
        this.pending = ''
        this.throwZipFailure()
    }

    private throwZipFailure(): void {
        if (this.zipFailure) throw this.zipFailure
    }

    private assertOpen(): void {
        if (this.state !== 'open') throw new Error(`The writer is ${this.state}`)
    }
}
