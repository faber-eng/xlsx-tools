import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { mentionLeftover, removeFolder } from './file-output'
import { utf8Bytes, ZipWriter } from './zip-writer'
import { ByteSink } from './byte-sink'
import type { SpoolCipher } from './spool-cipher'
import { ChartDataSheet, chartPartXml } from './chart-part'
import { ChartError, MAX_CHARTS, MAX_CHARTS_PER_SHEET, ResolvedChart } from './chart-types'
import { CommentSheet, FIRST_TAIL_ROW, MAX_COMMENTS, MAX_COMMENT_UNITS, ResolvedNote } from './comments'
import { ConditionalFormat, ConditionalFormatPlan, MAX_FORMATS_PER_WORKBOOK, conditionalFormatPlan, conditionalFormatXml } from './conditional-formats'
import {
    DrawingSheet, IMAGE_PADDING, POINTS_PER_PIXEL, PixelSize, alignedOffset, cellAnchorXml, chartAnchorXml, drawingRelationshipsXml, fitBox, fitWidth, fixedAnchorXml,
    columnPixels, rowPixels, sheetRelationshipsXml, spanPixels
} from './drawing-part'
import { ImageType } from './image-header'
import { ImageStore } from './image-store'
import { ImageError, ImageOptions, PlacedImage, ResolvedImageOptions, resolveImageOptions } from './image-types'
import { ProtectionHashes, SheetProtection, SheetProtectionPlan, protectionPlan } from './sheet-protection'
import type { SheetState } from './xlsx-reader'
import { EXCEL_MAX_COLUMNS, MAX_SHEETS, MAX_ZIP32_BYTES, MAX_ZIP_ENTRIES, WorkbookLimitError, ZIP_DIRECTORY_ENTRY_BYTES, ZIP_END_RECORD_BYTES } from './workbook-limits'
import { MergeList } from './merge-list'
import { BackgroundZipDeflate, NativeZipDeflate } from './native-deflate'
import { RUN_FIELDS, cellRunFont, largestRunSize, richCellXml, runSizes } from './rich-text'
import type { PackedColumns } from './table-layout'
import { CellStyle, DEFAULT_FONT_SIZE, StyleRegistry, VERTICAL_ALIGNS, VerticalAlign } from './style-registry'
import { cellValueWidth } from './column-width'
import { cellReference, columnName, escapeExcelText, hasInvalidXmlCharacter, needsSpaceAttribute } from './xml'

export const EXCEL_MAX_ROWS = 1048576
export const DEFAULT_WIDTH_SAMPLE_ROWS = 1000
export const WIDTH_SAMPLE_CELLS = 131072
export const WIDTH_SAMPLE_CHARS = 1048576
export const BATCH_CELLS = 65536
export const BATCH_CHARS = 1048576
export const BATCH_VALUES = 262144

const PENDING_FLUSH_LENGTH = 64 * 1024
const MAX_QUEUED_BYTES = 128 * 1024
const MERGES_BETWEEN_CHECKS = 1024
const LARGE_PART_BYTES = 256 * 1024
const ROW_PIECE_LENGTH = 256 * 1024
const SAMPLE_CHARS_PER_RUN = 16
const MIN_ROW_HEIGHT = 15
export const MAX_ROW_HEIGHT = 409.5
const DEFAULT_COLUMN_WIDTH = 8.43
export const MAX_CELL_TEXT_LENGTH = 32767
const CHARACTERS_PER_LINE = 30
const LINE_HEIGHT_FACTOR = 1.2
/** Excel needs 15 points for a line of 11 points. The number of lines is exact here, so a smaller factor hides the last line. */
const LINE_FEED_HEIGHT_FACTOR = 1.375
const MIN_COLUMN_CHARACTERS = 10
const MAX_COLUMN_CHARACTERS = 50
const MAX_DIGIT_WIDTH = 6

/** What only a few cells have. The row loop looks at it one time for each cell, so a new field here costs nothing for a normal cell. */
export interface CellExtra {
    /** The writer writes no `<c>` element for this cell. */
    omitted?: boolean
    /** The runs of a text cell, as `RunList` gives them. */
    runs?: Uint32Array
    comment?: ResolvedNote
}

export interface GridCell {
    value: string | number | boolean | null
    style?: CellStyle
    formula?: string
    arrayRange?: string
    errorResult?: boolean
    listFormula?: string
    listLastRow?: number
    extra?: CellExtra
    image?: PlacedImage
    imageColumns?: number
    spanColumns?: number
}

function sampleCharacters(cells: GridCell[]): number {
    let characters = 0
    for (let index = 0; index < cells.length; index++) {
        const cell = cells[index]
        if (typeof cell.value === 'string') characters += cell.value.length
        if (cell.formula !== undefined) characters += cell.formula.length
        const runs = cell.extra?.runs
        if (runs !== undefined) characters += runs.length / RUN_FIELDS * SAMPLE_CHARS_PER_RUN
        characters += cell.extra?.comment?.text.length ?? 0
    }
    return characters
}

export interface ColumnOptions {
    /** The width of the column, in characters. */
    width?: number
    /** `false` keeps the text of the column on one line, and the text does not make the row higher. */
    wrap?: boolean
    /** The vertical position of the text. The default is `center`. */
    verticalAlign?: VerticalAlign
    /** `false` unlocks the cells that the writer makes in this column, on a sheet with `protection`. The default is `true`. */
    locked?: boolean
}

export interface SheetLayoutOptions {
    columnWidths?: readonly number[]
    columns?: readonly (ColumnOptions | undefined)[]
    freezeRows?: number
    autoFilter?: boolean
    maxRowHeight?: number
    autoWidth?: boolean
    maxColumnWidth?: number
    protection?: boolean | SheetProtection | SheetProtectionPlan
    conditionalFormats?: readonly ConditionalFormat[] | ConditionalFormatPlan
}

export interface WorkbookWriterOptions extends SheetLayoutOptions, ImageOptions {
    sheetName?: string
    sheetState?: SheetState
    widthSampleRows?: number
    maxRows?: number
    /** @internal The test cap of the output size. The default is 4 GiB minus 1. */
    maxZipBytes?: number
    /** @internal The test cap of one uncompressed zip entry. The default is 4 GiB minus 1. */
    maxEntryBytes?: number
    /** @internal Compress the sheets, drawings and media in a zlib stream, off the main thread. After each row, the caller must `await flushed()` when `queueFull` is true. The default is the sync compression. */
    backgroundDeflate?: boolean
}

type DeflateEntry = NativeZipDeflate | BackgroundZipDeflate

export interface SheetOptions extends SheetLayoutOptions {
    position?: number
    state?: SheetState
}

const SHEET_STATES: readonly string[] = ['visible', 'hidden', 'veryHidden']

export function assertSheetState(state: unknown): void {
    if (state !== undefined && (typeof state !== 'string' || !SHEET_STATES.includes(state))) {
        throw new Error(`The sheet state must be "visible", "hidden" or "veryHidden". The state is ${typeof state === 'string' ? `"${state}"` : String(state)}.`)
    }
}

function assertColumns(columns: readonly (ColumnOptions | undefined)[] | undefined): void {
    if (columns === undefined) return
    if (!Array.isArray(columns)) throw new Error('columns must be an array')
    for (let index = 0; index < columns.length; index++) {
        const column = columns[index]
        if (column === undefined || column === null) continue
        if (column.width !== undefined) assertColumnWidths([column.width], index)
        if (column.wrap !== undefined && typeof column.wrap !== 'boolean') throw new Error(`Column ${index + 1}: wrap must be true or false`)
        if (column.verticalAlign !== undefined && !VERTICAL_ALIGNS.includes(column.verticalAlign)) {
            throw new Error(`Column ${index + 1}: verticalAlign must be "top", "center" or "bottom"`)
        }
        if (column.locked !== undefined && typeof column.locked !== 'boolean') throw new Error(`Column ${index + 1}: locked must be true or false`)
    }
}

export function assertSheetLayout(options: SheetLayoutOptions): void {
    assertColumnWidths(options.columnWidths)
    assertColumns(options.columns)
    const freezeRows = options.freezeRows
    if (freezeRows !== undefined && (!Number.isInteger(freezeRows) || freezeRows < 0 || freezeRows >= EXCEL_MAX_ROWS)) {
        throw new Error(`freezeRows must be a whole number from 0 to ${EXCEL_MAX_ROWS - 1}`)
    }
    const autoWidth = options.autoWidth
    if (autoWidth !== undefined && typeof autoWidth !== 'boolean') throw new Error('autoWidth must be true or false')
    const maxColumnWidth = options.maxColumnWidth
    if (maxColumnWidth !== undefined && (typeof maxColumnWidth !== 'number' || !(maxColumnWidth >= 1 && maxColumnWidth <= MAX_COLUMN_WIDTH))) {
        throw new Error(`maxColumnWidth must be a number from 1 to ${MAX_COLUMN_WIDTH}`)
    }
    const maxRowHeight = options.maxRowHeight
    if (maxRowHeight !== undefined && (typeof maxRowHeight !== 'number' || !(maxRowHeight >= MIN_ROW_HEIGHT && maxRowHeight <= MAX_ROW_HEIGHT))) {
        throw new Error(`maxRowHeight must be a number from ${MIN_ROW_HEIGHT} to ${MAX_ROW_HEIGHT}`)
    }
    protectionPlan(options.protection)
}

function fixedColumnWidths(options: SheetLayoutOptions): (number | undefined)[] | undefined {
    const columns = options.columns
    let hasColumnWidth = false
    if (columns) {
        for (const column of columns) {
            if (column?.width !== undefined) hasColumnWidth = true
        }
    }
    if (!options.columnWidths && !hasColumnWidth) return undefined
    const widths: (number | undefined)[] = options.columnWidths ? [...options.columnWidths] : []
    if (columns) {
        for (let index = 0; index < columns.length; index++) {
            const width = columns[index]?.width
            if (width !== undefined) widths[index] = width
        }
    }
    return widths
}

function columnStyleOverrides(columns: readonly (ColumnOptions | undefined)[] | undefined): (ColumnOptions | undefined)[] {
    const overrides: (ColumnOptions | undefined)[] = []
    if (!columns) return overrides
    for (let index = 0; index < columns.length; index++) {
        const column = columns[index]
        if (column && (column.wrap !== undefined || column.verticalAlign !== undefined)) overrides[index] = column
    }
    return overrides
}

type ColumnStyler = (styles: StyleRegistry, indexes: Map<number, number>[], columnIndex: number, column: ColumnOptions, baseIndex: number, style: CellStyle | undefined) => number

const columnStyle: ColumnStyler = (styles, columnStyleIndexes, columnIndex, column, baseIndex, style) => {
    let indexes = columnStyleIndexes[columnIndex]
    if (!indexes) {
        indexes = new Map()
        columnStyleIndexes[columnIndex] = indexes
    }
    const key = baseIndex * 12 + wrapCode(style?.wrapText) * 4 + verticalAlignCode(style?.verticalAlign)
    const cached = indexes.get(key)
    if (cached !== undefined) return cached
    const index = styles.indexOf({
        ...style,
        wrapText: style?.wrapText ?? column.wrap,
        verticalAlign: style?.verticalAlign ?? column.verticalAlign
    })
    indexes.set(key, index)
    return index
}

const protectedColumnStyle: ColumnStyler = (styles, columnStyleIndexes, columnIndex, column, baseIndex, style) => {
    const index = column.wrap === undefined && column.verticalAlign === undefined
        ? baseIndex
        : columnStyle(styles, columnStyleIndexes, columnIndex, column, baseIndex, style)
    return (style?.locked ?? column.locked) === false ? styles.unlockedIndexOf(index) : index
}

let everyColumn: ColumnOptions[] | undefined

/** A protected sheet has an entry for each column, so that all its cells reach `protectedColumnStyle` and no other sheet needs a check. */
function protectedColumnOverrides(columns: readonly (ColumnOptions | undefined)[] | undefined): ColumnOptions[] {
    everyColumn ??= new Array<ColumnOptions>(EXCEL_MAX_COLUMNS).fill({})
    if (columns === undefined) return everyColumn
    const overrides = everyColumn.slice()
    for (let index = 0; index < columns.length; index++) {
        const column = columns[index]
        if (column) overrides[index] = column
    }
    return overrides
}

export const MAX_COLUMN_WIDTH = 255

function mergedWidths(calculated: (number | undefined)[], fixed: readonly (number | undefined)[] | undefined): (number | undefined)[] {
    if (fixed === undefined) return calculated
    const length = Math.max(calculated.length, fixed.length)
    const widths: (number | undefined)[] = new Array(length)
    for (let index = 0; index < length; index++) widths[index] = fixed[index] ?? calculated[index]
    return widths
}

export function assertColumnWidths(widths: readonly number[] | undefined, firstIndex = 0): void {
    if (widths === undefined) return
    for (let index = 0; index < widths.length; index++) {
        const width = widths[index]
        if (typeof width !== 'number' || !Number.isFinite(width) || width <= 0 || width > MAX_COLUMN_WIDTH) {
            throw new Error(`Column width ${firstIndex + index + 1} must be a number more than 0 and not more than ${MAX_COLUMN_WIDTH}`)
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
    /** The number of pictures in the file. Present only when the writer got an image. */
    images?: number
    /** The number of images that the writer skipped. Present only when the writer got an image. */
    skippedImages?: number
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
    filterRange?: string
    drawingNumber?: number
    hasComments?: boolean
    headerRows: number
    state: SheetState
}

interface PendingChart {
    number: number
    chart: ResolvedChart
    data: SheetRecord
}

interface OpenSheet {
    record: SheetRecord
    entry: DeflateEntry
    merges: MergeList
    sampleRows: GridCell[][] | undefined
    sampleRowIndexes: number[]
    samplePacked: (PackedColumns | undefined)[]
    sampleCells: number
    sampleChars: number
    pending: string
    fixedWidths: (number | undefined)[] | undefined
    fixedOverrides: (number | undefined)[] | undefined
    maxColumnCharacters: number
    rowWidths: (number | undefined)[] | undefined
    columnOverrides: (ColumnOptions | undefined)[]
    columnStyleIndexes: Map<number, number>[]
    columnStyle: ColumnStyler
    protection: SheetProtectionPlan | undefined
    passwordHash: Promise<string | Error> | undefined
    passwordAttributes: string | undefined
    conditionalFormats: ConditionalFormatPlan | undefined
    maxRowHeight: number
    autoFilter: boolean
    headerRows: number
    columnCount: number
    columnLists: ({ formula: string, firstRow: number, lastRow?: number } | undefined)[]
    widths: (number | undefined)[]
    drawing: DrawingSheet | undefined
    comments: CommentSheet | undefined
    charts: PendingChart[]
}

const xmlDeclaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const spreadsheetNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const relationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const packageRelationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships'
const drawingContentType = 'application/vnd.openxmlformats-officedocument.drawing+xml'
const chartContentType = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
const commentsContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml'
const vmlDefault = '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
const IMAGE_CONTENT_TYPES: Record<ImageType, string> = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif' }
const FIXED_ENTRY_COUNT = 5
const MEDIA_BLOCK_LENGTH = 64 * 1024
const MEDIA_COMPRESSION_LEVEL = 1
const PIXELS_PER_CHARACTER = 7
const worksheetContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'

function sheetTarget(sheetId: number): string {
    return `worksheets/sheet${sheetId}.xml`
}

function filterDefinedNames(tabs: SheetRecord[]): string {
    let names = ''
    for (let index = 0; index < tabs.length; index++) {
        const tab = tabs[index]
        if (!tab.filterRange) continue
        const sheetName = `'${tab.name.replace(/'/g, "''")}'`
        names += `<definedName name="_xlnm._FilterDatabase" localSheetId="${index}" hidden="1">${escapeExcelText(sheetName)}!${tab.filterRange}</definedName>`
    }
    return names ? `<definedNames>${names}</definedNames>` : ''
}

export function firstVisibleTab(tabs: readonly SheetRecord[]): number {
    for (let index = 0; index < tabs.length; index++) {
        if (tabs[index].state === 'visible') return index
    }
    throw new Error(`At least one sheet must be visible. The workbook has ${tabs.length} sheets, and all of them are "hidden" or "veryHidden".`)
}

function bookViewsXml(tabs: readonly SheetRecord[]): string {
    const first = firstVisibleTab(tabs)
    if (first === 0) return ''
    return `<bookViews><workbookView firstSheet="${first}" activeTab="${first}"/></bookViews>`
}

function workbookParts(tabs: SheetRecord[], hasFormulas: boolean, mediaTypes: readonly ImageType[], chartCount: number): [string, string][] {
    let sheetOverrides = ''
    let drawingOverrides = ''
    let mediaDefaults = ''
    for (const type of mediaTypes) mediaDefaults += `<Default Extension="${type}" ContentType="${IMAGE_CONTENT_TYPES[type]}"/>`
    for (let chart = 1; chart <= chartCount; chart++) drawingOverrides += `<Override PartName="/xl/charts/chart${chart}.xml" ContentType="${chartContentType}"/>`
    let sheetElements = ''
    let sheetRelationships = ''
    let commentOverrides = ''
    for (const tab of tabs) {
        if (tab.hasComments === true) commentOverrides += `<Override PartName="/xl/comments${tab.sheetId}.xml" ContentType="${commentsContentType}"/>`
        sheetOverrides += `<Override PartName="/xl/${sheetTarget(tab.sheetId)}" ContentType="${worksheetContentType}"/>`
        if (tab.drawingNumber !== undefined) drawingOverrides += `<Override PartName="/xl/drawings/drawing${tab.drawingNumber}.xml" ContentType="${drawingContentType}"/>`
        const stateAttribute = tab.state === 'visible' ? '' : ` state="${tab.state}"`
        sheetElements += `<sheet name="${escapeExcelText(tab.name)}" sheetId="${tab.sheetId}"${stateAttribute} r:id="rId${tab.sheetId}"/>`
        sheetRelationships += `<Relationship Id="rId${tab.sheetId}" Type="${relationshipNamespace}/worksheet" Target="${sheetTarget(tab.sheetId)}"/>`
    }
    return [
        ['xl/workbook.xml', xmlDeclaration
            + `<workbook xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}">`
            + bookViewsXml(tabs)
            + `<sheets>${sheetElements}</sheets>`
            + filterDefinedNames(tabs)
            + (hasFormulas ? '<calcPr fullCalcOnLoad="1"/>' : '')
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
            + mediaDefaults
            + (commentOverrides === '' ? '' : vmlDefault)
            + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            + sheetOverrides
            + drawingOverrides
            + commentOverrides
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

/** The start and end tags of the elements of a cell, with the prefix of the main namespace of the sheet. */
export interface CellTags {
    c: string
    cEnd: string
    f: string
    fEnd: string
    v: string
    vEnd: string
    is: string
    isEnd: string
    t: string
    tEnd: string
}

export function cellTags(prefix: string): CellTags {
    const name = prefix === '' ? '' : `${prefix}:`
    return {
        c: `<${name}c`, cEnd: `</${name}c>`, f: `<${name}f`, fEnd: `</${name}f>`, v: `<${name}v`, vEnd: `</${name}v>`,
        is: `<${name}is>`, isEnd: `</${name}is>`, t: `<${name}t`, tEnd: `</${name}t>`
    }
}

function formulaCell(reference: string, styleIndex: number, cell: GridCell, formula: string, value: GridCell['value']): string {
    const start = `<c r="${reference}" s="${styleIndex}"`
    const formulaXml = cell.arrayRange === undefined ? `<f>${escapeExcelText(formula)}</f>` : `<f t="array" ref="${cell.arrayRange}">${escapeExcelText(formula)}</f>`
    if (value === null || value === '') return `${start}>${formulaXml}</c>`
    if (typeof value === 'number') {
        return Number.isFinite(value) ? `${start}>${formulaXml}<v>${value}</v></c>` : `${start}>${formulaXml}</c>`
    }
    if (typeof value === 'boolean') return `${start} t="b">${formulaXml}<v>${value ? 1 : 0}</v></c>`
    return `${start} t="${cell.errorResult === true ? 'e' : 'str'}">${formulaXml}<v>${escapeExcelText(cellText(value))}</v></c>`
}

/** The `<c>` element of one cell. The row writer and the template writer both use it, so they write the same bytes. */
export function cellXml(reference: string, styleIndex: number, cell: GridCell): string {
    const value = cell.value
    if (cell.formula !== undefined) return formulaCell(reference, styleIndex, cell, cell.formula, value)
    if (value === null || value === '') return `<c r="${reference}" s="${styleIndex}"/>`
    if (typeof value === 'number' && Number.isFinite(value)) return `<c r="${reference}" s="${styleIndex}"><v>${value}</v></c>`
    if (typeof value === 'boolean') return `<c r="${reference}" s="${styleIndex}" t="b"><v>${value ? 1 : 0}</v></c>`
    const text = escapeExcelText(cellText(value))
    if (needsSpaceAttribute(text)) return `<c r="${reference}" s="${styleIndex}" t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`
    return `<c r="${reference}" s="${styleIndex}" t="inlineStr"><is><t>${text}</t></is></c>`
}

/** The same cell as `cellXml`, with the tags of a sheet that writes its elements with a prefix. The plain `cellXml` stays as it is, because it is the hot path of the writer. */
export function prefixedCellXml(reference: string, styleIndex: number, cell: GridCell, tags: CellTags): string {
    const value = cell.value
    const start = `${tags.c} r="${reference}" s="${styleIndex}"`
    if (cell.formula === undefined) {
        if (value === null || value === '') return `${start}/>`
        if (typeof value === 'number' && Number.isFinite(value)) return `${start}>${tags.v}>${value}${tags.vEnd}${tags.cEnd}`
        if (typeof value === 'boolean') return `${start} t="b">${tags.v}>${value ? 1 : 0}${tags.vEnd}${tags.cEnd}`
        const text = escapeExcelText(cellText(value))
        return `${start} t="inlineStr">${tags.is}${tags.t}${needsSpaceAttribute(text) ? ' xml:space="preserve"' : ''}>${text}${tags.tEnd}${tags.isEnd}${tags.cEnd}`
    }
    const text = escapeExcelText(cell.formula)
    const formulaXml = cell.arrayRange === undefined ? `${tags.f}>${text}${tags.fEnd}` : `${tags.f} t="array" ref="${cell.arrayRange}">${text}${tags.fEnd}`
    if (value === null || value === '') return `${start}>${formulaXml}${tags.cEnd}`
    if (typeof value === 'number') {
        return Number.isFinite(value) ? `${start}>${formulaXml}${tags.v}>${value}${tags.vEnd}${tags.cEnd}` : `${start}>${formulaXml}${tags.cEnd}`
    }
    if (typeof value === 'boolean') return `${start} t="b">${formulaXml}${tags.v}>${value ? 1 : 0}${tags.vEnd}${tags.cEnd}`
    return `${start} t="${cell.errorResult === true ? 'e' : 'str'}">${formulaXml}${tags.v}>${escapeExcelText(cellText(value))}${tags.vEnd}${tags.cEnd}`
}

function dataValidationsXml(sheet: OpenSheet, lastRow: number): string {
    let items = ''
    let count = 0
    for (let columnIndex = 0; columnIndex < sheet.columnLists.length; columnIndex++) {
        const list = sheet.columnLists[columnIndex]
        if (!list) continue
        const firstRow = Math.max(list.firstRow, sheet.headerRows + 1)
        const rangeEnd = list.lastRow ?? lastRow
        if (firstRow > rangeEnd) continue
        const column = columnName(columnIndex)
        items += '<dataValidation type="list" allowBlank="1" showErrorMessage="1" '
            + `sqref="${column}${firstRow}:${column}${rangeEnd}"><formula1>${escapeExcelText(list.formula)}</formula1></dataValidation>`
        count++
    }
    return count > 0 ? `<dataValidations count="${count}">${items}</dataValidations>` : ''
}

function cellText(value: string | number): string {
    const text = String(value)
    return text.length > MAX_CELL_TEXT_LENGTH ? text.slice(0, MAX_CELL_TEXT_LENGTH) : text
}

function wrapCode(wrapText: boolean | undefined): number {
    if (wrapText === undefined) return 0
    return wrapText ? 1 : 2
}

function verticalAlignCode(verticalAlign: VerticalAlign | undefined): number {
    if (verticalAlign === undefined) return 0
    return VERTICAL_ALIGNS.indexOf(verticalAlign) + 1
}

function frozenPaneXml(rows: number): string {
    const topLeftCell = `A${rows + 1}`
    return '<sheetViews><sheetView workbookViewId="0">'
        + `<pane ySplit="${rows}" topLeftCell="${topLeftCell}" activePane="bottomLeft" state="frozen"/>`
        + `<selection pane="bottomLeft" activeCell="${topLeftCell}" sqref="${topLeftCell}"/>`
        + '</sheetView></sheetViews>'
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
    if (hasInvalidXmlCharacter(name)) {
        throw new Error('The sheet name is not valid. It has a control character, a lone surrogate, U+FFFE or U+FFFF, which XML cannot hold. Remove the character.')
    }
}

function assertSheetPosition(position: number): void {
    if (!Number.isInteger(position) || position < 0) {
        throw new Error(`The sheet position must be a whole number of 0 or more. The position is ${position}.`)
    }
}

export function rowHeight(cells: GridCell[], maxRowHeight = MAX_ROW_HEIGHT): number {
    let height = MIN_ROW_HEIGHT
    for (const cell of cells) {
        const length = displayLength(cell)
        if (length === 0) continue
        const fontSize = cell.style?.fontSize ?? DEFAULT_FONT_SIZE
        const lineHeight = fontSize * LINE_HEIGHT_FACTOR
        const value = cell.value
        if (cell.style?.wrapText === false) height = Math.max(height, lineHeight)
        else if (typeof value === 'string' && value.includes('\n')) height = Math.max(height, lineFeedHeight(value, CHARACTERS_PER_LINE, fontSize))
        else height = Math.max(height, lineHeight, Math.ceil(length / CHARACTERS_PER_LINE) * lineHeight)
    }
    return Math.min(height, maxRowHeight)
}

function wrappedLineCount(text: string, charactersPerLine: number): number {
    let lines = 0
    let lineStart = 0
    while (lineStart <= text.length) {
        let lineEnd = text.indexOf('\n', lineStart)
        if (lineEnd < 0) lineEnd = text.length
        lines += Math.max(1, Math.ceil((lineEnd - lineStart) / charactersPerLine))
        lineStart = lineEnd + 1
    }
    return lines
}

function lineFeedHeight(text: string, charactersPerLine: number, fontSize: number): number {
    return wrappedLineCount(text, charactersPerLine) * fontSize * LINE_FEED_HEIGHT_FACTOR
}

export function rowHeightForWidths(
    cells: GridCell[],
    widths: readonly (number | undefined)[],
    columns: readonly (ColumnOptions | undefined)[],
    maxRowHeight = MAX_ROW_HEIGHT,
    packedColumns?: readonly number[]
): number {
    let height = MIN_ROW_HEIGHT
    for (let index = 0; index < cells.length; index++) {
        const cell = cells[index]
        const columnIndex = packedColumns === undefined ? index : packedColumns[index]
        if (displayLength(cell) === 0) continue
        const fontSize = cell.style?.fontSize ?? DEFAULT_FONT_SIZE
        const wrap = cell.style?.wrapText ?? columns[columnIndex]?.wrap ?? true
        let cellHeight = fontSize * LINE_HEIGHT_FACTOR
        if (wrap && typeof cell.value === 'string') {
            const charactersPerLine = Math.max(1, Math.floor(widths[columnIndex] ?? DEFAULT_COLUMN_WIDTH))
            if (cell.value.includes('\n')) cellHeight = lineFeedHeight(cell.value, charactersPerLine, fontSize)
            else cellHeight *= Math.ceil(cell.value.length / charactersPerLine)
        }
        height = Math.max(height, cellHeight)
        if (height >= maxRowHeight) return maxRowHeight
    }
    return Math.min(height, maxRowHeight)
}

/** The height that the runs with a font larger than the font of their cell need. */
function runRowHeight(cells: GridCell[], widths: readonly (number | undefined)[] | undefined, columns: readonly (ColumnOptions | undefined)[], maxRowHeight: number): number {
    let height = 0
    for (let index = 0; index < cells.length; index++) {
        const cell = cells[index]
        const runs = cell.extra?.runs
        if (runs === undefined) continue
        const fontSize = largestRunSize(runs)
        if (fontSize <= (cell.style?.fontSize ?? DEFAULT_FONT_SIZE)) continue
        const sized = [{ value: cell.value, style: { ...cell.style, fontSize } }]
        height = Math.max(height, widths === undefined ? rowHeight(sized, maxRowHeight) : rowHeightForWidths(sized, widths, columns, maxRowHeight, [index]))
    }
    return height
}

export function columnWidths(rows: GridCell[][], maxCharacters = MAX_COLUMN_CHARACTERS, packedRows?: readonly (PackedColumns | undefined)[]): number[] {
    const longest: number[] = []
    for (let rowNumber = 0; rowNumber < rows.length; rowNumber++) {
        const row = rows[rowNumber]
        const packed = packedRows?.[rowNumber]
        if (packed !== undefined) {
            while (longest.length < packed.width) longest.push(0)
        }
        for (let index = 0; index < row.length; index++) {
            const cell = row[index]
            const columnIndex = packed === undefined ? index : packed.columns[index]
            if (cell.spanColumns !== undefined) continue
            let length = cellValueWidth(cell.value, cell.style?.numberFormat, cell.style?.fontSize)
            const image = cell.image
            if (image !== undefined && (cell.imageColumns ?? 1) === 1) length = Math.max(length, Math.ceil(image.width / PIXELS_PER_CHARACTER))
            longest[columnIndex] = Math.max(longest[columnIndex] ?? 0, length)
        }
    }
    const widths: number[] = new Array(longest.length)
    for (let columnIndex = 0; columnIndex < longest.length; columnIndex++) {
        const characters = Math.min(Math.max((longest[columnIndex] ?? 0) + 2, Math.min(MIN_COLUMN_CHARACTERS, maxCharacters)), maxCharacters)
        widths[columnIndex] = Math.floor((characters * MAX_DIGIT_WIDTH + 5) / MAX_DIGIT_WIDTH * 256) / 256
    }
    return widths
}

export class WorkbookStreamWriter {
    private readonly zip: ZipWriter
    private readonly styles = new StyleRegistry()
    private readonly tabs: SheetRecord[] = []
    private readonly defaultSheetName: string
    private readonly defaultLayout: SheetOptions
    private readonly widthSampleRows: number
    private emittedCellCount = 0
    private readonly maxRows: number
    private sheet: OpenSheet | undefined
    private createdSheets = 0
    private totalRows = 0
    private zipFailure: Error | undefined
    private hasFormulas = false
    private state: 'open' | 'finished' | 'aborted' = 'open'
    private closingOutput = false
    private readonly imageOptions: ResolvedImageOptions
    private images: ImageStore | undefined
    private drawingSheets = 0
    private drawingCount = 0
    private chartCount = 0
    private commentCount = 0
    private commentUnits = 0
    private commentSheets = 0
    private sheetsWithDrawingAndComments = 0
    private nextShapeBlock = 1
    private drawingFolder: string | undefined
    private drawingsDisposed = false
    private readonly zipLimit: number
    private readonly entryLimit: number
    private zipBytes = 0
    private directoryBytes = ZIP_END_RECORD_BYTES
    private ending = false
    private readonly backgroundDeflate: boolean
    private readonly spoolCipher: SpoolCipher | undefined
    private readonly protectionHashes = new ProtectionHashes()
    private readonly countedFormatPlans = new WeakSet<ConditionalFormatPlan>()
    private conditionalFormatCount = 0

    constructor(private readonly sink: ByteSink, options: WorkbookWriterOptions = {}) {
        this.defaultSheetName = options.sheetName ?? 'Sheet1'
        assertSheetLayout(options)
        assertSheetState(options.sheetState)
        this.defaultLayout = {
            state: options.sheetState,
            columnWidths: options.columnWidths,
            columns: options.columns,
            freezeRows: options.freezeRows,
            autoFilter: options.autoFilter,
            maxRowHeight: options.maxRowHeight,
            autoWidth: options.autoWidth,
            maxColumnWidth: options.maxColumnWidth,
            protection: protectionPlan(options.protection),
            conditionalFormats: conditionalFormatPlan(options.conditionalFormats, undefined, 'the first sheet')
        }
        this.widthSampleRows = Math.max(1, options.widthSampleRows ?? DEFAULT_WIDTH_SAMPLE_ROWS)
        this.maxRows = options.maxRows ?? EXCEL_MAX_ROWS
        this.backgroundDeflate = options.backgroundDeflate === true
        this.imageOptions = resolveImageOptions(options)
        this.spoolCipher = sink.spoolCipher

        this.zipLimit = Math.min(options.maxZipBytes ?? MAX_ZIP32_BYTES, MAX_ZIP32_BYTES - 1)
        this.entryLimit = Math.min(options.maxEntryBytes ?? MAX_ZIP32_BYTES, MAX_ZIP32_BYTES - 1)
        this.zip = new ZipWriter((error, chunk) => {
            if (this.zipFailure) return
            if (error) {
                this.zipFailure = error
                return
            }
            const reserved = this.ending ? 0 : this.directoryBytes
            if (this.zipBytes + chunk.length + reserved > this.zipLimit) {
                this.zipFailure = this.zipLimitError()
                this.zip.terminate()
                return
            }
            this.zipBytes += chunk.length
            try {
                sink.write(chunk)
            } catch (writeError) {
                this.zipFailure = writeError as Error
                this.zip.terminate()
            }
        })
    }

    get emittedCells(): number {
        return this.emittedCellCount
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

    /** The store of the images. The writer makes it at the first image. */
    get imageStore(): ImageStore {
        this.assertOpen()
        if (this.images === undefined) this.images = new ImageStore(this.imageOptions, media => this.checkEntryBudget(media), this.spoolCipher)
        return this.images
    }

    /** The name of the open sheet, or `undefined` when no sheet is open. */
    get openSheetName(): string | undefined {
        return this.sheet?.record.name
    }

    get sheetCount(): number {
        return this.tabs.length
    }

    /** True when the next row goes to a sheet with protection. */
    get protectsSheet(): boolean {
        return (this.sheet === undefined ? this.defaultLayout.protection : this.sheet.protection) !== undefined
    }

    get styleCount(): number {
        return this.styles.size
    }

    startSheet(name: string, options: SheetOptions = {}): void {
        this.assertOpen()
        assertSheetName(name)
        if (this.tabs.length >= MAX_SHEETS) throw new WorkbookLimitError(`The workbook has more than ${MAX_SHEETS} sheets. The reader of this library cannot open such a file.`)
        const lowerCaseName = name.toLowerCase()
        for (const tab of this.tabs) {
            if (tab.name.toLowerCase() === lowerCaseName) throw new Error(`A sheet with the name "${tab.name}" already exists`)
        }
        const position = options.position ?? this.tabs.length
        assertSheetPosition(position)
        assertSheetLayout(options)
        assertSheetState(options.state)
        const conditionalFormats = conditionalFormatPlan(options.conditionalFormats, undefined, `the sheet "${name}"`)
        if (conditionalFormats !== undefined) this.countConditionalFormats(conditionalFormats)

        this.closeSheet()
        this.createdSheets++
        const record: SheetRecord = { name, sheetId: this.createdSheets, rows: 0, headerRows: 0, state: options.state ?? 'visible' }
        this.tabs.splice(Math.min(position, this.tabs.length), 0, record)
        this.checkSheetEntryBudget()
        const entry = this.addEntry(`xl/${sheetTarget(record.sheetId)}`, undefined, true)
        const fixedWidths = fixedColumnWidths(options)
        const usesColumnLayout = fixedWidths !== undefined || options.columns !== undefined
        const mergesFixedWidths = options.autoWidth === true && fixedWidths !== undefined
        const immediateWidths = mergesFixedWidths ? undefined : fixedWidths ?? (options.autoWidth === false ? [] : undefined)
        const protection = protectionPlan(options.protection)
        const writer = this
        const sheet: OpenSheet = {
            record,
            entry,
            merges: new MergeList(),
            sampleRows: [],
            sampleRowIndexes: [],
            samplePacked: [],
            sampleCells: 0,
            sampleChars: 0,
            pending: '',
            fixedWidths: immediateWidths,
            fixedOverrides: mergesFixedWidths ? fixedWidths : undefined,
            maxColumnCharacters: options.maxColumnWidth ?? MAX_COLUMN_CHARACTERS,
            rowWidths: usesColumnLayout ? [] : undefined,
            columnOverrides: protection === undefined ? columnStyleOverrides(options.columns) : protectedColumnOverrides(options.columns),
            columnStyleIndexes: [],
            columnStyle: protection === undefined ? columnStyle : protectedColumnStyle,
            protection,
            passwordHash: protection?.passwordAttributes(this.protectionHashes, { get closed() { return writer.state === 'aborted' } }),
            passwordAttributes: undefined,
            conditionalFormats,
            maxRowHeight: options.maxRowHeight ?? MAX_ROW_HEIGHT,
            autoFilter: options.autoFilter === true,
            headerRows: 0,
            columnCount: 0,
            columnLists: [],
            widths: [],
            drawing: undefined,
            comments: undefined,
            charts: []
        }
        this.sheet = sheet
        this.append(xmlDeclaration + `<worksheet xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}">`)
        if (options.freezeRows) this.append(frozenPaneXml(options.freezeRows))
        if (immediateWidths) this.startSheetData(sheet)
    }

    /** The sheets that share a plan, as the sheets of `sheetOverflow` do, count one time. */
    private countConditionalFormats(plan: ConditionalFormatPlan): void {
        if (this.countedFormatPlans.has(plan)) return
        const count = this.conditionalFormatCount + plan.formats.length
        if (count > MAX_FORMATS_PER_WORKBOOK) throw new WorkbookLimitError(`A workbook can have ${MAX_FORMATS_PER_WORKBOOK} conditional formats at most.`)
        this.conditionalFormatCount = count
        this.countedFormatPlans.add(plan)
    }

    markHeaderRows(): void {
        const sheet = this.sheet
        if (!sheet) return
        sheet.headerRows = sheet.record.rows
        sheet.record.headerRows = sheet.record.rows
    }

    assertCanWrite(additionalRows: number): void {
        const rows = this.rowCount + additionalRows
        if (rows > this.maxRows) throw new SheetRowLimitError(this.maxRows, rows)
    }

    writeRow(cells: GridCell[]): void {
        const sheet = this.startRow(cells.length)
        if (sheet.sampleRows) this.sampleRow(sheet, sheet.sampleRows, cells, undefined)
        else this.appendRow(cells, sheet.record.rows - 1)
    }

    writePackedRow(cells: GridCell[], packed: PackedColumns): void {
        const sheet = this.startRow(packed.width)
        if (sheet.sampleRows) this.sampleRow(sheet, sheet.sampleRows, cells, packed)
        else this.appendPackedRow(cells, sheet.record.rows - 1, packed)
    }

    private startRow(width: number): OpenSheet {
        const sheet = this.openSheet()
        this.emittedCellCount += width
        this.assertCanWrite(1)
        sheet.record.rows++
        this.totalRows++
        return sheet
    }

    private sampleRow(sheet: OpenSheet, rows: GridCell[][], cells: GridCell[], packed: PackedColumns | undefined): void {
        rows.push(cells)
        sheet.sampleRowIndexes.push(sheet.record.rows - 1)
        sheet.samplePacked.push(packed)
        sheet.sampleCells += packed === undefined ? cells.length : packed.width
        sheet.sampleChars += sampleCharacters(cells)
        if (
            rows.length >= this.widthSampleRows ||
            sheet.sampleCells >= WIDTH_SAMPLE_CELLS ||
            sheet.sampleChars >= WIDTH_SAMPLE_CHARS
        ) this.startSheetData(sheet)
    }

    skipRows(count: number): void {
        const sheet = this.openSheet()
        this.assertCanWrite(count)
        sheet.record.rows += count
        this.totalRows += count
    }

    addMerge(firstRow: number, firstColumn: number, lastRow: number, lastColumn: number): void {
        this.openSheet().merges.add(firstRow, firstColumn, lastRow, lastColumn)
    }

    /** True when the open entry holds more uncompressed bytes than one flush should leave behind. */
    get queueFull(): boolean {
        return (this.sheet?.entry.queuedBytes ?? 0) > MAX_QUEUED_BYTES
    }

    /**
     * Resolves when at most `limit` bytes of uncompressed XML (128 KiB by default) wait for the compression and the output has
     * no back pressure. One row is the unit: a single row can add its whole XML before the next check.
     */
    async flushed(limit = MAX_QUEUED_BYTES): Promise<void> {
        await this.settle(this.sheet?.entry, limit)
    }

    private async settle(entry: DeflateEntry | undefined, limit?: number): Promise<void> {
        this.throwZipFailure()
        if (entry !== undefined) await this.zipFailureFirst(limit === undefined ? entry.idle() : entry.drained(limit))
        this.throwZipFailure()
        await this.sink.flushed()
        this.throwZipFailure()
    }

    async finish(): Promise<WorkbookResult> {
        try {
            return await this.finishWorkbook()
        } catch (error) {
            try {
                this.disposeImages()
            } catch (cleanUpError) {
                mentionLeftover(error, cleanUpError)
            }
            throw error
        }
    }

    private async finishWorkbook(): Promise<WorkbookResult> {
        this.openSheet()
        await this.completeSheet()
        const mediaTypes = await this.writeMedia()

        await this.addStyles()
        for (const [path, content] of workbookParts(this.tabs, this.hasFormulas, mediaTypes, this.chartCount)) this.addPart(path, content)
        this.ending = true
        this.zip.end()
        this.throwZipFailure()
        this.disposeImages()

        this.state = 'finished'
        this.closingOutput = true
        try {
            await this.sink.close()
        } catch (error) {
            await this.sink.abort(error as Error).catch(cleanUpError => mentionLeftover(error, cleanUpError))
            throw error
        } finally {
            this.closingOutput = false
        }
        const sheets: SheetSummary[] = []
        for (const tab of this.tabs) sheets.push({ name: tab.name, rows: tab.rows })
        const result: WorkbookResult = { rows: this.totalRows, sheets }
        if (this.images !== undefined) {
            result.images = this.images.placements
            result.skippedImages = this.images.skipped
        }
        return result
    }

    /** Puts a picture with a fixed size on the open sheet. The row heights do not change. */
    placeImage(media: number, size: PixelSize, alt: string | undefined, column: number, row: number, offsetX: number, offsetY: number): void {
        const sheet = this.openSheet()
        const drawing = this.drawingOf(sheet)
        const offsets = this.anchorOffsets(sheet, column, offsetX, offsetY)
        drawing.add(fixedAnchorXml(drawing.nextShapeId(), drawing.relationshipId(media), alt, column, row, offsets.x, offsets.y, size))
    }

    /** The name of the sheet that holds the data of a chart. The default is the open sheet. */
    dataSheetName(name: string | undefined): string {
        const sheet = this.openSheet()
        if (name === undefined) return sheet.record.name
        if (typeof name !== 'string') throw new ChartError('BAD_SHEET', 'dataSheet must be a sheet name')
        const lowerCaseName = name.toLowerCase()
        for (const tab of this.tabs) {
            if (tab.name.toLowerCase() === lowerCaseName) return tab.name
        }
        throw new ChartError('BAD_SHEET', `The data sheet "${name.length > 64 ? name.slice(0, 64) + '...' : name}" does not exist. Use the open sheet or a sheet that is already complete.`)
    }

    /** Puts a chart with a fixed size on the open sheet. The chart part is written when the sheet closes. */
    placeChart(chart: ResolvedChart, dataSheet: string): void {
        const sheet = this.openSheet()
        let data: SheetRecord | undefined
        for (const tab of this.tabs) {
            if (tab.name === dataSheet) data = tab
        }
        if (data === undefined) throw new ChartError('BAD_SHEET', 'The data sheet does not exist')
        if (sheet.charts.length >= MAX_CHARTS_PER_SHEET) throw new ChartError('TOO_MANY_CHARTS', `A sheet holds ${MAX_CHARTS_PER_SHEET} charts at most.`)
        if (this.chartCount >= MAX_CHARTS) throw new ChartError('TOO_MANY_CHARTS', `A workbook holds ${MAX_CHARTS} charts at most.`)
        const entries = this.entryCount(this.images?.count ?? 0, 1)
        if (entries > MAX_ZIP_ENTRIES) {
            throw new ChartError('TOO_MANY_CHARTS', `The workbook would have ${entries} zip entries. The limit is ${MAX_ZIP_ENTRIES}, so that the reader can open the file. Use fewer charts, images or sheets.`)
        }
        const drawing = this.drawingOf(sheet)
        const number = ++this.chartCount
        const offsets = this.anchorOffsets(sheet, chart.column, chart.offsetX, chart.offsetY)
        drawing.add(chartAnchorXml(
            drawing.nextShapeId(), drawing.chartRelationshipId(number), chart.column, chart.row, offsets.x, offsets.y,
            { width: chart.width, height: chart.height }
        ))
        sheet.charts.push({ number, chart, data })
    }

    private anchorOffsets(sheet: OpenSheet, column: number, offsetX: number, offsetY: number): { x: number, y: number } {
        const widths = sheet.fixedWidths ?? (sheet.sampleRows === undefined ? sheet.widths : undefined)
        const cellWidth = widths === undefined ? columnPixels(MAX_COLUMN_WIDTH) : columnPixels(widths[column])
        const cellHeight = rowPixels(MAX_ROW_HEIGHT)
        return { x: Math.min(offsetX, Math.max(0, cellWidth - 1)), y: Math.min(offsetY, Math.max(0, cellHeight - 1)) }
    }

    async abort(error?: Error): Promise<void> {
        if (this.closingOutput) return this.sink.abort(error)
        if (this.state !== 'open') return
        this.state = 'aborted'
        this.images?.cancel()
        let leftover: unknown
        try {
            this.disposeImages()
        } catch (cleanUpError) {
            leftover = cleanUpError
        }
        this.sheet = undefined
        this.zipFailure ??= error ?? new Error('The export was aborted')
        this.zip.terminate()
        try {
            await this.sink.abort(error)
        } catch (outputError) {
            mentionLeftover(outputError, leftover)
            throw outputError
        }
        if (leftover !== undefined) throw leftover
    }

    private openSheet(): OpenSheet {
        this.assertOpen()
        if (!this.sheet) this.startSheet(this.defaultSheetName, this.defaultLayout)
        return this.currentSheet()
    }

    private currentSheet(): OpenSheet {
        if (!this.sheet) throw new Error('The writer has no open sheet')
        return this.sheet
    }

    private addEntry(name: string, level?: number, large = false): DeflateEntry {
        this.directoryBytes += ZIP_DIRECTORY_ENTRY_BYTES + Buffer.byteLength(name)
        if (this.zipBytes + this.directoryBytes > this.zipLimit) throw this.zipLimitError()
        const entry = large && this.backgroundDeflate ? new BackgroundZipDeflate(name, level, this.entryLimit) : new NativeZipDeflate(name, level, this.entryLimit)
        this.zip.add(entry)
        return entry
    }

    private zipLimitError(): WorkbookLimitError {
        return new WorkbookLimitError(`The .xlsx file would be more than ${this.zipLimit} bytes. A zip file without Zip64 cannot be bigger. Write fewer rows, fewer images or use more files.`)
    }

    private addPart(path: string, content: string): void {
        const entry = this.addEntry(path)
        entry.push(utf8Bytes(content), true)
    }

    private async addStyles(): Promise<void> {
        const bytes = utf8Bytes(this.styles.toXml())
        if (!this.backgroundDeflate || bytes.length <= LARGE_PART_BYTES) {
            const entry = this.addEntry('xl/styles.xml')
            entry.push(bytes, true)
            return
        }
        const entry = this.addEntry('xl/styles.xml', undefined, true)
        for (let offset = 0; offset < bytes.length; offset += PENDING_FLUSH_LENGTH) {
            entry.push(bytes.subarray(offset, Math.min(offset + PENDING_FLUSH_LENGTH, bytes.length)), false)
            await this.settle(entry, MAX_QUEUED_BYTES)
        }
        entry.push(new Uint8Array(0), true)
        await this.finishEntry(entry)
    }

    private disposeImages(): void {
        this.drawingsDisposed = true
        try {
            this.sheet?.drawing?.close()
            this.sheet?.comments?.close()
        } catch {
            // The folder of these files goes next, and an error there names it.
        }
        try {
            this.images?.dispose()
        } finally {
            if (this.drawingFolder !== undefined) {
                removeFolder(this.drawingFolder)
                this.drawingFolder = undefined
            }
        }
    }

    private drawingDirectory(): string {
        if (this.state === 'aborted' || this.drawingsDisposed) throw new Error('The writer is closed')
        if (this.drawingFolder === undefined) {
            this.drawingFolder = fs.mkdtempSync(path.join(this.imageOptions.tempDir ?? os.tmpdir(), 'xlsx-tools-drawings-'))
        }
        return this.drawingFolder
    }

    private entryCount(mediaCount: number, extraCharts: number): number {
        const pending = this.sheet !== undefined && this.sheet.drawing === undefined ? 1 : 0
        const sharedRelationships = this.sheetsWithDrawingAndComments + (pending === 1 && this.sheet?.record.hasComments === true ? 1 : 0)
        return FIXED_ENTRY_COUNT + this.tabs.length + 3 * (this.drawingSheets + pending) + mediaCount + this.chartCount + extraCharts
            + 3 * this.commentSheets - sharedRelationships
    }

    private checkEntryBudget(mediaCount: number): void {
        const entries = this.entryCount(mediaCount, 0)
        if (entries > MAX_ZIP_ENTRIES) {
            throw new ImageError('TOO_MANY_ENTRIES', `The workbook would have ${entries} zip entries. The limit is ${MAX_ZIP_ENTRIES}, so that the reader can open the file. Use fewer different images or fewer sheets.`)
        }
    }

    private checkSheetEntryBudget(): void {
        const entries = this.entryCount(this.images?.count ?? 0, 0)
        if (entries <= MAX_ZIP_ENTRIES) return
        if (this.images !== undefined && this.images.count > 0) this.checkEntryBudget(this.images.count)
        throw new WorkbookLimitError(`The workbook would have ${entries} zip entries. The limit is ${MAX_ZIP_ENTRIES}, so that the reader can open the file. Use fewer sheets or fewer charts.`)
    }

    private drawingOf(sheet: OpenSheet): DrawingSheet {
        if (sheet.drawing === undefined) {
            this.drawingSheets++
            if (sheet.record.hasComments === true) this.sheetsWithDrawingAndComments++
            const drawing = new DrawingSheet(() => this.drawingDirectory(), `anchors-${sheet.record.sheetId}.tmp`, this.spoolCipher)
            sheet.drawing = drawing
            this.checkEntryBudget(this.images?.count ?? 0)
        }
        return sheet.drawing
    }

    private commentsOf(sheet: OpenSheet): CommentSheet {
        sheet.comments ??= new CommentSheet(() => this.drawingDirectory(), sheet.record.sheetId, this.nextShapeBlock, this.spoolCipher)
        return sheet.comments
    }

    private addComment(sheet: OpenSheet, note: ResolvedNote, rowIndex: number, columnIndex: number): void {
        if (this.commentCount >= MAX_COMMENTS) throw new WorkbookLimitError(`A workbook can have ${MAX_COMMENTS} comments at most.`)
        if (this.commentUnits + note.text.length > MAX_COMMENT_UNITS) {
            throw new WorkbookLimitError(`The texts of all comments of a workbook can have ${MAX_COMMENT_UNITS} UTF-16 units at most.`)
        }
        const comments = this.commentsOf(sheet)
        if (sheet.record.hasComments !== true) {
            sheet.record.hasComments = true
            this.commentSheets++
            if (sheet.drawing !== undefined) this.sheetsWithDrawingAndComments++
            this.checkCommentEntryBudget()
        }
        comments.add(note, rowIndex, columnIndex, sheet.widths)
        this.commentCount++
        this.commentUnits += note.text.length
    }

    private checkCommentEntryBudget(): void {
        const entries = this.entryCount(this.images?.count ?? 0, 0)
        if (entries > MAX_ZIP_ENTRIES) {
            throw new WorkbookLimitError(`The workbook would have ${entries} zip entries. The limit is ${MAX_ZIP_ENTRIES}, so that the reader can open the file. Use comments on fewer sheets, or use fewer sheets, images or charts.`)
        }
    }

    private commentParts(comments: CommentSheet): [string, Generator<Uint8Array>][] {
        return [
            [`xl/comments${comments.number}.xml`, comments.commentsPieces()],
            [`xl/drawings/vmlDrawing${comments.number}.vml`, comments.vmlPieces()]
        ]
    }

    private addSheetRelationships(sheet: OpenSheet): void {
        const commentsNumber = sheet.record.hasComments === true ? sheet.record.sheetId : undefined
        this.addPart(`xl/worksheets/_rels/sheet${sheet.record.sheetId}.xml.rels`, sheetRelationshipsXml(sheet.record.drawingNumber, commentsNumber))
    }

    private writeComments(sheet: OpenSheet, comments: CommentSheet): void {
        for (const [name, pieces] of this.commentParts(comments)) {
            const entry = this.addEntry(name, MEDIA_COMPRESSION_LEVEL, true)
            for (const piece of pieces) {
                entry.push(piece, false)
                this.throwZipFailure()
            }
            entry.push(new Uint8Array(0), true)
            this.throwZipFailure()
        }
        if (sheet.drawing === undefined) this.addSheetRelationships(sheet)
    }

    private async writeCommentsFlowing(sheet: OpenSheet, comments: CommentSheet): Promise<void> {
        for (const [name, pieces] of this.commentParts(comments)) {
            const entry = this.addEntry(name, MEDIA_COMPRESSION_LEVEL, true)
            for (const piece of pieces) {
                entry.push(piece, false)
                await this.settle(entry)
            }
            entry.push(new Uint8Array(0), true)
            await this.finishEntry(entry)
        }
        if (sheet.drawing === undefined) this.addSheetRelationships(sheet)
    }

    private mediaName(media: number): string {
        return `image${media + 1}.${this.imageStore.typeOf(media)}`
    }

    private writeDrawing(sheet: OpenSheet, drawing: DrawingSheet): void {
        const entry = this.startDrawingEntry(sheet)
        for (const piece of drawing.pieces()) {
            entry.push(piece, false)
            this.throwZipFailure()
        }
        this.endDrawingEntry(sheet, drawing, entry)
        for (const pending of sheet.charts) this.writeChart(pending)
    }

    private writeChart(pending: PendingChart): void {
        const data: ChartDataSheet = { name: pending.data.name, rows: pending.data.rows, headerRows: pending.data.headerRows }
        this.addPart(`xl/charts/chart${pending.number}.xml`, chartPartXml(pending.chart, data))
        this.throwZipFailure()
    }

    private async writeDrawingFlowing(sheet: OpenSheet, drawing: DrawingSheet): Promise<void> {
        const entry = this.startDrawingEntry(sheet)
        for (const piece of drawing.pieces()) {
            entry.push(piece, false)
            await this.settle(entry)
        }
        entry.push(new Uint8Array(0), true)
        await this.finishEntry(entry)
        this.addDrawingParts(sheet, drawing)
        for (const pending of sheet.charts) {
            this.writeChart(pending)
            await this.sink.flushed()
        }
    }

    private async finishEntry(entry: DeflateEntry): Promise<void> {
        this.throwZipFailure()
        await this.zipFailureFirst(entry.finished())
        await this.settle(undefined)
    }

    private async zipFailureFirst(waiting: Promise<void>): Promise<void> {
        try {
            await waiting
        } catch (error) {
            throw this.zipFailure ?? error
        }
    }

    private startDrawingEntry(sheet: OpenSheet): DeflateEntry {
        const number = ++this.drawingCount
        sheet.record.drawingNumber = number
        return this.addEntry(`xl/drawings/drawing${number}.xml`, MEDIA_COMPRESSION_LEVEL, true)
    }

    private endDrawingEntry(sheet: OpenSheet, drawing: DrawingSheet, entry: DeflateEntry): void {
        entry.push(new Uint8Array(0), true)
        this.throwZipFailure()
        this.addDrawingParts(sheet, drawing)
    }

    private addDrawingParts(sheet: OpenSheet, drawing: DrawingSheet): void {
        const number = sheet.record.drawingNumber as number
        this.addSheetRelationships(sheet)
        this.addPart(`xl/drawings/_rels/drawing${number}.xml.rels`, drawingRelationshipsXml(drawing.relationships, media => this.mediaName(media)))
        drawing.close()
    }

    private async writeMedia(): Promise<ImageType[]> {
        const store = this.images
        const types: ImageType[] = []
        if (store === undefined || store.count === 0) return types
        const block = new Uint8Array(MEDIA_BLOCK_LENGTH)
        for (let media = 0; media < store.count; media++) {
            const type = store.typeOf(media)
            if (!types.includes(type)) types.push(type)
            const length = store.lengthOf(media)
            const entry = this.addEntry(`xl/media/${this.mediaName(media)}`, MEDIA_COMPRESSION_LEVEL, length > MEDIA_BLOCK_LENGTH)
            if (length === 0) entry.push(new Uint8Array(0), true)
            let offset = 0
            while (offset < length) {
                const read = store.readBlock(media, offset, block)
                if (read === 0) throw new Error('The temporary file of the images is shorter than expected')
                offset += read
                entry.push(block.subarray(0, read), offset >= length)
                await this.settle(entry)
            }
            await this.finishEntry(entry)
        }
        types.sort()
        return types
    }

    /** Completes the open sheet. The drawing of the sheet goes to the output with back pressure. */
    async completeSheet(): Promise<void> {
        if (this.sheet?.passwordHash !== undefined) await this.awaitPasswordHash(this.sheet, this.sheet.passwordHash)
        const sheet = this.backgroundDeflate ? await this.finishSheetXmlFlowing() : this.finishSheetXml()
        if (sheet === undefined) return
        try {
            await this.finishEntry(sheet.entry)
            if (sheet.drawing !== undefined) await this.writeDrawingFlowing(sheet, sheet.drawing)
            if (sheet.record.hasComments === true) await this.writeCommentsFlowing(sheet, sheet.comments as CommentSheet)
        } finally {
            sheet.drawing?.close()
            sheet.comments?.close()
        }
    }

    private async awaitPasswordHash(sheet: OpenSheet, passwordHash: Promise<string | Error>): Promise<void> {
        const attributes = await passwordHash
        this.throwZipFailure()
        if (attributes instanceof Error) throw attributes
        sheet.passwordAttributes = attributes
    }

    private closeSheet(): void {
        if (this.backgroundDeflate && this.sheet !== undefined) throw new Error('Call completeSheet before startSheet')
        const sheet = this.finishSheetXml()
        if (sheet === undefined) return
        try {
            if (sheet.drawing !== undefined) this.writeDrawing(sheet, sheet.drawing)
            if (sheet.record.hasComments === true) this.writeComments(sheet, sheet.comments as CommentSheet)
        } finally {
            sheet.drawing?.close()
            sheet.comments?.close()
        }
    }

    private finishSheetXml(): OpenSheet | undefined {
        const sheet = this.sheet
        if (!sheet) return undefined
        this.finishSheetHead(sheet)
        if (sheet.merges.length > 0) {
            this.append(`<mergeCells count="${sheet.merges.length}">`)
            for (let index = 0; index < sheet.merges.length; index++) this.append(`<mergeCell ref="${sheet.merges.reference(index)}"/>`)
            this.append('</mergeCells>')
        }
        const plan = sheet.conditionalFormats
        if (plan !== undefined) {
            for (let index = 0; index < plan.formats.length; index++) this.appendConditionalFormat(sheet, plan, index)
        }
        this.finishSheetTail(sheet)
        return sheet
    }

    private async finishSheetXmlFlowing(): Promise<OpenSheet | undefined> {
        const sheet = this.sheet
        if (!sheet) return undefined
        this.finishSheetHead(sheet)
        if (sheet.merges.length > 0) {
            this.append(`<mergeCells count="${sheet.merges.length}">`)
            for (let index = 0; index < sheet.merges.length; index++) {
                this.append(`<mergeCell ref="${sheet.merges.reference(index)}"/>`)
                if (index % MERGES_BETWEEN_CHECKS === MERGES_BETWEEN_CHECKS - 1 && this.queueFull) await this.flushed()
            }
            this.append('</mergeCells>')
        }
        const plan = sheet.conditionalFormats
        if (plan !== undefined) {
            for (let index = 0; index < plan.formats.length; index++) {
                this.appendConditionalFormat(sheet, plan, index)
                if (this.queueFull) await this.flushed()
            }
        }
        this.finishSheetTail(sheet)
        return sheet
    }

    private appendConditionalFormat(sheet: OpenSheet, plan: ConditionalFormatPlan, index: number): void {
        this.append(conditionalFormatXml(plan.formats[index], index + 1, sheet.record.rows, dxf => this.styles.dxfIndexOf(dxf)))
    }

    private finishSheetHead(sheet: OpenSheet): void {
        if (sheet.sampleRows) this.startSheetData(sheet)

        this.append('</sheetData>')
        if (sheet.protection !== undefined) {
            if (sheet.passwordHash !== undefined && sheet.passwordAttributes === undefined) throw new Error('Call completeSheet before startSheet')
            this.append(sheet.protection.elementXml(sheet.passwordAttributes ?? ''))
        }
        if (sheet.autoFilter && sheet.record.rows > 0 && sheet.columnCount > 0) {
            const firstRow = Math.min(Math.max(sheet.headerRows, 1), sheet.record.rows)
            const lastColumn = columnName(sheet.columnCount - 1)
            this.append(`<autoFilter ref="A${firstRow}:${lastColumn}${sheet.record.rows}"/>`)
            sheet.record.filterRange = `$A$${firstRow}:$${lastColumn}$${sheet.record.rows}`
        }
    }

    private finishSheetTail(sheet: OpenSheet): void {
        this.append(dataValidationsXml(sheet, sheet.record.rows))
        let drawingElement = sheet.drawing === undefined ? '' : '<drawing r:id="rId1"/>'
        const comments = sheet.comments
        if (comments !== undefined) {
            comments.finish()
            if (comments.count > 0) drawingElement += '<legacyDrawing r:id="rId2"/>'
            this.nextShapeBlock = comments.nextShapeBlock
        }
        this.append(`<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>${drawingElement}</worksheet>`)
        this.flushPending(true)
        this.sheet = undefined
    }

    private startSheetData(sheet: OpenSheet): void {
        const rows = sheet.sampleRows ?? []
        sheet.sampleRows = undefined

        const widths: (number | undefined)[] = sheet.fixedWidths ?? mergedWidths(columnWidths(rows, sheet.maxColumnCharacters, sheet.samplePacked), sheet.fixedOverrides)
        if (sheet.rowWidths) sheet.rowWidths = widths
        sheet.widths = widths
        let hasWidth = false
        for (const width of widths) {
            if (width !== undefined) hasWidth = true
        }
        if (hasWidth) {
            this.append('<cols>')
            for (let index = 0; index < widths.length; index++) {
                if (widths[index] === undefined) continue
                this.append(`<col min="${index + 1}" max="${index + 1}" width="${widths[index]}" customWidth="1"/>`)
            }
            this.append('</cols>')
        }
        this.append('<sheetData>')
        const rowIndexes = sheet.sampleRowIndexes
        sheet.sampleRowIndexes = []
        const packedRows = sheet.samplePacked
        sheet.samplePacked = []
        for (let index = 0; index < rows.length; index++) {
            const packed = packedRows[index]
            if (packed === undefined) this.appendRow(rows[index], rowIndexes[index])
            else this.appendPackedRow(rows[index], rowIndexes[index], packed)
        }
    }

    /** A packed row has only values, so it needs no code for pictures, formulas or lists. */
    private appendPackedRow(cells: GridCell[], rowIndex: number, packed: PackedColumns): void {
        const sheet = this.currentSheet()
        const columns = packed.columns
        if (packed.width > sheet.columnCount) sheet.columnCount = packed.width
        const height = sheet.rowWidths
            ? rowHeightForWidths(cells, sheet.rowWidths, sheet.columnOverrides, sheet.maxRowHeight, columns)
            : rowHeight(cells, sheet.maxRowHeight)
        let xml = `<row r="${rowIndex + 1}" ht="${height}" customHeight="1">`
        for (let index = 0; index < cells.length; index++) {
            const cell = cells[index]
            xml += cellXml(cellReference(rowIndex, columns[index]), this.cellStyleIndex(sheet, cell.style, columns[index]), cell)
            if (xml.length >= ROW_PIECE_LENGTH) {
                this.append(xml)
                xml = ''
            }
        }
        this.append(xml + '</row>')
        if (sheet.comments !== undefined || rowIndex >= FIRST_TAIL_ROW) this.commentsOf(sheet).row(rowIndex, rowPixels(height))
    }

    private appendRow(cells: GridCell[], rowIndex: number): void {
        const sheet = this.currentSheet()
        if (cells.length > sheet.columnCount) sheet.columnCount = cells.length
        let height = sheet.rowWidths
            ? rowHeightForWidths(cells, sheet.rowWidths, sheet.columnOverrides, sheet.maxRowHeight)
            : rowHeight(cells, sheet.maxRowHeight)
        if (runSizes.used) height = Math.max(height, runRowHeight(cells, sheet.rowWidths, sheet.columnOverrides, sheet.maxRowHeight))
        const hasImages = this.images !== undefined && this.rowHasImages(cells)
        if (hasImages) height = Math.min(Math.max(height, this.imageRowHeight(sheet, cells)), sheet.maxRowHeight)
        let xml = `<row r="${rowIndex + 1}" ht="${height}" customHeight="1">`
        for (let columnIndex = 0; columnIndex < cells.length; columnIndex++) {
            const cell = cells[columnIndex]
            if (cell.extra !== undefined) {
                if (cell.extra.omitted !== true) xml = this.appendExtraCell(sheet, cell, rowIndex, columnIndex, xml)
                continue
            }
            const reference = cellReference(rowIndex, columnIndex)
            const styleIndex = this.cellStyleIndex(sheet, cell.style, columnIndex)
            if (cell.listFormula !== undefined) sheet.columnLists[columnIndex] = { formula: cell.listFormula, firstRow: rowIndex + 2, lastRow: cell.listLastRow }
            if (cell.formula !== undefined) this.hasFormulas = true
            xml += cellXml(reference, styleIndex, cell)
            if (xml.length >= ROW_PIECE_LENGTH) {
                this.append(xml)
                xml = ''
            }
        }
        this.append(xml + '</row>')
        if (hasImages) this.anchorRowImages(sheet, cells, rowIndex, height)
        if (sheet.comments !== undefined || rowIndex >= FIRST_TAIL_ROW) this.commentsOf(sheet).row(rowIndex, rowPixels(height))
    }

    /** The row loop sends a cell with `extra` here. It gives the part of the row that is not appended yet. */
    private appendExtraCell(sheet: OpenSheet, cell: GridCell, rowIndex: number, columnIndex: number, pending: string): string {
        const reference = cellReference(rowIndex, columnIndex)
        const styleIndex = this.cellStyleIndex(sheet, cell.style, columnIndex)
        if (cell.listFormula !== undefined) sheet.columnLists[columnIndex] = { formula: cell.listFormula, firstRow: rowIndex + 2, lastRow: cell.listLastRow }
        if (cell.formula !== undefined) this.hasFormulas = true
        const note = cell.extra?.comment
        if (note !== undefined) this.addComment(sheet, note, rowIndex, columnIndex)
        const runs = cell.extra?.runs
        const xml = pending + (runs === undefined
            ? cellXml(reference, styleIndex, cell)
            : richCellXml(reference, styleIndex, cell.value as string, runs, cellRunFont(cell.style)))
        if (xml.length < ROW_PIECE_LENGTH) return xml
        this.append(xml)
        return ''
    }

    private rowHasImages(cells: GridCell[]): boolean {
        for (let columnIndex = 0; columnIndex < cells.length; columnIndex++) {
            if (cells[columnIndex].image !== undefined) return true
        }
        return false
    }

    private imageRowHeight(sheet: OpenSheet, cells: GridCell[]): number {
        let height = 0
        for (let columnIndex = 0; columnIndex < cells.length; columnIndex++) {
            const cell = cells[columnIndex]
            const image = cell.image
            if (image === undefined) continue
            const boxWidth = Math.max(1, spanPixels(sheet.widths, columnIndex, cell.imageColumns ?? 1) - 2 * IMAGE_PADDING)
            const fitted = fitWidth(image.width, image.height, boxWidth)
            height = Math.max(height, (fitted.height + 2 * IMAGE_PADDING) * POINTS_PER_PIXEL)
        }
        return height
    }

    private anchorRowImages(sheet: OpenSheet, cells: GridCell[], rowIndex: number, rowHeightPoints: number): void {
        const drawing = this.drawingOf(sheet)
        const boxHeight = Math.max(1, rowPixels(rowHeightPoints) - 2 * IMAGE_PADDING)
        for (let columnIndex = 0; columnIndex < cells.length; columnIndex++) {
            const cell = cells[columnIndex]
            const image = cell.image
            if (image === undefined) continue
            const boxWidth = Math.max(1, spanPixels(sheet.widths, columnIndex, cell.imageColumns ?? 1) - 2 * IMAGE_PADDING)
            const widthFitted = fitWidth(image.width, image.height, boxWidth)
            const size = fitBox(widthFitted.width, widthFitted.height, boxWidth, boxHeight)
            const textAlign = cell.style?.textAlign
            const vertical = cell.style?.verticalAlign ?? sheet.columnOverrides[columnIndex]?.verticalAlign
            const x = IMAGE_PADDING + alignedOffset(boxWidth - size.width, textAlign === 'left' ? 'start' : textAlign === 'right' ? 'end' : 'middle')
            const y = IMAGE_PADDING + alignedOffset(boxHeight - size.height, vertical === 'top' ? 'start' : vertical === 'bottom' ? 'end' : 'middle')
            drawing.add(cellAnchorXml(drawing.nextShapeId(), drawing.relationshipId(image.media), image.alt, sheet.widths, columnIndex, rowIndex, x, y, size))
        }
    }

    private cellStyleIndex(sheet: OpenSheet, style: CellStyle | undefined, columnIndex: number): number {
        const baseIndex = this.styles.indexOf(style)
        const column = sheet.columnOverrides[columnIndex]
        if (!column) return baseIndex
        return sheet.columnStyle(this.styles, sheet.columnStyleIndexes, columnIndex, column, baseIndex, style)
    }

    private append(xml: string): void {
        const sheet = this.currentSheet()
        sheet.pending += xml
        if (sheet.pending.length >= PENDING_FLUSH_LENGTH) this.flushPending(false)
    }

    private flushPending(final: boolean): void {
        const sheet = this.currentSheet()
        sheet.entry.push(utf8Bytes(sheet.pending), final)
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
