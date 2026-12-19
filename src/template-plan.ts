import type { CompiledFormula } from './formula-references'
import type { ZipArchive, StreamRegistry } from './zip-reader'
import type { DateStyleFlags } from './read-styles'

export const MAX_PLACEHOLDER_STRINGS = 16384
export const MAX_TEMPLATE_ROW_CHARS = 1048576
export const MAX_RAW_XF_CHARS = 1048576
export const MAX_TEMPLATE_CELLXFS = 65490
export const MAX_KEY_CHARS = 255
export const MAX_NAME_FORMULA_CHARS = 8192
export const MAX_LISTED_NAMES = 20
export const DEFAULT_MAX_SOURCE_BYTES = 64 * 1024 * 1024
export const DEFAULT_MAX_UNCOMPRESSED_BYTES = 256 * 1024 * 1024

export const PLACEHOLDER_PATTERN = /^\{\{([^{}\u0000-\u001f]{1,255})\}\}$/

export type TemplateCellKind = 'placeholder' | 'formula' | 'constant' | 'empty'

/** A cell of the template row. `column` counts from 1. */
export interface TemplateRowCell {
    column: number
    style: number
    kind: TemplateCellKind
    key?: string
    formula?: CompiledFormula
    arrayCell?: boolean
    /** For a constant: the attributes after `s`, for example ` t="s"`. */
    attributes?: string
    /** For a constant: the XML inside the `<c>` element. */
    body?: string
}

export interface MarkerCell {
    row: number
    column: number
    key: string
    style: number
}

/** The template row of the area, and where it sits in the sheet. */
export interface TemplateAreaPlan {
    sheetIndex: number
    sheetName: string
    sheetPart: string
    /** M: the row of the area, from 1. */
    row: number
    firstColumn: number
    lastColumn: number
    keys: string[]
    kind: 'markers' | 'table' | 'cell'
    tablePart?: string
    /** Every cell of the template row in column order. The area columns have no gap. */
    cells: TemplateRowCell[]
    /** For each key, the indexes in `cells`. */
    keySlots: Map<string, number[]>
    /** The horizontal merges of the template row, as column pairs from 1. */
    merges: { first: number, last: number }[]
    mergeCount: number
    lastRow: number
    rowElementsBelow: number
    rowExists: boolean
    previousRow: number
    hasKeys: boolean
}

export interface RawXf {
    attributes: [string, string][]
    children: string
}

export interface TemplateStylesPlan {
    part: string
    cellXfCount: number
    maxNumberFormatId: number
    hasNumberFormats: boolean
    dates: DateStyleFlags
    rawXf: Map<number, RawXf>
}

export interface TemplateSheetPlan {
    name: string
    index: number
    part: string | undefined
    state: string
}

export interface TemplatePlan {
    archive: ZipArchive
    registry: StreamRegistry
    maxUncompressedBytes: number | undefined
    workbookPart: string
    workbookRelationshipsPart: string
    contentTypesPart: string
    sheets: TemplateSheetPlan[]
    area: TemplateAreaPlan
    styles: TemplateStylesPlan | undefined
    calcChainPart: string | undefined
    templateMainType: boolean
    markerSheets: Map<number, MarkerCell[]>
    markerKeys: Set<string>
    targetTables: string[]
    targetDrawing: string | undefined
    candidateParts: Map<string, 'table' | 'chart' | 'drawing' | 'sheet'>
    otherSheetParts: Map<number, string>
}
