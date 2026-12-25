import type { CompiledFormula } from './formula-references'
import type { ZipArchive, StreamRegistry } from './zip-reader'
import type { DateStyleFlags } from './read-styles'
import type { RunFont } from './rich-text'

export const MAX_PLACEHOLDER_STRINGS = 16384
export const MAX_TEMPLATE_ROW_CHARS = 1048576
export const MAX_RAW_XF_CHARS = 1048576
export const MAX_TEMPLATE_CELLXFS = 65490
export const MAX_KEY_CHARS = 255
export const MAX_NAME_FORMULA_CHARS = 8192
export const MAX_LISTED_NAMES = 20
export const DEFAULT_MAX_SOURCE_BYTES = 64 * 1024 * 1024
export const DEFAULT_MAX_UNCOMPRESSED_BYTES = 256 * 1024 * 1024

/** The ends of a key cannot be white space or an invisible character. The first dot splits the area name from the key, so no invisible character can be next to it. The list is fixed, because the Unicode tables of Node.js and Go can differ. */
export const PLACEHOLDER_PATTERN = /^\{\{(?![\s\u00ad\u061c\u180e\u200b-\u200f\u202a-\u202e\u2060-\u206f])(?![^.]{0,255}(?:[\u00ad\u061c\u180e\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]\.|\.[\u00ad\u061c\u180e\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]))([^{}\u0000-\u001f]{1,255})(?<![\s\u00ad\u061c\u180e\u200b-\u200f\u202a-\u202e\u2060-\u206f])\}\}$/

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
    sheetIndex: number
    row: number
    column: number
    key: string
    style: number
}

export const DEFAULT_AREA_NAME = 'default'

/** An area as the rules pick it, before the template row is read. `name` is `default` for a plain `{{key}}` row. */
export interface AreaChoice {
    name: string
    sheetIndex: number
    row: number
    kind: 'markers' | 'table' | 'cell'
    tablePart?: string
    firstColumn?: number
    lastColumn?: number
    tableColumns?: string[]
}
export const MAX_AREAS = 64

/** The template row of one area, and where it sits in the sheet. */
export interface TemplateAreaPlan {
    name: string
    sheetIndex: number
    sheetName: string
    sheetPart: string
    /** M: the row of the area in the template, from 1. */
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
    rowsBelow: number
    sharedMasters: SharedMasterCell[]
    rowExists: boolean
    previousRow: number
    hasKeys: boolean
}

/** A shared formula that starts in an area row: the index, the column, the text of the master and its range. */
export interface SharedMasterCell {
    index: number
    column: number
    text: string
    ref: string | undefined
}

/** The facts about one sheet that has areas. */
export interface AreaSheetPlan {
    sheetIndex: number
    name: string
    part: string
    /** Indexes in `TemplatePlan.areas`, in row order. */
    areas: number[]
    lastRow: number
    mergeCount: number
    /** The first rows of the merges and of the validations that start below every row of the template. Only these can leave the sheet when rows move down. */
    farMerges: number[]
    farValidations: number[]
    hyperlinkCount: number
    hyperlinkRanges: number[] | undefined
    tables: string[]
    drawing: string | undefined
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
    fonts: RunFont[]
}

export interface TemplateSheetPlan {
    /** As `workbook.xml` has it, which is how the formulas of the file name the sheet. */
    name: string
    /** As Excel shows it. */
    shownName: string
    index: number
    part: string | undefined
    state: string
}

/** What the pre-pass finds without the values: the package, the sheets and every `{{key}}` cell. */
export interface TemplateBase {
    archive: ZipArchive
    registry: StreamRegistry
    maxUncompressedBytes: number | undefined
    workbookPart: string
    workbookRelationshipsPart: string
    contentTypesPart: string
    sheets: TemplateSheetPlan[]
    stylesPart: string | undefined
    calcChainPart: string | undefined
    templateMainType: boolean
    contentTypeOverrides: Map<string, string>
    placeholders: ReadonlyMap<number, string>
    markers: MarkerCell[]
    crossSheet: Set<number>
    /** The sheets that have a formula cell. The writer rewrites them on every fill, to drop the cached results. */
    formulaSheets: Set<number>
    /** The first number for a hidden name that no defined name of the template uses. */
    firstHiddenName: number
    /** The sheet that the option `sheet` names. Only this sheet can hold an area. */
    onlySheet: number | undefined
    explicit: AreaChoice | undefined
}

export interface TemplatePlan extends TemplateBase {
    areas: TemplateAreaPlan[]
    areaSheets: AreaSheetPlan[]
    styles: TemplateStylesPlan | undefined
    /** The `{{key}}` cells that are not in an area, by sheet. */
    markerSheets: Map<number, MarkerCell[]>
    markerKeys: Set<string>
    candidateParts: Map<string, 'table' | 'chart' | 'drawing' | 'sheet'>
    /** The sheet that owns a table or a drawing part, by lower case part name. */
    partOwners: Map<string, number>
    otherSheetParts: Map<number, string>
}
