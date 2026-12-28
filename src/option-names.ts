import type { HtmlConvertOptions, StreamOptions } from '../index'
import type { AddChartOptions, ChartSeriesOptions } from './chart-types'
import type { CsvToXlsxOptions } from './csv-to-xlsx'
import type { CsvWriterOptions } from './csv-writer'
import type { CellImage, ImageOptions } from './image-types'
import type { JsonToXlsxOptions } from './json-to-xlsx'
import type { ToArrayOptions } from './read-stream'
import type { OpenTemplateOptions, TemplateAreaOption } from './template-open'
import type { TemplateWriterOptions } from './template-writer'
import type { XlsToXlsxOptions } from './xls-to-xlsx'
import type { FormulaReadOptions, OpenWorkbookOptions, ReadObjectsOptions, ReadOptions, ReadRowsOptions } from './xlsx-reader'
import type { XlsxToCsvOptions, XlsxToJsonOptions } from './xlsx-to-text'
import type { AddImageOptions, AddSheetOptions, ColumnOptions, ObjectColumn, SheetLayout, XlsxWriterOptions } from './xlsx-writer'

type Names<T> = { readonly [Name in keyof Required<T>]: true }
export type OptionNames = Readonly<Record<string, true>>

/** The compiler refuses a list that misses a name of the type, or that has a name that is not in the type. */
function namesOf<T>(): <N extends Names<T>>(names: N & { readonly [Name in Exclude<keyof N, keyof T>]: never }) => N {
    return names => names
}

function without<N extends OptionNames, K extends keyof N & string>(names: N, ...removed: K[]): Omit<N, K> {
    const kept: Record<string, true> = { ...names }
    for (const name of removed) delete kept[name]
    return kept as Omit<N, K>
}

const LAYOUT = namesOf<SheetLayout>()({
    columnWidths: true, columns: true, freezeRows: true, autoFilter: true, maxRowHeight: true, autoWidth: true, maxColumnWidth: true, protection: true,
    conditionalFormats: true
})
const IMAGE_LIMITS = namesOf<ImageOptions>()({
    tempDir: true, maxImageBytes: true, maxImages: true, maxImageFiles: true, maxImageTotalBytes: true, onImageError: true, resolveImage: true
})
const READ = namesOf<ReadOptions>()({ dates: true, dateTimeZone: true, blankRows: true, types: true, maxSharedStringBytes: true })

export const WRITER_OPTIONS = namesOf<XlsxWriterOptions>()({
    sheetName: true, sheetState: true, ...LAYOUT, detectNumbers: true, dateTimeZone: true, password: true, richText: true, widthSampleRows: true,
    expectedRows: true, maxRows: true, maxHtmlCells: true, logger: true, backgroundCompression: true, ...IMAGE_LIMITS
})
export const SHEET_OPTIONS = namesOf<AddSheetOptions>()({ ...LAYOUT, state: true, position: true, expectedRows: true })
export const COLUMN_OPTIONS = namesOf<ColumnOptions>()({ width: true, wrap: true, verticalAlign: true, locked: true })
export const OBJECT_COLUMN = namesOf<ObjectColumn>()({
    key: true, header: true, type: true, format: true, style: true, list: true, listFormula: true, listLastRow: true
})
export const ADD_IMAGE_OPTIONS = namesOf<AddImageOptions>()({ cell: true, width: true, height: true, offsetX: true, offsetY: true, alt: true })
export const IMAGE_VALUE_OPTIONS = namesOf<Omit<CellImage, 'source'>>()({ width: true, height: true, alt: true })
export const CHART_OPTIONS = namesOf<AddChartOptions>()({
    type: true, grouping: true, cell: true, width: true, height: true, offsetX: true, offsetY: true, dataSheet: true, categories: true, series: true,
    title: true, xAxisTitle: true, yAxisTitle: true, legend: true, dataLabels: true, numberFormat: true, gridlines: true, markers: true
})
export const SERIES_OPTIONS = namesOf<ChartSeriesOptions>()({ values: true, name: true, color: true })
export const CSV_WRITER_OPTIONS = namesOf<CsvWriterOptions>()({ delimiter: true, bom: true, escapeFormulas: true, lineEnding: true, dateTimeZone: true })

export const OPEN_OPTIONS = namesOf<OpenWorkbookOptions>()({
    password: true, maxUncompressedBytes: true, maxSourceBytes: true, maxTextChars: true, maxCells: true, encoding: true
})
export const SHEET_ROWS_OPTIONS = namesOf<ReadOptions & FormulaReadOptions>()({ ...READ, formulas: true })
export const SHEET_OBJECTS_OPTIONS = namesOf<ReadOptions & FormulaReadOptions & { headerRow?: number }>()({ ...SHEET_ROWS_OPTIONS, headerRow: true })
export const READ_ROWS_OPTIONS = namesOf<ReadRowsOptions & FormulaReadOptions>()({ sheet: true, ...SHEET_ROWS_OPTIONS, ...OPEN_OPTIONS })
export const READ_OBJECTS_OPTIONS = namesOf<ReadObjectsOptions & FormulaReadOptions>()({ ...READ_ROWS_OPTIONS, headerRow: true })
export const TO_ARRAY_OPTIONS = namesOf<ToArrayOptions>()({ maxRows: true })

const CONVERTED = without(WRITER_OPTIONS, 'detectNumbers', 'sheetState', 'maxHtmlCells', 'richText')
export const CSV_TO_XLSX_OPTIONS = namesOf<CsvToXlsxOptions>()({
    delimiter: true, encoding: true, header: true, types: true, sheetOverflow: true, skipEmptyLines: true, maxCells: true, ...CONVERTED
})
export const JSON_TO_XLSX_OPTIONS = namesOf<JsonToXlsxOptions>()({
    format: true, objectColumns: true, extraKeys: true, types: true, maxRecordBytes: true, sheetOverflow: true, maxCells: true, ...CONVERTED
})
export const XLS_TO_XLSX_OPTIONS = namesOf<XlsToXlsxOptions>()({
    sourcePassword: true, outputPassword: true, sheet: true, header: true, sheetOverflow: true, ...without(READ, 'blankRows'), ...without(OPEN_OPTIONS, 'password'),
    ...without(CONVERTED, 'password')
})
export const XLSX_TO_CSV_OPTIONS = namesOf<XlsxToCsvOptions>()({
    sheet: true, delimiter: true, eol: true, bom: true, escapeFormulas: true, ...READ, ...OPEN_OPTIONS, maxOutputBytes: true
})
export const XLSX_TO_JSON_OPTIONS = namesOf<XlsxToJsonOptions>()({
    sheet: true, format: true, rows: true, headerRow: true, ...READ, ...OPEN_OPTIONS, maxOutputBytes: true
})

export const HTML_OPTIONS = namesOf<HtmlConvertOptions>()({
    detectNumbers: true, dateTimeZone: true, autoWidth: true, maxColumnWidth: true, backgroundCompression: true, richText: true, maxHtmlCells: true, password: true
})
export const HTML_STREAM_OPTIONS = namesOf<StreamOptions>()({
    ...HTML_OPTIONS, chunkSize: true, onChunk: true, onComplete: true, onError: true, logger: true
})

export const TEMPLATE_OPTIONS = namesOf<OpenTemplateOptions>()({
    maxSourceBytes: true, maxUncompressedBytes: true, sheet: true, area: true, allowActiveContent: true, password: true
})
export const TEMPLATE_AREA_OPTIONS = namesOf<TemplateAreaOption>()({ table: true, sheet: true, cell: true })
export const TEMPLATE_WRITER_OPTIONS = namesOf<TemplateWriterOptions>()({
    values: true, detectNumbers: true, dateTimeZone: true, backgroundCompression: true, maxRows: true, maxHtmlCells: true, richText: true, logger: true, password: true
})

/** The message for the first own name of `options` that is not in `names`. A name with the value `undefined` is not an error. */
export function unknownOption(options: object | null | undefined, names: OptionNames, owner: string): string | undefined {
    if (options === null || options === undefined) return undefined
    for (const name of Object.keys(options)) {
        if (Object.prototype.hasOwnProperty.call(names, name) || (options as Record<string, unknown>)[name] === undefined) continue
        return `${owner} has no option "${name.slice(0, 64)}". It has ${Object.keys(names).map(known => `"${known}"`).join(', ')}.`
    }
    return undefined
}

export function assertOptions(options: object | null | undefined, names: OptionNames, owner: string): void {
    const problem = unknownOption(options, names, owner)
    if (problem !== undefined) throw new TypeError(problem)
}

function assertEach(items: unknown, names: OptionNames, owner: string): void {
    if (!Array.isArray(items)) return
    for (let index = 0; index < items.length; index++) {
        const item: unknown = items[index]
        if (typeof item === 'object') assertOptions(item, names, `Column ${index + 1} of ${owner}`)
    }
}

/** Checks the names of the options and of each entry of `columns`. */
export function assertLayoutOptions(options: object | null | undefined, names: OptionNames, owner: string): void {
    assertOptions(options, names, owner)
    assertEach((options as SheetLayout | null | undefined)?.columns, COLUMN_OPTIONS, owner)
}

export function assertObjectColumns(columns: unknown, owner: string): void {
    assertEach(columns, OBJECT_COLUMN, owner)
}
