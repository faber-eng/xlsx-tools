import { CHART_OPTIONS, OptionNames, SERIES_OPTIONS, unknownOption } from './option-names'

export type ChartErrorCode = 'BAD_RANGE' | 'BAD_SHEET' | 'BAD_OPTION' | 'TOO_MANY_SERIES' | 'TOO_MANY_CHARTS'

/** The error for a chart. `code` tells the cause. Any `ChartError` stops the export. */
export class ChartError extends Error {
    readonly code: ChartErrorCode

    constructor(code: ChartErrorCode, message: string) {
        super(message)
        this.name = 'ChartError'
        this.code = code
    }
}

export type ChartType = 'column' | 'bar' | 'line' | 'pie'
export type ChartGrouping = 'clustered' | 'stacked'
export type ChartLegend = 'right' | 'bottom' | 'top' | 'left' | 'none'

/** The cells of a series: a column letter such as `'B'`, a range of one column or one row such as `'B2:B13'`, or `{ key }` of a `writeObjects` column. */
export type ChartData = string | { key: string }

export interface ChartSeriesOptions {
    /** The values. A column letter uses all data rows of the data sheet. */
    values: ChartData
    /** The series name. The default is the last header cell of the column, when the sheet has header rows. */
    name?: string
    /** A color such as `'#4472C4'`. Not for a pie chart. */
    color?: string
}

/** Options for `addChart`. */
export interface AddChartOptions {
    type: ChartType
    /** `'clustered'` (default) or `'stacked'`. Stacked is for `column` and `bar`. */
    grouping?: ChartGrouping
    /** The cell of the top left corner, for example `H2`. */
    cell: string
    /** The width in CSS pixels, from 1 to 65,535. The default is 480. */
    width?: number
    /** The height in CSS pixels, from 1 to 65,535. The default is 288. */
    height?: number
    /** The distance from the left edge of the cell, in CSS pixels. The default is 0. */
    offsetX?: number
    /** The distance from the top edge of the cell, in CSS pixels. The default is 0. */
    offsetY?: number
    /** The sheet that holds the data. It must be the open sheet or a sheet that is already complete. The default is the open sheet. */
    dataSheet?: string
    /** The category labels, in the same forms as `values`. */
    categories?: ChartData
    /** The series. A pie chart has exactly one. A chart has 255 series at most. */
    series: ChartSeriesOptions[]
    title?: string
    /** The title of the category axis. */
    xAxisTitle?: string
    /** The title of the value axis. */
    yAxisTitle?: string
    /** The default is `'right'`. */
    legend?: ChartLegend
    /** `true` or `'value'` shows the values. `'percent'` shows percentages and is only for `pie`. */
    dataLabels?: boolean | 'value' | 'percent'
    /** The number format of the value axis. A pie chart uses it for the data labels. */
    numberFormat?: string
    /** Major gridlines of the value axis. The default is `true`. */
    gridlines?: boolean
    /** Markers of a `line` chart. The default is `true`. */
    markers?: boolean
}

export interface ColumnReference {
    kind: 'column'
    column: number
}

export interface RangeReference {
    kind: 'range'
    firstColumn: number
    firstRow: number
    lastColumn: number
    lastRow: number
}

export type DataReference = ColumnReference | RangeReference

export interface ResolvedSeries {
    values: DataReference
    name: string | undefined
    color: string | undefined
}

export interface ResolvedChart {
    type: ChartType
    grouping: ChartGrouping
    column: number
    row: number
    width: number
    height: number
    offsetX: number
    offsetY: number
    categories: DataReference | undefined
    series: ResolvedSeries[]
    title: string | undefined
    xAxisTitle: string | undefined
    yAxisTitle: string | undefined
    legend: ChartLegend
    dataLabels: 'none' | 'value' | 'percent'
    numberFormat: string | undefined
    gridlines: boolean
    markers: boolean
}

export const MAX_SERIES = 255
export const MAX_CHARTS_PER_SHEET = 64
export const MAX_CHARTS = 4096
export const DEFAULT_CHART_WIDTH = 480
export const DEFAULT_CHART_HEIGHT = 288
export const MAX_CHART_SIDE = 65535
export const MAX_CHART_TEXT = 255
export const SERIES_PALETTE = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'] as const

const MAX_COLUMNS = 16384
export const EXCEL_MAX_ROWS = 1048576
const MAX_REFERENCE_LENGTH = 40
const COLUMN_ONLY = /^\$?([A-Z]{1,3})$/
const RANGE = /^\$?([A-Z]{1,3})\$?(\d{1,7})(?::\$?([A-Z]{1,3})\$?(\d{1,7}))?$/
const COLOR = /^#?([0-9A-Fa-f]{6})$/
const CELL = /^([A-Za-z]{1,3})([1-9][0-9]{0,6})$/
const TYPES: readonly string[] = ['column', 'bar', 'line', 'pie']
const GROUPINGS: readonly string[] = ['clustered', 'stacked']
const LEGENDS: readonly string[] = ['right', 'bottom', 'top', 'left', 'none']

export function columnNumber(letters: string): number {
    let column = 0
    for (let index = 0; index < letters.length; index++) column = column * 26 + letters.charCodeAt(index) - 64
    return column - 1
}

function badOption(message: string): ChartError {
    return new ChartError('BAD_OPTION', message)
}

function assertChartNames(options: object, names: OptionNames, owner: string): void {
    const problem = unknownOption(options, names, owner)
    if (problem !== undefined) throw badOption(problem)
}

function parseReference(text: string, where: string): DataReference {
    if (text.length > MAX_REFERENCE_LENGTH) throw new ChartError('BAD_RANGE', `${where}: the range is too long`)
    const columnMatch = COLUMN_ONLY.exec(text)
    if (columnMatch !== null) {
        const column = columnNumber(columnMatch[1])
        if (column >= MAX_COLUMNS) throw new ChartError('BAD_RANGE', `${where}: the column "${text}" is past XFD`)
        return { kind: 'column', column }
    }
    const match = RANGE.exec(text)
    if (match === null) {
        throw new ChartError('BAD_RANGE', `${where}: "${text}" is not a column such as B or a range such as B2:B13 (capital letters, no sheet name)`)
    }
    const firstColumn = columnNumber(match[1])
    const firstRow = parseInt(match[2], 10)
    const lastColumn = match[3] === undefined ? firstColumn : columnNumber(match[3])
    const lastRow = match[4] === undefined ? firstRow : parseInt(match[4], 10)
    if (Math.max(firstColumn, lastColumn) >= MAX_COLUMNS || Math.min(firstRow, lastRow) < 1 || Math.max(firstRow, lastRow) > EXCEL_MAX_ROWS) {
        throw new ChartError('BAD_RANGE', `${where}: "${text}" is outside the sheet. The last cell is XFD${EXCEL_MAX_ROWS}.`)
    }
    if (firstColumn !== lastColumn && firstRow !== lastRow) {
        throw new ChartError('BAD_RANGE', `${where}: "${text}" has more than one column and more than one row. A series is one column or one row.`)
    }
    return {
        kind: 'range',
        firstColumn: Math.min(firstColumn, lastColumn),
        firstRow: Math.min(firstRow, lastRow) - 1,
        lastColumn: Math.max(firstColumn, lastColumn),
        lastRow: Math.max(firstRow, lastRow) - 1
    }
}

function resolveData(data: unknown, keyColumn: (key: string) => number | undefined, where: string): DataReference {
    if (typeof data === 'string') return parseReference(data, where)
    if (typeof data === 'object' && data !== null && typeof (data as { key?: unknown }).key === 'string') {
        const key = (data as { key: string }).key
        const column = keyColumn(key)
        if (column === undefined) {
            throw new ChartError('BAD_RANGE', `${where}: the key "${key.length > 64 ? key.slice(0, 64) + '...' : key}" is not a column of writeObjects on the data sheet. Call writeObjects before addChart.`)
        }
        return { kind: 'column', column }
    }
    throw new ChartError('BAD_RANGE', `${where}: use a column letter, a range or { key }`)
}

function text(value: unknown, name: string): string | undefined {
    if (value === undefined) return undefined
    if (typeof value !== 'string') throw badOption(`${name} must be a string`)
    if (value.length > MAX_CHART_TEXT) throw badOption(`${name} has more than ${MAX_CHART_TEXT} characters`)
    return value === '' ? undefined : value
}

function whole(value: unknown, name: string, minimum: number, fallback: number): number {
    if (value === undefined) return fallback
    if (typeof value !== 'number' || !Number.isInteger(value) || value < minimum || value > MAX_CHART_SIDE) {
        throw badOption(`${name} must be a whole number from ${minimum} to ${MAX_CHART_SIDE}`)
    }
    return value
}

function flag(value: unknown, name: string, fallback: boolean): boolean {
    if (value === undefined) return fallback
    if (typeof value !== 'boolean') throw badOption(`${name} must be true or false`)
    return value
}

function choice(value: unknown, name: string, allowed: readonly string[], fallback: string): string {
    if (value === undefined) return fallback
    if (typeof value !== 'string' || !allowed.includes(value)) throw badOption(`${name} must be one of: ${allowed.join(', ')}`)
    return value
}

function resolveColor(value: unknown, index: number, pie: boolean): string | undefined {
    if (value !== undefined) {
        if (pie) throw badOption('A pie chart has no series color')
        const match = typeof value === 'string' ? COLOR.exec(value) : null
        if (match === null) throw badOption('color must look like #4472C4')
        return match[1].toUpperCase()
    }
    return pie ? undefined : SERIES_PALETTE[index % SERIES_PALETTE.length]
}

function resolveLabels(value: unknown, type: ChartType): 'none' | 'value' | 'percent' {
    if (value === undefined || value === false) return 'none'
    if (value === true || value === 'value') return 'value'
    if (value === 'percent') {
        if (type !== 'pie') throw badOption('dataLabels "percent" is only for a pie chart')
        return 'percent'
    }
    throw badOption('dataLabels must be true, false, "value" or "percent"')
}

export function parseChartCell(reference: unknown): { column: number, row: number } {
    const match = typeof reference === 'string' ? CELL.exec(reference) : null
    if (match === null) throw badOption(`The chart cell "${String(reference)}" is not a cell reference such as A1`)
    const column = columnNumber(match[1].toUpperCase())
    const row = parseInt(match[2], 10)
    if (column >= MAX_COLUMNS || row > EXCEL_MAX_ROWS) throw badOption(`The chart cell "${reference}" is outside the sheet. The last cell is XFD${EXCEL_MAX_ROWS}.`)
    return { column, row: row - 1 }
}

/** Checks every option and turns the references into numbers. Nothing from the caller goes into the XML as it is. */
export function resolveChart(options: AddChartOptions, keyColumn: (key: string) => number | undefined): ResolvedChart {
    if (typeof options !== 'object' || options === null) throw badOption('addChart needs an options object')
    assertChartNames(options, CHART_OPTIONS, 'addChart')
    const type = choice(options.type, 'type', TYPES, 'column') as ChartType
    if (options.type === undefined) throw badOption(`type must be one of: ${TYPES.join(', ')}`)
    const grouping = choice(options.grouping, 'grouping', GROUPINGS, 'clustered') as ChartGrouping
    if (grouping === 'stacked' && type !== 'column' && type !== 'bar') throw badOption('grouping "stacked" is only for column and bar charts')
    const position = parseChartCell(options.cell)
    const series = options.series
    if (!Array.isArray(series) || series.length === 0) throw badOption('series needs at least one series')
    if (series.length > MAX_SERIES) throw new ChartError('TOO_MANY_SERIES', `A chart has ${MAX_SERIES} series at most. This chart has ${series.length}.`)
    if (type === 'pie' && series.length !== 1) throw new ChartError('TOO_MANY_SERIES', `A pie chart has exactly one series. This chart has ${series.length}.`)
    const resolved: ResolvedSeries[] = new Array(series.length)
    for (let index = 0; index < series.length; index++) {
        const item = series[index]
        if (typeof item !== 'object' || item === null) throw badOption(`series ${index + 1} must be an object`)
        assertChartNames(item, SERIES_OPTIONS, `series ${index + 1}`)
        resolved[index] = {
            values: resolveData(item.values, keyColumn, `series ${index + 1}`),
            name: text(item.name, `series ${index + 1} name`),
            color: resolveColor(item.color, index, type === 'pie')
        }
    }
    const numberFormat = text(options.numberFormat, 'numberFormat')
    return {
        type,
        grouping,
        column: position.column,
        row: position.row,
        width: whole(options.width, 'width', 1, DEFAULT_CHART_WIDTH),
        height: whole(options.height, 'height', 1, DEFAULT_CHART_HEIGHT),
        offsetX: whole(options.offsetX, 'offsetX', 0, 0),
        offsetY: whole(options.offsetY, 'offsetY', 0, 0),
        categories: options.categories === undefined ? undefined : resolveData(options.categories, keyColumn, 'categories'),
        series: resolved,
        title: text(options.title, 'title'),
        xAxisTitle: text(options.xAxisTitle, 'xAxisTitle'),
        yAxisTitle: text(options.yAxisTitle, 'yAxisTitle'),
        legend: choice(options.legend, 'legend', LEGENDS, 'right') as ChartLegend,
        dataLabels: resolveLabels(options.dataLabels, type),
        numberFormat,
        gridlines: flag(options.gridlines, 'gridlines', true),
        markers: flag(options.markers, 'markers', true)
    }
}
