import * as cheerio from 'cheerio'
import { unzipSync, strFromU8 } from 'fflate'

export interface CellStyleModel {
    font: { bold: boolean, size: number | null, color: string | null }
    fill: string | null
    alignment: { horizontal: string | null, vertical: string | null, wrapText: boolean }
    border: Record<'left' | 'right' | 'top' | 'bottom', { style: string | null, color: string | null }>
}

export interface CellModel {
    ref: string
    value: string
    style: CellStyleModel | null
}

export interface SheetModel {
    columnWidths: number[]
    rows: { index: number, height: number | null, cells: CellModel[] }[]
    merges: string[]
}

type XmlNode = ReturnType<cheerio.CheerioAPI>

function loadXml(files: Record<string, Uint8Array>, path: string): cheerio.CheerioAPI | null {
    const file = files[path]
    return file ? cheerio.load(strFromU8(file), { xml: true }) : null
}

function rgbOf(node: XmlNode): string | null {
    const rgb = node.attr('rgb')
    if (!rgb) return null
    return rgb.length === 8 ? rgb.slice(2).toUpperCase() : rgb.toUpperCase()
}

function readStyles($: cheerio.CheerioAPI | null): CellStyleModel[] {
    if (!$) return []

    const fonts = $('fonts > font').toArray().map(font => {
        const $font = $(font)
        const size = $font.children('sz').attr('val')
        const bold = $font.children('b')
        return {
            bold: bold.length > 0 && bold.attr('val') !== '0',
            size: size ? Number(size) : null,
            color: rgbOf($font.children('color'))
        }
    })

    const fills = $('fills > fill').toArray().map(fill => {
        const pattern = $(fill).children('patternFill')
        if (!pattern.length || pattern.attr('patternType') === 'none') return null
        return rgbOf(pattern.children('fgColor'))
    })

    const sides = ['left', 'right', 'top', 'bottom'] as const
    const borders = $('borders > border').toArray().map(border => {
        const result = {} as CellStyleModel['border']
        for (const side of sides) {
            const edge = $(border).children(side)
            result[side] = { style: edge.attr('style') ?? null, color: rgbOf(edge.children('color')) }
        }
        return result
    })

    return $('cellXfs > xf').toArray().map(xf => {
        const $xf = $(xf)
        const alignment = $xf.children('alignment')
        return {
            font: fonts[Number($xf.attr('fontId') ?? 0)],
            fill: fills[Number($xf.attr('fillId') ?? 0)],
            alignment: {
                horizontal: alignment.attr('horizontal') ?? null,
                vertical: alignment.attr('vertical') ?? null,
                wrapText: alignment.attr('wrapText') === '1' || alignment.attr('wrapText') === 'true'
            },
            border: borders[Number($xf.attr('borderId') ?? 0)]
        }
    })
}

function readSharedStrings($: cheerio.CheerioAPI | null): string[] {
    if (!$) return []
    return $('sst > si').toArray().map(si => $(si).find('t').toArray().map(t => $(t).text()).join(''))
}

function cellValue($: cheerio.CheerioAPI, cell: XmlNode, sharedStrings: string[]): string {
    const type = cell.attr('t')
    if (type === 'inlineStr') return cell.find('is t').toArray().map(t => $(t).text()).join('')
    const raw = cell.children('v').text()
    if (type === 's') return sharedStrings[Number(raw)] ?? ''
    return raw
}

export function readXlsx(data: Uint8Array, sheetPath = 'xl/worksheets/sheet1.xml'): SheetModel {
    const files = unzipSync(data)
    const styles = readStyles(loadXml(files, 'xl/styles.xml'))
    const sharedStrings = readSharedStrings(loadXml(files, 'xl/sharedStrings.xml'))
    const $ = loadXml(files, sheetPath)
    if (!$) throw new Error(`Sheet ${sheetPath} is not in the file`)

    const columnWidths: number[] = []
    $('cols > col').each((_, col) => {
        const $col = $(col)
        const min = Number($col.attr('min'))
        const max = Number($col.attr('max'))
        for (let index = min; index <= max; index++) columnWidths[index - 1] = Number($col.attr('width'))
    })

    const rows = $('sheetData > row').toArray().map(row => {
        const $row = $(row)
        const height = $row.attr('ht')
        return {
            index: Number($row.attr('r')),
            height: height ? Number(height) : null,
            cells: $row.children('c').toArray().map(cell => {
                const $cell = $(cell)
                const styleIndex = $cell.attr('s')
                return {
                    ref: $cell.attr('r') ?? '',
                    value: cellValue($, $cell, sharedStrings),
                    style: styleIndex === undefined ? null : styles[Number(styleIndex)] ?? null
                }
            })
        }
    })

    const merges = $('mergeCells > mergeCell').toArray().map(merge => $(merge).attr('ref') ?? '')

    return { columnWidths, rows, merges }
}
