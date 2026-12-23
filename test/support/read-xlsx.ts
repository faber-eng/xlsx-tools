import { unzipSync, strFromU8 } from 'fflate'
import { XmlElement, parseXmlTree } from './xml-tree'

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

function loadXml(files: Record<string, Uint8Array>, path: string): XmlElement | null {
    const file = files[path]
    return file ? parseXmlTree(strFromU8(file)) : null
}

function rgbOf(node: XmlElement | undefined): string | null {
    const rgb = node?.attribute('rgb')
    if (!rgb) return null
    return rgb.length === 8 ? rgb.slice(2).toUpperCase() : rgb.toUpperCase()
}

function items(root: XmlElement, list: string, item: string): XmlElement[] {
    return root.child(list)?.childrenNamed(item) ?? []
}

function readStyles(root: XmlElement | null): CellStyleModel[] {
    if (!root) return []

    const fonts = items(root, 'fonts', 'font').map(font => {
        const size = font.child('sz')?.attribute('val')
        const bold = font.child('b')
        return {
            bold: bold !== undefined && bold.attribute('val') !== '0',
            size: size ? Number(size) : null,
            color: rgbOf(font.child('color'))
        }
    })

    const fills = items(root, 'fills', 'fill').map(fill => {
        const pattern = fill.child('patternFill')
        if (!pattern || pattern.attribute('patternType') === 'none') return null
        return rgbOf(pattern.child('fgColor'))
    })

    const sides = ['left', 'right', 'top', 'bottom'] as const
    const borders = items(root, 'borders', 'border').map(border => {
        const result = {} as CellStyleModel['border']
        for (const side of sides) {
            const edge = border.child(side)
            result[side] = { style: edge?.attribute('style') ?? null, color: rgbOf(edge?.child('color')) }
        }
        return result
    })

    return items(root, 'cellXfs', 'xf').map(xf => {
        const alignment = xf.child('alignment')
        const wrapText = alignment?.attribute('wrapText')
        return {
            font: fonts[Number(xf.attribute('fontId') ?? 0)],
            fill: fills[Number(xf.attribute('fillId') ?? 0)],
            alignment: {
                horizontal: alignment?.attribute('horizontal') ?? null,
                vertical: alignment?.attribute('vertical') ?? null,
                wrapText: wrapText === '1' || wrapText === 'true'
            },
            border: borders[Number(xf.attribute('borderId') ?? 0)]
        }
    })
}

function joinedText(element: XmlElement | undefined): string {
    return element?.descendants('t').map(text => text.text).join('') ?? ''
}

function cellValue(cell: XmlElement, sharedStrings: string[]): string {
    const type = cell.attribute('t')
    if (type === 'inlineStr') return joinedText(cell.child('is'))
    const raw = cell.child('v')?.text ?? ''
    if (type === 's') return sharedStrings[Number(raw)] ?? ''
    return raw
}

export function readXlsx(data: Uint8Array, sheetPath = 'xl/worksheets/sheet1.xml'): SheetModel {
    const files = unzipSync(data)
    const styles = readStyles(loadXml(files, 'xl/styles.xml'))
    const sharedStrings = loadXml(files, 'xl/sharedStrings.xml')?.childrenNamed('si').map(joinedText) ?? []
    const sheet = loadXml(files, sheetPath)
    if (!sheet) throw new Error(`Sheet ${sheetPath} is not in the file`)

    const columnWidths: number[] = []
    for (const column of items(sheet, 'cols', 'col')) {
        const max = Number(column.attribute('max'))
        for (let index = Number(column.attribute('min')); index <= max; index++) columnWidths[index - 1] = Number(column.attribute('width'))
    }

    const rows = items(sheet, 'sheetData', 'row').map(row => {
        const height = row.attribute('ht')
        return {
            index: Number(row.attribute('r')),
            height: height ? Number(height) : null,
            cells: row.childrenNamed('c').map(cell => {
                const styleIndex = cell.attribute('s')
                return {
                    ref: cell.attribute('r') ?? '',
                    value: cellValue(cell, sharedStrings),
                    style: styleIndex === undefined ? null : styles[Number(styleIndex)] ?? null
                }
            })
        }
    })

    const merges = items(sheet, 'mergeCells', 'mergeCell').map(merge => merge.attribute('ref') ?? '')

    return { columnWidths, rows, merges }
}
