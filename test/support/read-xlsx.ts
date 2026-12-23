import { unzipSync, strFromU8 } from 'fflate'
import { SaxesParser } from 'saxes'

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

class XmlNode {
    readonly children: XmlNode[] = []
    text = ''

    constructor(readonly name: string, private readonly attributes: Record<string, string>) {}

    attr(name: string): string | undefined {
        return this.attributes[name]
    }

    all(...path: string[]): XmlNode[] {
        return path.reduce<XmlNode[]>(
            (nodes, name) => nodes.flatMap(node => node.children.filter(child => child.name === name)),
            [this]
        )
    }

    first(name: string): XmlNode | undefined {
        return this.children.find(child => child.name === name)
    }

    textOf(name: string): string {
        return this.children.map(child => child.name === name ? child.text : child.textOf(name)).join('')
    }
}

function loadXml(files: Record<string, Uint8Array>, path: string): XmlNode | null {
    const file = files[path]
    if (!file) return null

    const document = new XmlNode('', {})
    const open = [document]
    const parser = new SaxesParser()
    parser.on('error', error => { throw error })
    parser.on('opentag', tag => {
        const node = new XmlNode(tag.name, tag.attributes)
        open[open.length - 1].children.push(node)
        open.push(node)
    })
    parser.on('text', text => { open[open.length - 1].text += text })
    parser.on('closetag', () => { open.pop() })
    parser.write(strFromU8(file)).close()
    return document
}

function rgbOf(node: XmlNode | undefined): string | null {
    const rgb = node?.attr('rgb')
    if (!rgb) return null
    return rgb.length === 8 ? rgb.slice(2).toUpperCase() : rgb.toUpperCase()
}

function readStyles(document: XmlNode | null): CellStyleModel[] {
    if (!document) return []

    const fonts = document.all('styleSheet', 'fonts', 'font').map(font => {
        const size = font.first('sz')?.attr('val')
        const bold = font.first('b')
        return {
            bold: bold !== undefined && bold.attr('val') !== '0',
            size: size ? Number(size) : null,
            color: rgbOf(font.first('color'))
        }
    })

    const fills = document.all('styleSheet', 'fills', 'fill').map(fill => {
        const pattern = fill.first('patternFill')
        if (!pattern || pattern.attr('patternType') === 'none') return null
        return rgbOf(pattern.first('fgColor'))
    })

    const sides = ['left', 'right', 'top', 'bottom'] as const
    const borders = document.all('styleSheet', 'borders', 'border').map(border => {
        const result = {} as CellStyleModel['border']
        for (const side of sides) {
            const edge = border.first(side)
            result[side] = { style: edge?.attr('style') ?? null, color: rgbOf(edge?.first('color')) }
        }
        return result
    })

    return document.all('styleSheet', 'cellXfs', 'xf').map(xf => {
        const alignment = xf.first('alignment')
        return {
            font: fonts[Number(xf.attr('fontId') ?? 0)],
            fill: fills[Number(xf.attr('fillId') ?? 0)],
            alignment: {
                horizontal: alignment?.attr('horizontal') ?? null,
                vertical: alignment?.attr('vertical') ?? null,
                wrapText: alignment?.attr('wrapText') === '1' || alignment?.attr('wrapText') === 'true'
            },
            border: borders[Number(xf.attr('borderId') ?? 0)]
        }
    })
}

function readSharedStrings(document: XmlNode | null): string[] {
    return document?.all('sst', 'si').map(item => item.textOf('t')) ?? []
}

function cellValue(cell: XmlNode, sharedStrings: string[]): string {
    const type = cell.attr('t')
    if (type === 'inlineStr') return cell.first('is')?.textOf('t') ?? ''
    const raw = cell.first('v')?.text ?? ''
    if (type === 's') return sharedStrings[Number(raw)] ?? ''
    return raw
}

export function readXlsx(data: Uint8Array, sheetPath = 'xl/worksheets/sheet1.xml'): SheetModel {
    const files = unzipSync(data)
    const styles = readStyles(loadXml(files, 'xl/styles.xml'))
    const sharedStrings = readSharedStrings(loadXml(files, 'xl/sharedStrings.xml'))
    const document = loadXml(files, sheetPath)
    if (!document) throw new Error(`Sheet ${sheetPath} is not in the file`)

    const columnWidths: number[] = []
    for (const col of document.all('worksheet', 'cols', 'col')) {
        const min = Number(col.attr('min'))
        const max = Number(col.attr('max'))
        for (let index = min; index <= max; index++) columnWidths[index - 1] = Number(col.attr('width'))
    }

    const rows = document.all('worksheet', 'sheetData', 'row').map(row => {
        const height = row.attr('ht')
        return {
            index: Number(row.attr('r')),
            height: height ? Number(height) : null,
            cells: row.all('c').map(cell => {
                const styleIndex = cell.attr('s')
                return {
                    ref: cell.attr('r') ?? '',
                    value: cellValue(cell, sharedStrings),
                    style: styleIndex === undefined ? null : styles[Number(styleIndex)] ?? null
                }
            })
        }
    })

    const merges = document.all('worksheet', 'mergeCells', 'mergeCell').map(merge => merge.attr('ref') ?? '')

    return { columnWidths, rows, merges }
}
