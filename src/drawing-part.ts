import { Cipher } from 'crypto'
import * as fs from 'fs'
import * as path from 'path'
import { utf8Bytes } from './zip-writer'
import { MAX_IMAGE_SIDE, capAltText } from './image-types'
import { SpoolCipher } from './spool-cipher'
import { escapeXml } from './xml'

export const EMU_PER_PIXEL = 9525
export const IMAGE_PADDING = 2
export const POINTS_PER_PIXEL = 0.75
const DEFAULT_COLUMN_PIXELS = 64
const TWIPS_PER_PIXEL = 15
const BUFFER_LENGTH = 64 * 1024
const LAST_COLUMN = 16383
const LAST_ROW = 1048575

const xmlDeclaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const relationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const drawingHeader = xmlDeclaration
    + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
    + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    + ` xmlns:r="${relationshipNamespace}">`
const drawingFooter = '</xdr:wsDr>'
const chartNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/chart'

export interface DrawingRelationship {
    kind: 'image' | 'chart'
    target: number
}

export interface PixelSize {
    width: number
    height: number
}

export function columnPixels(width: number | undefined): number {
    if (width === undefined) return DEFAULT_COLUMN_PIXELS
    return Math.floor((Math.round(width * 256) + 18) * 7 / 256)
}

export function spanPixels(widths: readonly (number | undefined)[], firstColumn: number, count: number): number {
    let total = 0
    for (let offset = 0; offset < count; offset++) total += columnPixels(widths[firstColumn + offset])
    return total
}

export function rowPixels(heightPoints: number): number {
    return Math.floor(Math.round(heightPoints * 20) / TWIPS_PER_PIXEL)
}

function clampSide(side: number): number {
    return side > MAX_IMAGE_SIDE ? MAX_IMAGE_SIDE : side
}

export function requestedSize(naturalWidth: number, naturalHeight: number, width: number | undefined, height: number | undefined): PixelSize {
    let resultWidth = naturalWidth
    let resultHeight = naturalHeight
    if (width !== undefined && height !== undefined) {
        resultWidth = width
        resultHeight = height
    } else if (width !== undefined) {
        resultWidth = width
        resultHeight = Math.max(1, Math.floor(naturalHeight * width / naturalWidth))
    } else if (height !== undefined) {
        resultWidth = Math.max(1, Math.floor(naturalWidth * height / naturalHeight))
        resultHeight = height
    }
    return { width: clampSide(resultWidth), height: clampSide(resultHeight) }
}

export function fitWidth(width: number, height: number, boxWidth: number): PixelSize {
    if (width <= boxWidth) return { width, height }
    return { width: boxWidth, height: Math.max(1, Math.floor(height * boxWidth / width)) }
}

export function fitBox(width: number, height: number, boxWidth: number, boxHeight: number): PixelSize {
    if (width <= boxWidth && height <= boxHeight) return { width, height }
    if (width * boxHeight > height * boxWidth) return { width: boxWidth, height: Math.max(1, Math.floor(height * boxWidth / width)) }
    return { width: Math.max(1, Math.floor(width * boxHeight / height)), height: boxHeight }
}

export function alignedOffset(space: number, align: 'start' | 'middle' | 'end'): number {
    if (align === 'start') return 0
    return align === 'end' ? space : Math.floor(space / 2)
}

interface Position {
    column: number
    columnOffset: number
}

function locateColumn(widths: readonly (number | undefined)[], firstColumn: number, offset: number): Position {
    let column = firstColumn
    let remaining = offset
    let pixels = columnPixels(widths[column])
    while (remaining >= pixels && column < LAST_COLUMN) {
        remaining -= pixels
        column++
        pixels = columnPixels(widths[column])
    }
    if (remaining >= pixels) remaining = Math.max(0, pixels - 1)
    return { column, columnOffset: remaining }
}

function point(tag: string, column: number, columnOffsetPixels: number, row: number, rowOffsetPixels: number): string {
    return `<xdr:${tag}><xdr:col>${column}</xdr:col><xdr:colOff>${columnOffsetPixels * EMU_PER_PIXEL}</xdr:colOff>`
        + `<xdr:row>${row}</xdr:row><xdr:rowOff>${rowOffsetPixels * EMU_PER_PIXEL}</xdr:rowOff></xdr:${tag}>`
}

function pictureXml(id: number, relationshipId: number, alt: string | undefined, width: number, height: number): string {
    const description = alt === undefined || alt === '' ? '' : ` descr="${escapeXml(capAltText(alt))}"`
    return `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Picture ${id - 1}"${description}/>`
        + '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
        + `<xdr:blipFill><a:blip r:embed="rId${relationshipId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>`
        + `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${width * EMU_PER_PIXEL}" cy="${height * EMU_PER_PIXEL}"/></a:xfrm>`
        + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
}

/** The `<xdr:twoCellAnchor>` for a picture inside one row. `x` and `y` are pixels from the top left corner of the cell. */
export function cellAnchorXml(
    id: number,
    relationshipId: number,
    alt: string | undefined,
    widths: readonly (number | undefined)[],
    column: number,
    row: number,
    x: number,
    y: number,
    size: PixelSize
): string {
    const from = locateColumn(widths, column, x)
    const to = locateColumn(widths, column, x + size.width)
    return '<xdr:twoCellAnchor editAs="twoCell">'
        + point('from', from.column, from.columnOffset, row, y)
        + point('to', to.column, to.columnOffset, row, y + size.height)
        + pictureXml(id, relationshipId, alt, size.width, size.height)
        + '<xdr:clientData/></xdr:twoCellAnchor>'
}

function oneCellAnchor(column: number, row: number, offsetX: number, offsetY: number, size: PixelSize, shape: string): string {
    return '<xdr:oneCellAnchor>'
        + point('from', Math.min(column, LAST_COLUMN), offsetX, Math.min(row, LAST_ROW), offsetY)
        + `<xdr:ext cx="${size.width * EMU_PER_PIXEL}" cy="${size.height * EMU_PER_PIXEL}"/>`
        + shape
        + '<xdr:clientData/></xdr:oneCellAnchor>'
}

/** The `<xdr:oneCellAnchor>` for a picture with a fixed size. The offsets are in pixels. */
export function fixedAnchorXml(
    id: number,
    relationshipId: number,
    alt: string | undefined,
    column: number,
    row: number,
    offsetX: number,
    offsetY: number,
    size: PixelSize
): string {
    return oneCellAnchor(column, row, offsetX, offsetY, size, pictureXml(id, relationshipId, alt, size.width, size.height))
}

/** The `<xdr:oneCellAnchor>` for a chart with a fixed size. The offsets are in pixels. */
export function chartAnchorXml(id: number, relationshipId: number, column: number, row: number, offsetX: number, offsetY: number, size: PixelSize): string {
    const shape = `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart ${id - 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`
        + `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="${size.width * EMU_PER_PIXEL}" cy="${size.height * EMU_PER_PIXEL}"/></xdr:xfrm>`
        + `<a:graphic><a:graphicData uri="${chartNamespace}"><c:chart xmlns:c="${chartNamespace}" r:id="rId${relationshipId}"/></a:graphicData></a:graphic></xdr:graphicFrame>`
    return oneCellAnchor(column, row, offsetX, offsetY, size, shape)
}

/** The anchors of one sheet. They go to a temporary file through a buffer of 64 KiB. A small drawing never touches the disk. */
export class DrawingSheet {
    shapeCount = 0
    readonly relationships: DrawingRelationship[] = []
    private readonly imageIds = new Map<number, number>()
    private pending = ''
    private descriptor: number | undefined
    private file: string | undefined
    private readonly start: Buffer | undefined
    private encryption: Cipher | undefined

    /** With `cipher`, the temporary file holds encrypted bytes. */
    constructor(private readonly directory: () => string, private readonly name: string, private readonly cipher?: SpoolCipher) {
        this.start = cipher?.newStart()
    }

    nextShapeId(): number {
        this.shapeCount++
        return this.shapeCount + 1
    }

    relationshipId(media: number): number {
        let id = this.imageIds.get(media)
        if (id === undefined) {
            this.relationships.push({ kind: 'image', target: media })
            id = this.relationships.length
            this.imageIds.set(media, id)
        }
        return id
    }

    chartRelationshipId(chart: number): number {
        this.relationships.push({ kind: 'chart', target: chart })
        return this.relationships.length
    }

    add(xml: string): void {
        this.pending += xml
        if (this.pending.length >= BUFFER_LENGTH) this.flush()
    }

    *pieces(): Generator<Uint8Array> {
        if (this.descriptor === undefined) {
            yield utf8Bytes(drawingHeader + this.pending + drawingFooter)
            return
        }
        this.flush()
        yield utf8Bytes(drawingHeader)
        const block = Buffer.allocUnsafe(BUFFER_LENGTH)
        const decryption = this.cipher?.cipherAt(this.start as Buffer, 0)
        let position = 0
        for (;;) {
            const read = fs.readSync(this.descriptor, block, 0, BUFFER_LENGTH, position)
            if (read === 0) break
            const piece = block.subarray(0, read)
            yield decryption === undefined ? piece : decryption.update(piece)
            position += read
        }
        yield utf8Bytes(drawingFooter)
    }

    close(): void {
        if (this.descriptor !== undefined) {
            try {
                fs.closeSync(this.descriptor)
            } catch {}
            this.descriptor = undefined
        }
        if (this.file !== undefined) {
            fs.rmSync(this.file, { force: true })
            this.file = undefined
        }
        this.pending = ''
    }

    private flush(): void {
        if (this.pending === '') return
        if (this.descriptor === undefined) {
            this.file = path.join(this.directory(), this.name)
            this.descriptor = fs.openSync(this.file, 'wx+', 0o600)
            this.encryption = this.cipher?.cipherAt(this.start as Buffer, 0)
        }
        const text = Buffer.from(this.pending, 'utf8')
        const bytes = this.encryption === undefined ? text : this.encryption.update(text)
        let offset = 0
        while (offset < bytes.length) offset += fs.writeSync(this.descriptor, bytes, offset, bytes.length - offset, null)
        this.pending = ''
    }
}

export function sheetRelationshipsXml(drawingNumber: number): string {
    return xmlDeclaration
        + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + `<Relationship Id="rId1" Type="${relationshipNamespace}/drawing" Target="../drawings/drawing${drawingNumber}.xml"/>`
        + '</Relationships>'
}

export function drawingRelationshipsXml(relationships: readonly DrawingRelationship[], mediaName: (media: number) => string): string {
    let items = ''
    for (let index = 0; index < relationships.length; index++) {
        const relationship = relationships[index]
        if (relationship.kind === 'image') {
            items += `<Relationship Id="rId${index + 1}" Type="${relationshipNamespace}/image" Target="../media/${mediaName(relationship.target)}"/>`
        } else {
            items += `<Relationship Id="rId${index + 1}" Type="${relationshipNamespace}/chart" Target="../charts/chart${relationship.target}.xml"/>`
        }
    }
    return xmlDeclaration + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`
}
