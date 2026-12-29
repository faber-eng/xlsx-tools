import { CommentValue } from './comments'
import { ImageStore } from './image-store'
import { CellImage, HtmlImageSource, ImageError, ImageSource, MAX_IMAGE_SIDE, PlacedImage } from './image-types'
import { requestedSize } from './drawing-part'
import { CellInput, RowInput } from './table-layout'

export interface ResolvedImageCell extends CellInput {
    resolvedImage?: PlacedImage
}

export function imageSide(value: number | undefined, name: string): number | undefined {
    if (value === undefined) return undefined
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 1 || value > MAX_IMAGE_SIDE) {
        throw new Error(`The image ${name} must be a number from 1 to ${MAX_IMAGE_SIDE}`)
    }
    return Math.floor(value)
}

async function resolverSource(src: string, store: ImageStore, where: string): Promise<ImageSource> {
    const resolver = store.options.resolveImage
    if (resolver === undefined) {
        throw new ImageError('IMAGE_SOURCE', `${where}: the HTML image src is not a data: URI, and the resolveImage option is not set`)
    }
    let source: ImageSource | null | undefined
    try {
        source = await store.whileActive(resolver(src))
    } catch (error) {
        store.assertActive()
        throw new ImageError('IMAGE_SOURCE', `${where}: resolveImage failed: ${(error as Error).message}`, error)
    }
    if (source === null || source === undefined) throw new ImageError('IMAGE_SOURCE', `${where}: resolveImage gave no image for the src`)
    return source
}

async function resolveHtmlImage(src: string, store: ImageStore, where: string): Promise<number> {
    if (/^\s*data:/i.test(src)) {
        const uri = src.trim()
        return store.cached(uri) ?? await store.resolve(uri, where)
    }
    const known = store.cachedHtmlSource(src)
    if (known !== undefined) {
        if (ImageStore.isSkipped(known)) throw new ImageError('IMAGE_SOURCE', `${where}: the image src was skipped before`)
        return known
    }
    let media: number | undefined
    try {
        const source = await resolverSource(src, store, where)
        media = store.cached(source) ?? await store.resolve(source, where)
    } catch (error) {
        if (error instanceof ImageError && error.isSingleImage) store.rememberHtmlSource(src, undefined)
        throw error
    }
    store.rememberHtmlSource(src, media)
    return media
}

/** Returns the media index, or `undefined` when the writer skips the image. Workbook limits and strict mode throw. */
export async function resolveMedia(source: ImageSource | HtmlImageSource, store: ImageStore, where: string): Promise<number | undefined> {
    store.assertActive()
    store.countAttempt()
    try {
        const media = source instanceof HtmlImageSource
            ? await resolveHtmlImage(source.src, store, where)
            : store.cached(source) ?? await store.resolve(source, where)
        store.placements++
        return media
    } catch (error) {
        if (!(error instanceof ImageError) || !error.isSingleImage || store.options.strict) throw error
        store.skipped++
        return undefined
    }
}

async function resolveCell(input: CellInput, image: CellImage, store: ImageStore, where: string): Promise<CellInput> {
    const width = imageSide(image.width, 'width')
    const height = imageSide(image.height, 'height')
    const media = await resolveMedia(image.source as ImageSource | HtmlImageSource, store, where)
    const copy: ResolvedImageCell = { ...input, image: undefined }
    if (media === undefined) {
        const note = input.value instanceof CommentValue ? input.value.note : undefined
        const value = input.value instanceof CommentValue ? input.value.value : input.value
        if ((value === null || value === undefined || value === '') && image.alt) copy.value = note === undefined ? image.alt : new CommentValue(image.alt, note)
        return copy
    }
    const size = requestedSize(store.widthOf(media), store.heightOf(media), width, height)
    copy.resolvedImage = { media, width: size.width, height: size.height, alt: image.alt }
    return copy
}

export async function resolveRowImages(row: RowInput, store: ImageStore, rowNumber: number): Promise<RowInput> {
    let cells: CellInput[] | undefined
    for (let index = 0; index < row.cells.length; index++) {
        const input = row.cells[index]
        const image = input?.image
        if (image === undefined) continue
        if (cells === undefined) cells = row.cells.slice()
        cells[index] = await resolveCell(input, image, store, `Image in row ${rowNumber}, cell ${index + 1}`)
    }
    return cells === undefined ? row : { ...row, cells }
}

export function rowHasImage(row: RowInput): boolean {
    const cells = row.cells
    for (let index = 0; index < cells.length; index++) {
        if (cells[index]?.image !== undefined) return true
    }
    return false
}
