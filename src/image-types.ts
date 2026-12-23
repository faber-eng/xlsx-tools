import { Readable } from 'stream'
import { absolutePath } from './absolute-path'

/** The bytes of a PNG, JPEG or GIF image, a file path, a `data:image/...;base64,` string, or a stream of bytes. */
export type ImageSource = Uint8Array | string | Readable | AsyncIterable<Uint8Array>

/** An image that the writer anchors to a cell. */
export interface CellImage {
    source: ImageSource
    /** The width in CSS pixels (96 DPI), a whole number from 1 to 65,535. Without it, the width is the natural width, or follows the height. */
    width?: number
    /** The height in CSS pixels, a whole number from 1 to 65,535. */
    height?: number
    /** The alternative text of the picture. It is also the cell text when the writer skips the image and the cell has no text. */
    alt?: string
}

export type ImageErrorCode =
    | 'BAD_IMAGE'
    | 'UNSUPPORTED_IMAGE'
    | 'IMAGE_TOO_LARGE'
    | 'IMAGE_SOURCE'
    | 'TOO_MANY_IMAGES'
    | 'TOO_MANY_IMAGE_FILES'
    | 'IMAGE_TOTAL_TOO_LARGE'
    | 'TOO_MANY_ENTRIES'

const SINGLE_IMAGE_CODES: ReadonlySet<ImageErrorCode> = new Set(['BAD_IMAGE', 'UNSUPPORTED_IMAGE', 'IMAGE_TOO_LARGE', 'IMAGE_SOURCE'])

/**
 * The error for an image. `code` tells the cause.
 * The codes `BAD_IMAGE`, `UNSUPPORTED_IMAGE`, `IMAGE_TOO_LARGE` and `IMAGE_SOURCE` are about one image.
 * The writer skips such an image, unless `onImageError` is `'error'`. The other codes are workbook limits. They always stop the export.
 */
export class ImageError extends Error {
    readonly code: ImageErrorCode

    constructor(code: ImageErrorCode, message: string, cause?: unknown) {
        super(message, cause === undefined ? undefined : { cause })
        this.name = 'ImageError'
        this.code = code
    }

    get isSingleImage(): boolean {
        return SINGLE_IMAGE_CODES.has(this.code)
    }
}

export interface ImageOptions {
    /** The folder for the temporary files of the images. The default is the temporary folder of the system. The writer removes its files at the end, on abort and on error. */
    tempDir?: string
    /** The maximum size of one image in bytes. The default is 16 MiB. A bigger image is skipped, or stops the export with `onImageError: 'error'`. */
    maxImageBytes?: number
    /** The maximum number of images that the writer tries to place, with the skipped images. The default is 100,000. */
    maxImages?: number
    /** The maximum number of different images in the workbook. The default is 10,000. */
    maxImageFiles?: number
    /** The maximum total bytes of the different images. The default is 1 GiB. The maximum is 4,000,000,000. */
    maxImageTotalBytes?: number
    /** `'skip'` (default) skips an image that is bad or too big and keeps the cell text. `'error'` stops the export with an `ImageError`. */
    onImageError?: 'skip' | 'error'
    /**
     * Gives the image for the `src` of an HTML `<img>` that is not a `data:` URI. Return an `ImageSource`, or nothing to skip the image.
     * Without this function, the writer skips every `<img>` that is not a `data:` URI. The writer never opens a file or a network address for an HTML `src`.
     * The writer calls the function one time for each different `src`, and remembers the result, also a skip. It remembers at most `maxImageFiles` values of `src`.
     */
    resolveImage?: (src: string) => ImageSource | null | undefined | Promise<ImageSource | null | undefined>
}

/** The source of an `<img>` in HTML. Only the writer can resolve it. */
export class HtmlImageSource {
    constructor(readonly src: string) {}
}

/** An image that the writer saved and sized, ready for the layout. */
export interface PlacedImage {
    media: number
    width: number
    height: number
    alt?: string
}

export const MAX_IMAGE_SIDE = 65535
export const DEFAULT_MAX_IMAGE_BYTES = 16 * 1024 * 1024
export const DEFAULT_MAX_IMAGES = 100000
export const DEFAULT_MAX_IMAGE_FILES = 10000
export const DEFAULT_MAX_IMAGE_TOTAL_BYTES = 1024 * 1024 * 1024
export const MAX_IMAGE_TOTAL_BYTES = 4000000000

export interface ResolvedImageOptions {
    tempDir: string | undefined
    maxImageBytes: number
    maxImages: number
    maxImageFiles: number
    maxImageTotalBytes: number
    strict: boolean
    resolveImage: ImageOptions['resolveImage']
}

function limitOption(name: string, value: number | undefined, maximum: number): number | undefined {
    if (value === undefined) return undefined
    if (!Number.isInteger(value) || value < 1 || value > maximum) throw new Error(`${name} must be a whole number from 1 to ${maximum}`)
    return value
}

export function resolveImageOptions(options: ImageOptions): ResolvedImageOptions {
    const mode = options.onImageError
    if (mode !== undefined && mode !== 'skip' && mode !== 'error') throw new Error('onImageError must be "skip" or "error"')
    if (options.tempDir !== undefined && (typeof options.tempDir !== 'string' || options.tempDir === '')) throw new Error('tempDir must be a folder path')
    if (options.resolveImage !== undefined && typeof options.resolveImage !== 'function') throw new Error('resolveImage must be a function')
    return {
        tempDir: options.tempDir === undefined ? undefined : absolutePath(options.tempDir),
        maxImageBytes: limitOption('maxImageBytes', options.maxImageBytes, MAX_IMAGE_TOTAL_BYTES) ?? DEFAULT_MAX_IMAGE_BYTES,
        maxImages: limitOption('maxImages', options.maxImages, Number.MAX_SAFE_INTEGER) ?? DEFAULT_MAX_IMAGES,
        maxImageFiles: limitOption('maxImageFiles', options.maxImageFiles, 60000) ?? DEFAULT_MAX_IMAGE_FILES,
        maxImageTotalBytes: limitOption('maxImageTotalBytes', options.maxImageTotalBytes, MAX_IMAGE_TOTAL_BYTES) ?? DEFAULT_MAX_IMAGE_TOTAL_BYTES,
        strict: mode === 'error',
        resolveImage: options.resolveImage
    }
}

export const MAX_ALT_LENGTH = 255

/** Cuts the alternative text to 255 characters. The cut never leaves half of a surrogate pair. */
export function capAltText(alt: string): string {
    if (alt.length <= MAX_ALT_LENGTH) return alt
    let end = MAX_ALT_LENGTH
    const last = alt.charCodeAt(end - 1)
    if (last >= 0xD800 && last <= 0xDBFF) end--
    return alt.slice(0, end)
}
