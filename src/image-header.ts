import { crc32 } from './crc32'

export type ImageType = 'png' | 'jpeg' | 'gif'

export interface ImageInfo {
    readonly type: ImageType
    readonly width: number
    readonly height: number
}

export class ImageHeaderError extends Error {
    readonly code: 'BAD_IMAGE' | 'UNSUPPORTED_IMAGE'

    constructor(code: 'BAD_IMAGE' | 'UNSUPPORTED_IMAGE', message: string) {
        super(message)
        this.name = 'ImageHeaderError'
        this.code = code
    }
}

const MESSAGES = {
    empty: 'Image data is empty.',
    unknown: 'Image format is not recognized. Use PNG, JPEG or GIF.',
    pngTruncated: 'PNG data ends before the header is complete.',
    jpegTruncated: 'JPEG data ends before the frame header is complete.',
    gifTruncated: 'GIF data ends before the header is complete.',
    pngLength: 'PNG header chunk length is not 13.',
    pngChunk: 'PNG first chunk is not IHDR.',
    pngSize: 'PNG width and height must be from 1 to 65535.',
    pngDepth: 'PNG bit depth and color type do not match.',
    pngCompression: 'PNG compression method is not valid.',
    pngFilter: 'PNG filter method is not valid.',
    pngInterlace: 'PNG interlace method is not valid.',
    pngCrc: 'PNG header checksum does not match.',
    jpegMarker: 'JPEG marker is not valid before the frame header.',
    jpegNoFrame: 'JPEG scan data or end marker comes before the frame header.',
    jpegByte: 'JPEG marker is missing between segments.',
    jpegSegment: 'JPEG segment length is not valid.',
    jpegPrecision: 'JPEG sample precision must be 8 or 12 bits.',
    jpegSize: 'JPEG width and height must be at least 1.',
    jpegComponents: 'JPEG component count must be 1, 3 or 4.',
    jpegFrameLength: 'JPEG frame header length does not match the component count.',
    gifSize: 'GIF width and height must be at least 1.',
    webp: 'WebP images are not supported. Convert the image to PNG.',
    bmp: 'BMP images are not supported. Convert the image to PNG.',
    tiff: 'TIFF images are not supported. Convert the image to PNG.',
    svg: 'SVG images are not supported. Convert the image to PNG.',
    jpegLossless: 'Lossless JPEG images are not supported. Save the image as a baseline or progressive JPEG.',
    jpegHierarchical: 'Hierarchical JPEG images are not supported. Save the image as a baseline or progressive JPEG.',
    jpegArithmetic: 'Arithmetic-coded JPEG images are not supported. Save the image as a baseline or progressive JPEG.',
}

const START = 0
const PNG_HEADER = 1
const JPEG_FF = 2
const JPEG_MARKER = 3
const JPEG_LENGTH = 4
const JPEG_SKIP = 5
const JPEG_FRAME = 6
const GIF_HEADER = 7
const DONE = 8
const FAILED = 9

const FORMAT_PNG = 0
const FORMAT_JPEG = 1
const FORMAT_GIF = 2
const FORMAT_WEBP = 3
const FORMAT_BMP = 4
const FORMAT_TIFF = 5

const ANY = -1

const SIGNATURES: readonly (readonly number[])[] = [
    [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a],
    [0xff, 0xd8],
    [0x47, 0x49, 0x46, 0x38, 0x37, 0x61],
    [0x47, 0x49, 0x46, 0x38, 0x39, 0x61],
    [0x52, 0x49, 0x46, 0x46, ANY, ANY, ANY, ANY, 0x57, 0x45, 0x42, 0x50],
    [0x42, 0x4d],
    [0x49, 0x49, 0x2a, 0x00],
    [0x4d, 0x4d, 0x00, 0x2a],
    [0x3c, 0x73, 0x76, 0x67],
    [0x3c, 0x3f, 0x78, 0x6d, 0x6c],
]

const SIGNATURE_FORMATS = [FORMAT_PNG, FORMAT_JPEG, FORMAT_GIF, FORMAT_GIF, FORMAT_WEBP, FORMAT_BMP, FORMAT_TIFF, FORMAT_TIFF, -1, -1]

const PNG_HEADER_BYTES = 33
const PNG_CHUNK_START = 12
const PNG_CHUNK_END = 29
const GIF_HEADER_BYTES = 10
const JPEG_FRAME_BYTES = 8

function pngDepthAllowed(depth: number, colorType: number): boolean {
    switch (colorType) {
        case 0:
            return depth === 1 || depth === 2 || depth === 4 || depth === 8 || depth === 16
        case 2:
        case 4:
        case 6:
            return depth === 8 || depth === 16
        case 3:
            return depth === 1 || depth === 2 || depth === 4 || depth === 8
        default:
            return false
    }
}

/**
 * Reads the type, width and height of a PNG, JPEG or GIF from its first bytes.
 * Feed the bytes with `push` in any split. After the header is known, `push` does no work.
 * The parser never decodes pixels and never keeps a JPEG segment in memory.
 */
export class ImageHeaderParser {
    private state = START
    private position = 0
    private skipRemaining = 0
    private result: ImageInfo | undefined
    private failure: ImageHeaderError | undefined
    private seen = 0
    private readonly buffer = new Uint8Array(PNG_HEADER_BYTES)

    push(chunk: Uint8Array): void {
        if (this.state === DONE) return
        if (this.state === FAILED) throw this.failure
        const length = chunk.length
        let index = 0
        while (index < length) {
            if (this.state === JPEG_SKIP) {
                const available = length - index
                if (available < this.skipRemaining) {
                    this.skipRemaining -= available
                    this.seen += available
                    return
                }
                index += this.skipRemaining
                this.seen += this.skipRemaining
                this.skipRemaining = 0
                this.state = JPEG_FF
                continue
            }
            this.seen++
            try {
                this.step(chunk[index++])
            } catch (error) {
                this.state = FAILED
                this.failure = error as ImageHeaderError
                throw error
            }
            if (this.state === DONE) return
        }
    }

    finish(): ImageInfo {
        if (this.result) return this.result
        if (this.state === FAILED) throw this.failure
        throw new ImageHeaderError('BAD_IMAGE', this.truncatedMessage())
    }

    private truncatedMessage(): string {
        if (this.seen === 0) return MESSAGES.empty
        switch (this.state) {
            case PNG_HEADER:
                return MESSAGES.pngTruncated
            case GIF_HEADER:
                return MESSAGES.gifTruncated
            case START:
                return this.truncatedSignature()
            default:
                return MESSAGES.jpegTruncated
        }
    }

    private truncatedSignature(): string {
        const first = this.buffer[0]
        if (first === 0x89) return MESSAGES.pngTruncated
        if (first === 0xff) return MESSAGES.jpegTruncated
        if (first === 0x47 && this.position < 6) return MESSAGES.gifTruncated
        return MESSAGES.unknown
    }

    private fail(message: string): never {
        throw new ImageHeaderError('BAD_IMAGE', message)
    }

    private step(byte: number): void {
        switch (this.state) {
            case START:
                this.stepStart(byte)
                return
            case PNG_HEADER:
                this.stepPng(byte)
                return
            case GIF_HEADER:
                this.stepGif(byte)
                return
            case JPEG_FF:
                if (byte !== 0xff) this.fail(MESSAGES.jpegByte)
                this.state = JPEG_MARKER
                return
            case JPEG_MARKER:
                this.stepJpegMarker(byte)
                return
            case JPEG_LENGTH:
                this.stepJpegLength(byte)
                return
            case JPEG_FRAME:
                this.stepJpegFrame(byte)
                return
        }
    }

    private stepStart(byte: number): void {
        const buffer = this.buffer
        const length = ++this.position
        buffer[length - 1] = byte
        let partial = false
        for (let candidate = 0; candidate < SIGNATURES.length; candidate++) {
            const signature = SIGNATURES[candidate]
            const compare = length < signature.length ? length : signature.length
            let matches = true
            for (let offset = 0; offset < compare; offset++) {
                const expected = signature[offset]
                if (expected !== ANY && expected !== buffer[offset]) {
                    matches = false
                    break
                }
            }
            if (!matches) continue
            if (length < signature.length) {
                partial = true
                continue
            }
            this.recognized(SIGNATURE_FORMATS[candidate])
            return
        }
        if (!partial) this.fail(MESSAGES.unknown)
    }

    private recognized(format: number): void {
        switch (format) {
            case FORMAT_PNG:
                this.state = PNG_HEADER
                return
            case FORMAT_GIF:
                this.state = GIF_HEADER
                return
            case FORMAT_JPEG:
                this.state = JPEG_FF
                this.position = 0
                return
            case FORMAT_WEBP:
                throw new ImageHeaderError('UNSUPPORTED_IMAGE', MESSAGES.webp)
            case FORMAT_BMP:
                throw new ImageHeaderError('UNSUPPORTED_IMAGE', MESSAGES.bmp)
            case FORMAT_TIFF:
                throw new ImageHeaderError('UNSUPPORTED_IMAGE', MESSAGES.tiff)
            default:
                throw new ImageHeaderError('UNSUPPORTED_IMAGE', MESSAGES.svg)
        }
    }

    private bigEndian32(offset: number): number {
        const buffer = this.buffer
        return ((buffer[offset] << 24) | (buffer[offset + 1] << 16) | (buffer[offset + 2] << 8) | buffer[offset + 3]) >>> 0
    }

    private stepPng(byte: number): void {
        const buffer = this.buffer
        const length = ++this.position
        buffer[length - 1] = byte
        switch (length) {
            case 12:
                if (this.bigEndian32(8) !== 13) this.fail(MESSAGES.pngLength)
                return
            case 16:
                if (this.bigEndian32(12) !== 0x49484452) this.fail(MESSAGES.pngChunk)
                return
            case 20:
            case 24: {
                const value = this.bigEndian32(length - 4)
                if (value < 1 || value > 65535) this.fail(MESSAGES.pngSize)
                return
            }
            case 26:
                if (!pngDepthAllowed(buffer[24], buffer[25])) this.fail(MESSAGES.pngDepth)
                return
            case 27:
                if (byte !== 0) this.fail(MESSAGES.pngCompression)
                return
            case 28:
                if (byte !== 0) this.fail(MESSAGES.pngFilter)
                return
            case 29:
                if (byte > 1) this.fail(MESSAGES.pngInterlace)
                return
            case PNG_HEADER_BYTES:
                if (crc32(buffer.subarray(PNG_CHUNK_START, PNG_CHUNK_END)) !== this.bigEndian32(29)) this.fail(MESSAGES.pngCrc)
                this.result = { type: 'png', width: this.bigEndian32(16), height: this.bigEndian32(20) }
                this.state = DONE
                return
        }
    }

    private stepGif(byte: number): void {
        const buffer = this.buffer
        const length = ++this.position
        buffer[length - 1] = byte
        if (length < GIF_HEADER_BYTES) return
        const width = buffer[6] | (buffer[7] << 8)
        const height = buffer[8] | (buffer[9] << 8)
        if (width === 0 || height === 0) this.fail(MESSAGES.gifSize)
        this.result = { type: 'gif', width, height }
        this.state = DONE
    }

    private stepJpegMarker(byte: number): void {
        if (byte === 0xff) return
        if (byte === 0x00 || byte === 0x01 || (byte >= 0xd0 && byte <= 0xd8)) this.fail(MESSAGES.jpegMarker)
        if (byte === 0xd9 || byte === 0xda) this.fail(MESSAGES.jpegNoFrame)
        if (byte === 0xc0 || byte === 0xc1 || byte === 0xc2) {
            this.state = JPEG_FRAME
            this.position = 0
            return
        }
        if (byte === 0xc3) throw new ImageHeaderError('UNSUPPORTED_IMAGE', MESSAGES.jpegLossless)
        if (byte >= 0xc5 && byte <= 0xc7) throw new ImageHeaderError('UNSUPPORTED_IMAGE', MESSAGES.jpegHierarchical)
        if (byte === 0xc9 || byte === 0xca || byte === 0xcb || (byte >= 0xcd && byte <= 0xcf)) {
            throw new ImageHeaderError('UNSUPPORTED_IMAGE', MESSAGES.jpegArithmetic)
        }
        this.position = 0
        this.state = JPEG_LENGTH
    }

    private stepJpegLength(byte: number): void {
        if (this.position === 0) {
            this.buffer[0] = byte
            this.position = 1
            return
        }
        const segmentLength = (this.buffer[0] << 8) | byte
        if (segmentLength < 2) this.fail(MESSAGES.jpegSegment)
        this.skipRemaining = segmentLength - 2
        this.state = this.skipRemaining === 0 ? JPEG_FF : JPEG_SKIP
    }

    private stepJpegFrame(byte: number): void {
        const buffer = this.buffer
        const length = ++this.position
        buffer[length - 1] = byte
        switch (length) {
            case 3:
                if (byte !== 8 && byte !== 12) this.fail(MESSAGES.jpegPrecision)
                return
            case 7:
                if (((buffer[3] << 8) | buffer[4]) === 0 || ((buffer[5] << 8) | buffer[6]) === 0) this.fail(MESSAGES.jpegSize)
                return
            case JPEG_FRAME_BYTES:
                if (byte !== 1 && byte !== 3 && byte !== 4) this.fail(MESSAGES.jpegComponents)
                if (((buffer[0] << 8) | buffer[1]) !== 8 + 3 * byte) this.fail(MESSAGES.jpegFrameLength)
                this.result = { type: 'jpeg', width: (buffer[5] << 8) | buffer[6], height: (buffer[3] << 8) | buffer[4] }
                this.state = DONE
                return
        }
    }
}

export function readImageHeader(bytes: Uint8Array): ImageInfo {
    const parser = new ImageHeaderParser()
    parser.push(bytes)
    return parser.finish()
}
