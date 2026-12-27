import * as fs from 'fs'
import * as path from 'path'
import { BufferRandomAccess, FileRandomAccess, RandomAccess } from './random-access'
import { removeTemporaryDirectory } from './workbook-source'
import type { DetectedSource, OpenedSource } from './workbook-source'
import type { EightBitEncoding } from './latin1-view'
import { isSingleByteEncoding, TextEncoding, TRANSCODED_FILE_NAME, transcodeToUtf8File, transcoderFor } from './text-encoding'
import type { TextReadBudget } from './text-range'

/** The encoding of the latin1 view of a file that the reader opened without `direct`. */
export function eightBit(file: TextFile): EightBitEncoding {
    return isSingleByteEncoding(file.encoding) ? file.encoding : 'utf8'
}

/** A source of text for the readers. The tokenizers work on a latin1 view of the bytes, so each offset is a byte offset. */
export interface TextFile {
    readonly access: RandomAccess
    /** The offset of the first byte after the byte order mark. */
    readonly start: number
    readonly end: number
    /** How to decode the bytes. A UTF-16 or multi-byte source is already UTF-8 here, unless the caller asked for `direct`. */
    readonly encoding: TextEncoding
    close(): Promise<void>
}

async function openAccess(opened: OpenedSource): Promise<RandomAccess> {
    if (opened.buffer !== undefined) return new BufferRandomAccess(opened.buffer)
    return FileRandomAccess.open(opened.path as string, opened.size)
}

/**
 * Opens the source for reading. A UTF-16 or multi-byte source goes through one pass to a temporary UTF-8 file, because the
 * tokenizers need byte offsets and a latin1 view. The pass counts the input bytes against the budget. The file has at most
 * 3 bytes for each input byte, plus 3. With `direct`, the caller decodes the bytes and the function never makes the file.
 * `close` removes the temporary directory and the source.
 */
export async function openTextFile(
    opened: OpenedSource, detected: DetectedSource, budget: TextReadBudget | undefined, direct = false
): Promise<TextFile> {
    const source = await openAccess(opened)
    const encoding = detected.encoding ?? 'utf8'
    const transcoder = direct ? undefined : transcoderFor(encoding)
    if (transcoder === undefined) {
        let closing: Promise<void> | undefined
        return {
            access: source,
            start: detected.bomLength,
            end: source.size,
            encoding,
            close: () => {
                if (closing === undefined) {
                    closing = (async () => {
                        try {
                            await source.close()
                        } finally {
                            await opened.dispose()
                        }
                    })()
                }
                return closing
            }
        }
    }
    let directory: string | undefined
    try {
        directory = await transcodeToUtf8File(source, detected.bomLength, source.size, transcoder, budget)
        const file = path.join(directory, TRANSCODED_FILE_NAME)
        const size = (await fs.promises.stat(file)).size
        const access = await FileRandomAccess.open(file, size)
        await source.close()
        const owned = directory
        let closing: Promise<void> | undefined
        return {
            access,
            start: 0,
            end: size,
            encoding: 'utf8',
            close: () => {
                if (closing === undefined) {
                    closing = (async () => {
                        try {
                            await access.close()
                        } finally {
                            try {
                                await removeTemporaryDirectory(owned)
                            } finally {
                                await opened.dispose()
                            }
                        }
                    })()
                }
                return closing
            }
        }
    } catch (error) {
        await source.close().catch(() => {})
        if (directory !== undefined) await removeTemporaryDirectory(directory)
        throw error
    }
}
