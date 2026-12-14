import * as fs from 'fs'
import * as path from 'path'
import { BufferRandomAccess, FileRandomAccess, RandomAccess } from './random-access'
import { removeTemporaryDirectory } from './workbook-source'
import type { DetectedSource, OpenedSource } from './workbook-source'
import { TextEncoding, TRANSCODED_FILE_NAME, transcodeUtf16ToUtf8File } from './text-encoding'
import type { TextReadBudget } from './text-range'

/** The encoding of a file that the reader opened without `keepUtf16`. */
export function eightBit(file: TextFile): 'utf8' | 'windows-1252' {
    return file.encoding === 'windows-1252' ? 'windows-1252' : 'utf8'
}

/** A source of text for the readers. The tokenizers work on a latin1 view of the bytes, so each offset is a byte offset. */
export interface TextFile {
    readonly access: RandomAccess
    /** The offset of the first byte after the byte order mark. */
    readonly start: number
    readonly end: number
    /** How to decode the bytes. A UTF-16 source is already UTF-8 here, unless the caller asked to keep UTF-16. */
    readonly encoding: TextEncoding
    close(): Promise<void>
}

async function openAccess(opened: OpenedSource): Promise<RandomAccess> {
    if (opened.buffer !== undefined) return new BufferRandomAccess(opened.buffer)
    return FileRandomAccess.open(opened.path as string, opened.size)
}

/**
 * Opens the source for reading. A UTF-16 source goes through one pass to a temporary UTF-8 file, because the
 * reader needs byte offsets. The pass counts against the budget. `close` removes the temporary directory and the source.
 */
export async function openTextFile(
    opened: OpenedSource, detected: DetectedSource, budget: TextReadBudget | undefined, keepUtf16 = false
): Promise<TextFile> {
    const source = await openAccess(opened)
    const encoding = detected.encoding
    if (keepUtf16 || (encoding !== 'utf16le' && encoding !== 'utf16be')) {
        let closing: Promise<void> | undefined
        return {
            access: source,
            start: detected.bomLength,
            end: source.size,
            encoding: encoding ?? 'utf8',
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
        directory = await transcodeUtf16ToUtf8File(source, detected.bomLength, source.size, encoding, budget)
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
