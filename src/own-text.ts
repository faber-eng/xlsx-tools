/**
 * A copy of the text that does not share memory with a longer text. V8 stores a substring of 13 characters or more as a view,
 * so a short text that the library keeps would hold its whole block in memory.
 */
export function ownText(text: string): string {
    return text.length < 13 ? text : (' ' + text).substring(1)
}

/** `total + piece`. A total of many small pieces does not hold the block of each piece. */
export function appendText(total: string, piece: string): string {
    return total.length === 0 ? piece : total + ownText(piece)
}

const BLOCK_CHARS_PER_COPY = 1024

/**
 * Decides which cell texts need a copy. A copy of each text costs about 15% of the read time. So it copies only the first texts of each block,
 * one for each 1,024 characters of the block. A block then stays in memory only when many kept texts use it: 1 KiB for each text at most,
 * or 2 KiB when the block has a character above U+00FF. Count only a text that stays: a text that another one can replace needs `ownText`.
 */
export class BlockTexts {
    private copiesLeft = 0

    startBlock(chars: number): void {
        this.copiesLeft = Math.ceil(chars / BLOCK_CHARS_PER_COPY)
    }

    keep(text: string): string {
        if (this.copiesLeft === 0 || text.length < 13) return text
        this.copiesLeft--
        return ownText(text)
    }
}
