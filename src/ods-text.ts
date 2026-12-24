import { ownText } from './own-text'
import { XlsxReadError } from './xlsx-read-error'
import { MAX_XML_TOKEN_CHARS } from './xml-scanner'

const PIECES_PER_CHUNK = 1024

function isXmlSpace(code: number): boolean {
    return code === 32 || code === 9 || code === 10 || code === 13
}

/**
 * The text of one cell. Call `beginParagraph` and `endParagraph` around the content of each paragraph,
 * and `reset` before the next cell.
 */
export class OdsCellText {
    private readonly pieces: string[] = []
    private readonly chunks: string[] = []
    private length = 0
    private paragraphs = 0
    private firstParagraphLength = 0
    private pendingSpace = false
    private atStart = true

    reset(): void {
        this.pieces.length = 0
        this.chunks.length = 0
        this.length = 0
        this.paragraphs = 0
        this.firstParagraphLength = 0
        this.pendingSpace = false
        this.atStart = true
    }

    beginParagraph(): void {
        if (this.paragraphs > 0) this.append('\n')
        this.paragraphs++
        this.pendingSpace = false
        this.atStart = true
    }

    endParagraph(): void {
        if (this.paragraphs === 1) this.firstParagraphLength = this.length
        this.pendingSpace = false
    }

    /** Adds character data of a paragraph. Each tab, CR, LF and space is white space. */
    text(text: string): void {
        const end = text.length
        let start = -1
        for (let index = 0; index < end; index++) {
            const code = text.charCodeAt(index)
            if (!isXmlSpace(code)) {
                if (start === -1) start = index
                continue
            }
            if (start !== -1) {
                if (code === 32 && index + 1 < end && !isXmlSpace(text.charCodeAt(index + 1))) continue
                this.appendWords(text.substring(start, index))
                start = -1
            }
            if (!this.atStart) this.pendingSpace = true
        }
        if (start !== -1) this.appendWords(start === 0 ? text : text.substring(start))
    }

    spaces(count: number): void {
        this.endRun()
        this.checkLength(count)
        if (count > 0) this.append(' '.repeat(count))
    }

    tab(): void {
        this.endRun()
        this.append('\t')
    }

    lineBreak(): void {
        this.endRun()
        this.append('\n')
    }

    /** The text of all paragraphs. It can share memory with the source text, so copy it before you keep it. */
    value(): string {
        const last = this.pieces.length === 1 ? this.pieces[0] : this.pieces.join('')
        return this.chunks.length === 0 ? last : this.chunks.join('') + last
    }

    /** The text of the first paragraph. Call it after `endParagraph`. */
    firstParagraph(): string {
        return this.value().substring(0, this.firstParagraphLength)
    }

    private appendWords(words: string): void {
        this.endRun()
        this.append(words)
    }

    private endRun(): void {
        if (this.pendingSpace) this.append(' ')
        this.pendingSpace = false
        this.atStart = false
    }

    private checkLength(added: number): void {
        if (this.length + added > MAX_XML_TOKEN_CHARS) {
            throw new XlsxReadError('LIMIT', `A cell text is longer than ${MAX_XML_TOKEN_CHARS} characters`)
        }
    }

    private append(piece: string): void {
        this.checkLength(piece.length)
        this.length += piece.length
        const pieces = this.pieces
        // A single piece needs no copy. More pieces must not each hold their source block.
        if (pieces.length === 0 && this.chunks.length === 0) {
            pieces.push(piece)
            return
        }
        if (pieces.length === 1 && this.chunks.length === 0) pieces[0] = ownText(pieces[0])
        pieces.push(ownText(piece))
        if (pieces.length === PIECES_PER_CHUNK) {
            this.chunks.push(pieces.join(''))
            pieces.length = 0
        }
    }
}
