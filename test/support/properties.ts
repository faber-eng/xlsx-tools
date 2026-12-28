import { PassThrough, Readable } from 'stream'
import * as fc from 'fast-check'
import { createXlsxWriter, readRows, XlsxReadError, XlsxWriter, XlsxWriterOptions } from '../../index'

const seed = Number(process.env.PROPERTY_SEED ?? 20261228)
const factor = Number(process.env.PROPERTY_FACTOR ?? 1)

export function runs(count: number): { seed: number, numRuns: number } {
    return { seed, numRuns: Math.max(1, Math.round(count * factor)) }
}

export async function written(options: XlsxWriterOptions, write: (writer: XlsxWriter) => Promise<unknown>): Promise<Buffer> {
    const output = new PassThrough()
    const parts: Buffer[] = []
    output.on('data', (part: Buffer) => parts.push(part))
    const writer = createXlsxWriter(output, options)
    await write(writer)
    await writer.end()
    return Buffer.concat(parts)
}

export type ReadResult = { rows: unknown[][], error?: string }

export async function readAll(source: Buffer | Readable, options: Parameters<typeof readRows>[1] = {}): Promise<ReadResult> {
    const rows: unknown[][] = []
    try {
        for await (const row of readRows(source, options)) rows.push([row.number, ...row.values])
        return { rows }
    } catch (error) {
        if (!(error instanceof XlsxReadError)) throw error
        return { rows, error: `${error.code}: ${error.message}` }
    }
}

export function inBlocks(bytes: Buffer, sizes: readonly number[]): Buffer[] {
    const blocks: Buffer[] = []
    let at = 0
    for (let index = 0; at < bytes.length; index++) {
        const size = sizes[index % sizes.length]
        blocks.push(bytes.subarray(at, at + size))
        at += size
    }
    return blocks
}

const specialTexts = ['', ' ', '  a  ', '=1+1', '+1', '-1', '@x', '007', '1e5', 'TRUE', '2026-12-28', '_x000D_', '_x0041_', '_x005F_', '&amp;', '<b>', ']]>', '{{x}}', '"', '""', "'", 'a\nb', '\n', 'a\tb', 'a\r\nb', 'é', '漢字', '\ud83d\ude00', '\u200b', '\ufeffx']

function isXmlCharacter(code: number): boolean {
    return code === 9 || code === 10 || code === 13 || (code >= 0x20 && code <= 0xD7FF) || (code >= 0xE000 && code <= 0xFFFD) || code >= 0x10000
}

export const xmlText: fc.Arbitrary<string> = fc.oneof(
    fc.constantFrom(...specialTexts),
    fc.string({ unit: 'binary', maxLength: 40 }).map(text => {
        let kept = ''
        for (const character of text) if (isXmlCharacter(character.codePointAt(0)!)) kept += character
        return kept
    }),
    fc.array(fc.constantFrom(...specialTexts, 'a', 'b', ',', ';', '\n'), { maxLength: 8 }).map(parts => parts.join(''))
)
