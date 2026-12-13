import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable, Writable } from 'stream'
import { CellValue, createXlsxWriter, readRows } from '../../index'

export function temporaryPath(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-convert-')), name)
}

export class CollectingWritable extends Writable {
    readonly chunks: Buffer[] = []

    _write(chunk: Buffer, _encoding: BufferEncoding, callback: (error?: Error | null) => void): void {
        this.chunks.push(chunk)
        callback()
    }

    get text(): string {
        return Buffer.concat(this.chunks).toString('utf8')
    }

    get bytes(): Buffer {
        return Buffer.concat(this.chunks)
    }
}

export async function xlsxFromRows(rows: CellValue[][], options: Parameters<typeof createXlsxWriter>[1] = {}): Promise<Buffer> {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink, options)
    const cells = rows.map(row => ({ cells: row.map(value => ({ value })) }))
    await writer.writeRows(cells)
    await writer.end()
    return sink.bytes
}

export async function rowValues(source: Parameters<typeof readRows>[0], options: Parameters<typeof readRows>[1] = {}): Promise<CellValue[][]> {
    const rows: CellValue[][] = []
    for await (const row of readRows(source, options)) rows.push(row.values)
    return rows
}

export function chunked(bytes: Buffer, size: number): Readable {
    const pieces: Buffer[] = []
    for (let offset = 0; offset < bytes.length; offset += size) pieces.push(bytes.subarray(offset, offset + size))
    return Readable.from(pieces, { objectMode: true })
}

export function oneByteAtATime(bytes: Buffer): Readable {
    return chunked(bytes, 1)
}
