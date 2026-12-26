import { createXlsxWriter } from '../../index'
import { EncryptingSink } from '../../src/encrypted-sink'
import { collectGarbage } from './runtime'

const ROWS = 1000000
const BATCH_ROWS = 1000

async function main(): Promise<void> {
    const [file, mode] = process.argv.slice(2)
    let megabytes = 0
    const sample = (): void => {
        collectGarbage()
        megabytes = Math.max(megabytes, process.memoryUsage().arrayBuffers / 1048576)
    }
    if (mode === 'hold-package') {
        const held: Buffer[] = []
        const write = EncryptingSink.prototype.write
        EncryptingSink.prototype.write = function (this: EncryptingSink, chunk: Buffer): void {
            held.push(Buffer.from(chunk))
            write.call(this, chunk)
        }
    }
    const sink = EncryptingSink.prototype as unknown as { readSpool(position: number, block: Buffer): Promise<void> }
    const readSpool = sink.readSpool
    let reads = 0
    sink.readSpool = function (this: unknown, position: number, block: Buffer): Promise<void> {
        if (reads++ % 100 === 0) sample()
        return readSpool.call(this as typeof sink, position, block)
    }
    const writer = createXlsxWriter(file, { password: 'secret', autoWidth: false })
    let seed = 1
    for (let start = 0; start < ROWS; start += BATCH_ROWS) {
        const rows = []
        for (let row = start; row < start + BATCH_ROWS; row++) {
            seed = (seed * 48271) % 2147483647
            rows.push({ cells: [{ value: row + 1 }, { value: `${seed.toString(36)}-${(seed * 31 % 2147483647).toString(36)}-${row}` }] })
        }
        await writer.writeRows(rows)
        if (start % (100 * BATCH_ROWS) === 0) sample()
    }
    await writer.end()
    process.stdout.write(JSON.stringify({ megabytes, reads }))
}

main()
