import { Writable } from 'stream'
import { createCsvWriter } from '../index'

const rowCount = Number(process.argv[2])
const sampleEveryRows = 100000
const gc = (global as { gc?: () => void }).gc as () => void

class CountingDestination extends Writable {
    bytes = 0
    maxBuffered = 0

    constructor() {
        super({ highWaterMark: 16384 })
    }

    _write(chunk: Buffer, _encoding: BufferEncoding, callback: (error?: Error | null) => void): void {
        this.bytes += chunk.length
        this.maxBuffered = Math.max(this.maxBuffered, this.writableLength)
        setImmediate(callback)
    }
}

async function main(): Promise<void> {
    const destination = new CountingDestination()
    const writer = createCsvWriter(destination)
    const samples: number[] = []
    await writer.addRow(['ID', 'Name', 'Email', 'Amount', 'Joined', 'Status'])
    for (let index = 0; index < rowCount; index++) {
        await writer.addRow([index, `Customer ${index}`, `customer${index}@example.com`, (index * 13.37) % 10000, new Date(Date.UTC(2020, 0, 1 + (index % 365))), index % 2 === 0 ? 'paid' : null])
        if ((index + 1) % sampleEveryRows === 0) {
            gc()
            samples.push(process.memoryUsage().heapUsed / 1048576)
        }
    }
    const result = await writer.end()
    console.log(JSON.stringify({ rows: result.rows, bytes: result.bytes, written: destination.bytes, samplesMB: samples, maxBuffered: destination.maxBuffered }))
}

main().catch(error => { console.error(error); process.exit(1) })
