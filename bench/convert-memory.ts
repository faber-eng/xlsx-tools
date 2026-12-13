import { Readable, Writable } from 'stream'
import { csvToXlsx, jsonToXlsx, xlsxToCsv, xlsxToJson } from '../index'

const [mode, input, speed, rowsArgument] = process.argv.slice(2)
const rowCount = Number(rowsArgument)
const slow = speed === 'slow'
const sampleEveryRows = 25000
const stallAfterWrites = 8
const stallMilliseconds = 400
const gc = (global as { gc?: () => void }).gc as () => void

const samples: number[] = []
function sampleHeap(): void {
    gc()
    samples.push(process.memoryUsage().heapUsed / 1048576)
}

class RowProducer extends Readable {
    produced = 0
    bytes = 0

    constructor(private readonly kind: 'csv' | 'ndjson') {
        super({ highWaterMark: 65536 })
    }

    _read(): void {
        if (this.produced >= rowCount) {
            this.push(null)
            return
        }
        const end = Math.min(this.produced + 500, rowCount)
        let text = this.produced === 0 && this.kind === 'csv' ? 'ID,Name,Email,Amount,Status\n' : ''
        for (let index = this.produced; index < end; index++) {
            const amount = (index * 13.37) % 10000
            const status = index % 2 === 0 ? 'paid' : 'open'
            text += this.kind === 'csv'
                ? `${index},Customer ${index},customer${index}@example.com,${amount},${status}\n`
                : `{"ID":${index},"Name":"Customer ${index}","Email":"customer${index}@example.com","Amount":${amount},"Status":"${status}"}\n`
        }
        const before = Math.floor(this.produced / sampleEveryRows)
        this.produced = end
        if (Math.floor(this.produced / sampleEveryRows) > before) sampleHeap()
        const bytes = Buffer.from(text)
        this.bytes += bytes.length
        this.push(bytes)
    }
}

class Destination extends Writable {
    writes = 0
    maxBuffered = 0
    bytes = 0
    producedAtStall = -1
    producedAfterStall = -1

    constructor(private readonly producer: RowProducer | undefined, private readonly sampleEveryWrites: number) {
        super({ highWaterMark: 16384 })
    }

    _write(chunk: Buffer, _encoding: BufferEncoding, callback: (error?: Error | null) => void): void {
        this.writes++
        this.bytes += chunk.length
        this.maxBuffered = Math.max(this.maxBuffered, this.writableLength)
        if (this.sampleEveryWrites > 0 && this.writes % this.sampleEveryWrites === 0) sampleHeap()
        if (!slow) {
            callback()
        } else if (this.producer && this.writes === stallAfterWrites) {
            this.producedAtStall = this.producer.produced
            setTimeout(() => {
                this.producedAfterStall = this.producer!.produced
                callback()
            }, stallMilliseconds)
        } else {
            setTimeout(callback, 1)
        }
    }
}

async function main(): Promise<void> {
    let producer: RowProducer | undefined
    let destination: Destination | undefined
    let rows = 0
    const makeDestination = (sampleEvery: number): Destination => (destination = new Destination(producer, sampleEvery))
    if (mode === 'xlsx-csv' || mode === 'xlsx-ndjson') {
        const target = makeDestination(20)
        const result = mode === 'xlsx-csv' ? await xlsxToCsv(input, target) : await xlsxToJson(input, target, { format: 'ndjson' })
        rows = result.rows
    } else if (mode === 'csv-xlsx' || mode === 'ndjson-xlsx') {
        producer = new RowProducer(mode === 'csv-xlsx' ? 'csv' : 'ndjson')
        const target = makeDestination(0)
        const result = mode === 'csv-xlsx' ? await csvToXlsx(producer, target) : await jsonToXlsx(producer, target)
        rows = result.rows
    } else {
        throw new Error(`unknown mode ${mode}`)
    }
    console.log(JSON.stringify({
        rows,
        samplesMB: samples,
        maxBuffered: destination!.maxBuffered,
        writes: destination!.writes,
        producedAtStall: destination!.producedAtStall,
        producedAfterStall: destination!.producedAfterStall,
        peakRssMB: process.memoryUsage().rss / 1048576
    }))
}

main().catch(error => { console.error(error); process.exit(1) })
