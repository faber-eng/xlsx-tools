import { Readable } from 'stream'
import { csvToXlsx } from '../../index'

const [outputPath, rowsArgument, fieldsArgument] = process.argv.slice(2)
const rowCount = Number(rowsArgument)
const fieldCount = Number(fieldsArgument)
const sampleEveryRows = 100
const gc = (global as { gc?: () => void }).gc as () => void
const line = Buffer.from('a,'.repeat(fieldCount - 1) + 'a\n')
const samples: number[] = []
let produced = 0

const source = new Readable({
    highWaterMark: 65536,
    read(): void {
        if (produced >= rowCount) {
            this.push(null)
            return
        }
        produced++
        if (produced % sampleEveryRows === 0) {
            gc()
            samples.push(process.memoryUsage().heapUsed / 1048576)
        }
        this.push(line)
    }
})

csvToXlsx(source, outputPath, { header: false }).then(() => {
    console.log(JSON.stringify({ rows: produced, afterGcMB: samples }))
})
