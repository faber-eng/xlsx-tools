import { Readable } from 'stream'
import { csvToXlsx } from '../../index'
import { collectGarbage } from './runtime'

const [outputPath, rowsArgument, fieldsArgument, lengthArgument] = process.argv.slice(2)
const rowCount = Number(rowsArgument)
const fieldCount = Number(fieldsArgument)
const fieldLength = Number(lengthArgument ?? 1)
const line = Buffer.from((('a'.repeat(fieldLength) + ',').repeat(fieldCount - 1)) + 'a'.repeat(fieldLength) + '\n')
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
        if (produced <= 32 || produced % 100 === 0) {
            collectGarbage()
            samples.push(process.memoryUsage().heapUsed / 1048576)
        }
        this.push(line)
    }
})

csvToXlsx(source, outputPath, { header: false }).then(() => {
    console.log(JSON.stringify({ rows: produced, afterGcMB: samples }))
})
