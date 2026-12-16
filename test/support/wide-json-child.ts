import { Readable } from 'stream'
import { jsonToXlsx } from '../../index'

const [outputPath, rowsArgument, keysArgument] = process.argv.slice(2)
const rowCount = Number(rowsArgument)
const keyCount = Number(keysArgument)
const sampleEveryRows = 25
const gc = (global as { gc?: () => void }).gc as () => void
let text = '{'
for (let index = 0; index < keyCount; index++) text += `${index === 0 ? '' : ','}"k${index}":"a"`
const line = Buffer.from(text + '}\n')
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

jsonToXlsx(source, outputPath, { format: 'ndjson' } as never).then(() => {
    console.log(JSON.stringify({ rows: produced, afterGcMB: samples }))
})
