import { Readable } from 'stream'
import { jsonToXlsx } from '../../index'
import { collectGarbage } from './runtime'

const [outputPath, rowsArgument, keysArgument] = process.argv.slice(2)
const rowCount = Number(rowsArgument)
const keyCount = Number(keysArgument)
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
        if (produced <= 32 || produced % 25 === 0) {
            collectGarbage()
            samples.push(process.memoryUsage().heapUsed / 1048576)
        }
        this.push(line)
    }
})

jsonToXlsx(source, outputPath, { format: 'ndjson' }).then(() => {
    console.log(JSON.stringify({ rows: produced, afterGcMB: samples }))
})
