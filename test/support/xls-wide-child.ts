import { Writable } from 'stream'
import * as fs from 'fs'
import { xlsToXlsx } from '../../index'
import { collectGarbage } from './runtime'

const [sourcePath, outputPath] = process.argv.slice(2)
const samples: number[] = []
let writes = 0

const destination = new Writable({
    write(chunk: Buffer, _encoding, callback): void {
        fs.appendFileSync(outputPath, chunk)
        writes++
        if (writes <= 32 || writes % 50 === 0) {
            collectGarbage()
            samples.push(process.memoryUsage().heapUsed / 1048576)
        }
        callback()
    }
})

xlsToXlsx(sourcePath, destination).then(result => {
    console.log(JSON.stringify({ rows: result.rows, afterGcMB: samples }))
})
