import { readRows } from '../../index'
import { collectGarbage } from './runtime'

const SAMPLE_ROWS = 100000

async function main(): Promise<void> {
    const [file, password] = process.argv.slice(2)
    let rows = 0
    let sum = 0
    let arrayBufferBytes = 0
    for await (const row of readRows(file, { password })) {
        sum += row.values[0] as number
        if (++rows % SAMPLE_ROWS !== 0) continue
        collectGarbage()
        collectGarbage()
        arrayBufferBytes = Math.max(arrayBufferBytes, process.memoryUsage().arrayBuffers)
    }
    process.stdout.write(JSON.stringify({ rows, sum, megabytes: arrayBufferBytes / 1048576 }))
}

main().catch(error => {
    process.stderr.write(String(error.stack))
    process.exit(1)
})
