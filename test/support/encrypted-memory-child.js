'use strict'

const { readRows } = require(process.argv[2])

const SAMPLE_ROWS = 20000

async function main() {
    const [, , , file, password] = process.argv
    let rows = 0
    let sum = 0
    let arrayBufferBytes = 0
    for await (const row of readRows(file, { password })) {
        sum += row.values[0]
        if (++rows % SAMPLE_ROWS !== 0) continue
        global.gc()
        global.gc()
        arrayBufferBytes = Math.max(arrayBufferBytes, process.memoryUsage().arrayBuffers)
    }
    process.stdout.write(JSON.stringify({ rows, sum, megabytes: arrayBufferBytes / 1048576 }))
}

main().catch(error => {
    process.stderr.write(String(error.stack))
    process.exit(1)
})
