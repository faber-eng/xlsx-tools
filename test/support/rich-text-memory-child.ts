import { Writable } from 'stream'
import { createXlsxWriter } from '../../index'
import { collectGarbage } from './runtime'

const CELLS = 16384
const ROWS = 40
/** Without the runs in the width sample, it holds 8 such rows. */
const SAMPLED_ROWS = 7

function megabytes(): number {
    collectGarbage()
    const usage = process.memoryUsage()
    return (usage.heapUsed + usage.external) / 1048576
}

async function run(): Promise<void> {
    const row = `<tr>${'<td>a<b>b</b></td>'.repeat(CELLS)}</tr>`
    let bytes = 0
    const output = new Writable({ write(chunk, _encoding, callback) { bytes += chunk.length; callback() } })
    const writer = createXlsxWriter(output, { richText: true })
    const before = megabytes()
    for (let index = 0; index < SAMPLED_ROWS; index++) await writer.writeChunk(row)
    const held = megabytes() - before
    for (let index = SAMPLED_ROWS; index < ROWS; index++) await writer.writeChunk(row)
    const kept = megabytes() - before
    const { rows } = await writer.end()
    process.stdout.write(JSON.stringify({ rows, bytes, held, kept }))
}

run().catch(error => {
    process.stderr.write(String(error.stack))
    process.exitCode = 1
})
