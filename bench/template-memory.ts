import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { openTemplate } from '../index'
import { fullTemplate } from '../test/support/build-template'

const rowCount = Number(process.argv[2] ?? 200000)
const output = process.argv[3] ?? path.join(os.tmpdir(), 'xlsx-tools-template-memory.xlsx')
const batchSize = 1000

async function main(): Promise<void> {
    const gc = (global as { gc?: () => void }).gc
    const afterGc: number[] = []
    let peakHeap = 0
    const template = await openTemplate(fullTemplate(), { area: { sheet: 'Data', cell: 'A5' } })
    const writer = template.createWriter(output, { values: { customer: 'PT Maju' } })
    for (let start = 0; start < rowCount; start += batchSize) {
        const batch = []
        for (let index = start; index < Math.min(start + batchSize, rowCount); index++) batch.push({ date: 45000 + (index % 300), item: `Item ${index}`, qty: index % 977 })
        await writer.writeObjects(batch)
        peakHeap = Math.max(peakHeap, process.memoryUsage().heapUsed)
        if ((start / batchSize) % 20 === 0 && gc) {
            gc()
            afterGc.push(process.memoryUsage().heapUsed)
        }
    }
    const result = await writer.end()
    await template.close()
    console.log(JSON.stringify({ rows: result.rows, peakHeapMB: peakHeap / 1048576, afterGcMB: afterGc.map(value => value / 1048576), sizeMB: fs.statSync(output).size / 1048576 }))
}

main().catch(error => { console.error(error); process.exit(1) })
