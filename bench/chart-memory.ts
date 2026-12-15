import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { createXlsxWriter } from '../index'

const rowCount = Number(process.argv[2] ?? 200000)
const chartCount = Number(process.argv[3] ?? 4)
const output = process.argv[4] ?? path.join(os.tmpdir(), 'xlsx-tools-chart-memory.xlsx')
const batchSize = 1000

async function main(): Promise<void> {
    const gc = (global as { gc?: () => void }).gc
    const afterGc: number[] = []
    let peakHeap = 0
    let peakRss = 0
    const started = process.hrtime.bigint()
    const writer = createXlsxWriter(output)
    await writer.writeHeader('<tr><th>Id</th><th>Name</th><th>Amount</th><th>Cost</th></tr>')
    for (let start = 0; start < rowCount; start += batchSize) {
        const batch = []
        for (let index = start; index < Math.min(start + batchSize, rowCount); index++) {
            batch.push({ cells: [{ value: index }, { value: `Item ${index}` }, { value: index * 1.5 }, { value: index % 977 }] })
        }
        await writer.writeRows(batch)
        const usage = process.memoryUsage()
        peakHeap = Math.max(peakHeap, usage.heapUsed)
        peakRss = Math.max(peakRss, usage.rss)
        if ((start / batchSize) % 20 === 0 && gc) {
            gc()
            afterGc.push(process.memoryUsage().heapUsed)
        }
    }
    const types = ['column', 'line', 'bar', 'pie'] as const
    for (let index = 0; index < chartCount; index++) {
        const type = types[index % types.length]
        await writer.addChart({
            type, cell: `F${2 + index * 20}`, categories: 'A',
            series: type === 'pie' ? [{ values: 'C' }] : [{ values: 'C' }, { values: 'D' }], title: `Chart ${index + 1}`
        })
    }
    const result = await writer.end()
    const milliseconds = Number(process.hrtime.bigint() - started) / 1e6
    console.log(JSON.stringify({
        rows: result.rows, charts: chartCount, milliseconds, peakHeapMB: peakHeap / 1048576, peakRssMB: peakRss / 1048576,
        afterGcMB: afterGc.map(value => value / 1048576), sizeMB: fs.statSync(output).size / 1048576
    }))
}

main().catch(error => { console.error(error); process.exit(1) })
