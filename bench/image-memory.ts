import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { createXlsxWriter } from '../index'
import { colorPng } from '../test/support/real-image'

const rowCount = Number(process.argv[2] ?? 200000)
const imageEvery = Number(process.argv[3] ?? 10)
const distinctImages = Number(process.argv[4] ?? 5000)
const output = process.argv[5] ?? path.join(os.tmpdir(), 'xlsx-tools-image-memory.xlsx')
const batchSize = 1000

async function main(): Promise<void> {
    const pictures: Buffer[] = []
    for (let index = 0; index < distinctImages; index++) pictures.push(colorPng(6, 6, index & 255, (index >> 8) & 255, 90))
    const gc = (global as { gc?: () => void }).gc
    const afterGc: number[] = []
    let peakHeap = 0
    let placed = 0
    const writer = createXlsxWriter(output)
    await writer.writeHeader('<tr><th>Id</th><th>Name</th><th>Picture</th></tr>')
    for (let start = 0; start < rowCount; start += batchSize) {
        const batch = []
        for (let index = start; index < Math.min(start + batchSize, rowCount); index++) {
            const cell: { value: string, image?: { source: Buffer } } = { value: '' }
            if (index % imageEvery === 0) {
                const picture = pictures[placed % distinctImages]
                cell.image = { source: placed % 2 === 0 ? picture : Buffer.from(picture) }
                placed++
            }
            batch.push({ cells: [{ value: index }, { value: `Item ${index}` }, cell] })
        }
        await writer.writeRows(batch)
        peakHeap = Math.max(peakHeap, process.memoryUsage().heapUsed)
        if ((start / batchSize) % 20 === 0 && gc) {
            gc()
            afterGc.push(process.memoryUsage().heapUsed)
        }
    }
    const result = await writer.end()
    console.log(JSON.stringify({
        rows: result.rows, images: result.images, skippedImages: result.skippedImages, peakHeapMB: peakHeap / 1048576,
        afterGcMB: afterGc.map(value => value / 1048576), sizeMB: fs.statSync(output).size / 1048576
    }))
}

main().catch(error => { console.error(error); process.exit(1) })
