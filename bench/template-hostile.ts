import * as fs from 'fs'
import { openTemplate } from '../index'

const [input, output, rowsArgument] = process.argv.slice(2)
const rowCount = Number(rowsArgument)
const batchSize = 1000

async function main(): Promise<void> {
    const gc = (global as { gc?: () => void }).gc as () => void
    const afterGc: number[] = []
    let peakHeap = 0
    const timer = setInterval(() => { peakHeap = Math.max(peakHeap, process.memoryUsage().heapUsed) }, 5)
    const sample = (): void => {
        gc()
        afterGc.push(process.memoryUsage().heapUsed / 1048576)
    }
    try {
        sample()
        const template = await openTemplate(input)
        sample()
        const writer = template.createWriter(output)
        for (let start = 0; start < rowCount; start += batchSize) {
            const batch = []
            for (let index = start; index < Math.min(start + batchSize, rowCount); index++) batch.push({ item: `Item ${index}`, qty: index % 977 })
            await writer.writeObjects(batch)
            if ((start / batchSize) % 5 === 0) sample()
        }
        const result = await writer.end()
        sample()
        await template.close()
        console.log(JSON.stringify({ rows: result.rows, firstRow: result.firstRow, lastRow: result.lastRow, movedRows: result.movedRows, afterGcMB: afterGc, peakHeapMB: peakHeap / 1048576, sizeMB: fs.statSync(output).size / 1048576 }))
    } catch (error) {
        const failure = error as { name: string, code?: string, message: string }
        console.log(JSON.stringify({ error: { name: failure.name, code: failure.code, message: failure.message.substring(0, 300) }, afterGcMB: afterGc, peakHeapMB: peakHeap / 1048576 }))
    } finally {
        clearInterval(timer)
    }
}

main().catch(error => { console.error(error); process.exit(1) })
