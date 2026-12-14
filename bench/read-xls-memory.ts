import { openWorkbook } from '../index'

const file = process.argv[2]
const mode = process.argv[3] === 'slow' ? 'slow' : 'fast'
const sampleEvery = 25000

async function main(): Promise<void> {
    let rows = 0
    let peakHeap = 0
    const afterGc: number[] = []
    const gc = (global as { gc?: () => void }).gc
    const workbook = await openWorkbook(file)
    try {
        for (const sheet of workbook.sheets) {
            for await (const row of workbook.rows(sheet.index)) {
                rows++
                if (row.values.length === 0) throw new Error('empty row')
                if (rows % 1000 === 0) peakHeap = Math.max(peakHeap, process.memoryUsage().heapUsed)
                if (rows % sampleEvery === 0 && gc) {
                    gc()
                    afterGc.push(process.memoryUsage().heapUsed)
                }
                if (mode === 'slow' && rows % 500 === 0) await new Promise(resolve => setTimeout(resolve, 2))
            }
        }
    } finally {
        await workbook.close()
    }
    console.log(JSON.stringify({ rows, peakHeapMB: peakHeap / 1048576, afterGcMB: afterGc.map(value => value / 1048576) }))
}

main().catch(error => { console.error(error); process.exit(1) })
