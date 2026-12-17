import { openWorkbook } from '../index'

const file = process.argv[2]
const mode = process.argv[3] === 'slow' ? 'slow' : 'fast'
const encoding = process.argv[4] === undefined || process.argv[4] === '' ? undefined : process.argv[4]
const sampleEvery = 25000

async function main(): Promise<void> {
    const gc = (global as { gc?: () => void }).gc
    let peakHeap = 0
    const timer = setInterval(() => { peakHeap = Math.max(peakHeap, process.memoryUsage().heapUsed) }, 10)
    const afterGc: number[] = []
    let rows = 0
    let cells = 0
    const workbook = await openWorkbook(file, { encoding })
    try {
        for (let sheet = 0; sheet < workbook.sheets.length; sheet++) {
            for await (const row of workbook.rows(sheet)) {
                rows++
                cells += row.values.length
                if (rows % 1000 === 0) peakHeap = Math.max(peakHeap, process.memoryUsage().heapUsed)
                if (rows % sampleEvery === 0 && gc) {
                    gc()
                    afterGc.push(process.memoryUsage().heapUsed)
                }
                if (mode === 'slow' && rows % 5000 === 0) await new Promise(resolve => setTimeout(resolve, 2))
            }
        }
    } finally {
        await workbook.close()
        clearInterval(timer)
    }
    console.log(JSON.stringify({ sheets: workbook.sheets.length, rows, cells, peakHeapMB: peakHeap / 1048576, afterGcMB: afterGc.map(value => value / 1048576) }))
}

main().catch(error => { console.error(error); process.exit(1) })
