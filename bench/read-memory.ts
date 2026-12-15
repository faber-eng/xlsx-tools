import { readRows } from '../index'

const file = process.argv[2]
const mode = process.argv[3] === 'slow' ? 'slow' : 'fast'
const formulas = process.argv[4] === 'formulas'
const sampleEvery = Number(process.argv[5] ?? 25000)

async function main(): Promise<void> {
    let rows = 0
    let peakHeap = 0
    const afterGc: number[] = []
    const gc = (global as { gc?: () => void }).gc
    for await (const row of readRows(file, { formulas })) {
        rows++
        if (row.values.length === 0) throw new Error('empty row')
        if (rows % 1000 === 0) peakHeap = Math.max(peakHeap, process.memoryUsage().heapUsed)
        if (rows % sampleEvery === 0 && gc) {
            gc()
            afterGc.push(process.memoryUsage().heapUsed)
        }
        if (mode === 'slow' && rows % 500 === 0) await new Promise(resolve => setTimeout(resolve, 2))
    }
    console.log(JSON.stringify({ rows, peakHeapMB: peakHeap / 1048576, afterGcMB: afterGc.map(value => value / 1048576) }))
}

main().catch(error => { console.error(error); process.exit(1) })
