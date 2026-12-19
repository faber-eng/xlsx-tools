import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { openTemplate } from '../index'
import { fullTemplate, twoAreaTemplate } from '../test/support/build-template'

const rowCount = Number(process.argv[2] ?? 200000)
const output = process.argv[3] ?? path.join(os.tmpdir(), 'xlsx-tools-template-memory.xlsx')
const twoAreas = process.argv[4] === 'two'
const batchSize = 1000

async function main(): Promise<void> {
    const gc = (global as { gc?: () => void }).gc
    const afterGc: number[] = []
    let peakHeap = 0
    const template = await openTemplate(twoAreas ? twoAreaTemplate() : fullTemplate(), twoAreas ? {} : { area: { sheet: 'Data', cell: 'A5' } })
    const writer = template.createWriter(output, twoAreas ? {} : { values: { customer: 'PT Maju' } })
    const areaRows = twoAreas ? rowCount / 2 : rowCount
    const names = twoAreas ? ['sales', 'costs'] : ['']
    for (let area = 0; area < names.length; area++) {
        const target = twoAreas ? writer.area(names[area]) : writer
        for (let start = 0; start < areaRows; start += batchSize) {
            const batch = []
            for (let index = start; index < Math.min(start + batchSize, areaRows); index++) {
                batch.push(twoAreas ? { item: `Item ${index}`, amount: index % 977 } : { date: 45000 + (index % 300), item: `Item ${index}`, qty: index % 977 })
            }
            await target.writeObjects(batch)
            peakHeap = Math.max(peakHeap, process.memoryUsage().heapUsed)
            if ((start / batchSize) % 20 === 0 && gc) {
                gc()
                afterGc.push(process.memoryUsage().heapUsed)
            }
        }
    }
    const result = await writer.end()
    await template.close()
    console.log(JSON.stringify({ rows: result.areas.reduce((total, area) => total + area.rows, 0), peakHeapMB: peakHeap / 1048576, afterGcMB: afterGc.map(value => value / 1048576), sizeMB: fs.statSync(output).size / 1048576 }))
}

main().catch(error => { console.error(error); process.exit(1) })
