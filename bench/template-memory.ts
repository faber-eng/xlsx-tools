import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Writable } from 'stream'
import { openTemplate } from '../index'
import { fullTemplate, twoAreaTemplate } from '../test/support/build-template'

const rowCount = Number(process.argv[2] ?? 200000)
const output = process.argv[3] ?? path.join(os.tmpdir(), 'xlsx-tools-template-memory.xlsx')
const mode = process.argv[4]
const twoAreas = mode === 'two'
const slow = mode === 'slow'
const batchSize = 1000
const stallMilliseconds = 400
const queueLimitBytes = 16384

class SlowDestination extends Writable {
    writes = 0
    bytes = 0
    maxBuffered = 0
    stalled = false
    submittedAtStall = -1
    submittedAfterStall = -1

    constructor(private readonly stallAtRows: number, private readonly submitted: () => number) {
        super({ highWaterMark: queueLimitBytes })
    }

    _write(chunk: Buffer, _encoding: BufferEncoding, callback: (error?: Error | null) => void): void {
        this.writes++
        this.bytes += chunk.length
        this.maxBuffered = Math.max(this.maxBuffered, this.writableLength)
        if (!this.stalled && this.submitted() >= this.stallAtRows) {
            this.stalled = true
            this.submittedAtStall = this.submitted()
            setTimeout(() => {
                this.submittedAfterStall = this.submitted()
                callback()
            }, stallMilliseconds)
        } else {
            callback()
        }
    }
}

async function main(): Promise<void> {
    const gc = (global as { gc?: () => void }).gc
    const afterGc: number[] = []
    let peakHeap = 0
    const template = await openTemplate(twoAreas ? twoAreaTemplate() : fullTemplate(), twoAreas ? {} : { area: { sheet: 'Data', cell: 'A5' } })
    let submitted = 0
    const destination = slow ? new SlowDestination(rowCount / 2, () => submitted) : undefined
    const writer = template.createWriter(destination ?? output, twoAreas ? {} : { values: { customer: 'PT Maju' } })
    const areaRows = twoAreas ? rowCount / 2 : rowCount
    const names = twoAreas ? ['sales', 'costs'] : ['']
    for (let area = 0; area < names.length; area++) {
        const target = twoAreas ? writer.area(names[area]) : writer
        for (let start = 0; start < areaRows; start += batchSize) {
            const batch = []
            for (let index = start; index < Math.min(start + batchSize, areaRows); index++) {
                batch.push(twoAreas ? { item: `Item ${index}`, amount: index % 977 } : { date: 45000 + (index % 300), item: `Item ${index}`, qty: index % 977 })
            }
            submitted += batch.length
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
    console.log(JSON.stringify({ rows: result.areas.reduce((total, area) => total + area.rows, 0), peakHeapMB: peakHeap / 1048576, afterGcMB: afterGc.map(value => value / 1048576), sizeMB: destination ? destination.bytes / 1048576 : fs.statSync(output).size / 1048576,
        maxBuffered: destination?.maxBuffered ?? 0, submittedAtStall: destination?.submittedAtStall ?? -1, submittedAfterStall: destination?.submittedAfterStall ?? -1 }))
}

main().catch(error => { console.error(error); process.exit(1) })
