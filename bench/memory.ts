import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { createStreamProcessor, createXlsxWriter } from '../index'

const rowCount = Number(process.argv[2] ?? 10000)
const api = process.argv[3] === 'writer' ? 'writer' : 'processor'
const outputPath = process.argv[4] ?? path.join(os.tmpdir(), `xlsx-tools-bench-${api}-${rowCount}.xlsx`)
const batchSize = 10000
const headerHtml = '<thead><tr><th style="background-color:#007bff;color:white" colspan="3">Users</th></tr>'
    + '<tr><th>ID</th><th>Name</th><th>Value</th></tr></thead>'

function bodyRows(start: number, end: number): string {
    let html = ''
    for (let index = start; index <= end; index++) {
        const background = index % 2 ? '#FF9E54' : '#ffffff'
        html += `<tr><td style="background-color:${background}">${index}</td>`
            + `<td style="background-color:${background}">Item ${index}</td>`
            + `<td style="background-color:${background}">${(index % 997).toFixed(2)}</td></tr>`
    }
    return html
}

async function runProcessor(sampleHeap: () => void) {
    const processor = createStreamProcessor(outputPath)
    processor.writeHeader(headerHtml)
    for (let start = 1; start <= rowCount; start += batchSize) {
        processor.writeChunk(bodyRows(start, Math.min(start + batchSize - 1, rowCount)))
        sampleHeap()
    }
    await processor.finalize()
}

async function runWriter(sampleHeap: () => void) {
    const writer = createXlsxWriter(outputPath)
    await writer.writeHeader(headerHtml)
    for (let start = 1; start <= rowCount; start += batchSize) {
        await writer.writeChunk(bodyRows(start, Math.min(start + batchSize - 1, rowCount)))
        sampleHeap()
    }
    await writer.end()
}

async function main() {
    let peakHeap = 0
    const sampleHeap = () => { peakHeap = Math.max(peakHeap, process.memoryUsage().heapUsed) }
    const sampler = setInterval(sampleHeap, 50)
    const startedAt = Date.now()

    await (api === 'writer' ? runWriter(sampleHeap) : runProcessor(sampleHeap))

    clearInterval(sampler)
    const result = {
        api,
        rows: rowCount,
        milliseconds: Date.now() - startedAt,
        peakRssMB: Math.round(process.resourceUsage().maxRSS / 1024),
        peakHeapMB: Math.round(peakHeap / 1048576),
        sizeMB: Number((fs.statSync(outputPath).size / 1048576).toFixed(2))
    }
    process.stdout.write(JSON.stringify(result) + '\n')
}

main().catch(error => {
    process.stderr.write(`${error}\n`)
    process.exit(1)
})
