const fs = require('fs')
const os = require('os')
const path = require('path')
const { createXlsxWriter, readRows } = require('../../dist/index')

const rowCount = 100000
const batchSize = 10000
const runtime = typeof process.versions.bun === 'string' ? `Bun ${process.versions.bun}` : `Node ${process.versions.node}`
let peakRss = 0

function sampleRss() {
    const rss = process.memoryUsage().rss
    if (rss > peakRss) peakRss = rss
}

async function main() {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-bench-'))
    const file = path.join(folder, 'bench.xlsx')
    const writeStart = process.hrtime.bigint()
    const writer = createXlsxWriter(file)
    for (let start = 0; start < rowCount; start += batchSize) {
        const batch = []
        for (let index = start; index < start + batchSize; index++) {
            batch.push({ cells: [{ value: index }, { value: `Item ${index}` }, { value: (index % 997) / 10 }, { value: new Date(1700000000000 + index * 1000) }] })
        }
        await writer.writeRows(batch)
        sampleRss()
    }
    await writer.end()
    const writeMilliseconds = Number(process.hrtime.bigint() - writeStart) / 1e6

    const readStart = process.hrtime.bigint()
    let rows = 0
    for await (const row of readRows(file)) {
        if (++rows % 10000 === 0) sampleRss()
    }
    const readMilliseconds = Number(process.hrtime.bigint() - readStart) / 1e6
    sampleRss()
    fs.rmSync(folder, { recursive: true, force: true })
    if (rows !== rowCount) throw new Error(`read ${rows} rows, expected ${rowCount}`)

    const maxRss = typeof process.resourceUsage === 'function' ? process.resourceUsage().maxRSS * 1024 : 0
    const peak = Math.max(peakRss, maxRss)
    const line = `| ${runtime} | ${os.platform()} | ${rowCount} | ${writeMilliseconds.toFixed(0)} | ${readMilliseconds.toFixed(0)} | ${(peak / 1048576).toFixed(0)} |`
    console.log(line)
    if (process.env.GITHUB_STEP_SUMMARY) {
        const header = '| Runtime | OS | Rows | Write ms | Read ms | Peak RSS MB |\n|---|---|---|---|---|---|\n'
        fs.appendFileSync(process.env.GITHUB_STEP_SUMMARY, `${header}${line}\n`)
    }
}

main().catch(error => { console.error(error); process.exit(1) })
