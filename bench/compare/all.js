const { execFileSync } = require('child_process')
const path = require('path')

const isBun = typeof process.versions.bun === 'string'
const scenarios = [
    { name: 'Plain (other libraries write no styles)', libraries: ['ours', 'sheetjs', 'exceljs'] },
    { name: 'Styled (border, fill and alignment on each cell)', libraries: ['ours', 'xlsx-js-style', 'exceljs-styled'] }
]
const plans = [
    { rows: 100000, runs: 3 },
    { rows: 1000000, runs: 3 }
]

function median(values) {
    const sorted = [...values].sort((a, b) => a - b)
    return sorted[Math.floor(sorted.length / 2)]
}

function runOnce(library, rows, heapLimit) {
    const args = heapLimit ? [`--max-old-space-size=${heapLimit}`] : []
    args.push(path.join(__dirname, 'run.js'), library, String(rows))
    try {
        return JSON.parse(execFileSync(process.execPath, args, { encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'] }).trim())
    } catch {
        return { error: 'out of memory or crash' }
    }
}

const cache = new Map()
function measure(library, rows, runs) {
    const key = `${library}:${rows}`
    if (cache.has(key)) return cache.get(key)
    const seconds = []
    const memory = []
    let size = 0
    let error
    for (let run = 0; run < runs; run++) {
        const result = runOnce(library, rows)
        if (result.error) {
            error = result.error
            break
        }
        seconds.push(result.seconds)
        memory.push(result.peakRssMB)
        size = result.sizeMB
    }
    const summary = error ? { error } : { seconds: median(seconds), memory: median(memory), size }
    cache.set(key, summary)
    return summary
}

console.log(isBun ? `Bun ${process.versions.bun}` : `Node.js ${process.version}`)
for (const scenario of scenarios) {
    console.log('')
    console.log(`### ${scenario.name}`)
    console.log('')
    console.log('| Rows | Library | Time | Peak memory | File size |')
    console.log('|---|---|---|---|---|')
    for (const plan of plans) {
        for (const library of scenario.libraries) {
            const result = measure(library, plan.rows, plan.runs)
            const rows = plan.rows.toLocaleString('en-US')
            if (result.error) console.log(`| ${rows} | ${library} | ${result.error} | | |`)
            else console.log(`| ${rows} | ${library} | ${result.seconds.toFixed(1)} s | ${result.memory} MB | ${result.size} MB |`)
        }
    }
}

if (!isBun) {
    console.log('')
    console.log('1,000,000 rows with --max-old-space-size=64:')
    for (const library of ['ours', 'sheetjs', 'exceljs', 'xlsx-js-style', 'exceljs-styled']) {
        const result = runOnce(library, 1000000, 64)
        console.log(`- ${library}: ${result.error ?? `${result.seconds} s, ${result.peakRssMB} MB peak`}`)
    }
}
