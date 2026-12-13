const { execFileSync } = require('child_process')
const path = require('path')

const libraries = ['ours', 'sheetjs', 'exceljs']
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
        return { error: 'out of memory' }
    }
}

console.log(`Node.js ${process.version}`)
console.log('| Rows | Library | Time | Peak memory | File size |')
console.log('|---|---|---|---|---|')
for (const plan of plans) {
    for (const library of libraries) {
        const seconds = []
        const memory = []
        let size = 0
        for (let run = 0; run < plan.runs; run++) {
            const result = runOnce(library, plan.rows)
            seconds.push(result.seconds)
            memory.push(result.peakRssMB)
            size = result.sizeMB
        }
        console.log(`| ${plan.rows.toLocaleString('en-US')} | ${library} | ${median(seconds).toFixed(1)} s | ${median(memory)} MB | ${size} MB |`)
    }
}

console.log('')
console.log('1,000,000 rows with --max-old-space-size=64:')
for (const library of libraries) {
    const result = runOnce(library, 1000000, 64)
    console.log(`- ${library}: ${result.error ?? `${result.seconds} s, ${result.peakRssMB} MB peak`}`)
}
