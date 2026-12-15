const { spawnSync } = require('child_process')
const fs = require('fs')
const path = require('path')
const { readRows } = require('../../dist/index')

const root = path.join(__dirname, '..', '..')
const examplesDirectory = path.join(root, 'examples')
const outputDirectory = path.join(examplesDirectory, 'output')
const runsOnBun = typeof process.versions.bun === 'string'
const runnerArguments = runsOnBun ? [] : ['-r', 'ts-node/register/transpile-only']
const knownBadOutputs = new Set(['10-bad.xlsx'])

async function countRows(file) {
    let rows = 0
    for await (const row of readRows(file)) rows++
    return rows
}

function listOutput() {
    return fs.existsSync(outputDirectory) ? fs.readdirSync(outputDirectory) : []
}

async function main() {
    fs.rmSync(outputDirectory, { recursive: true, force: true })
    const names = fs.readdirSync(examplesDirectory).filter(name => /^\d\d-/.test(name)).sort()
    let failures = 0
    for (const name of names) {
        const before = new Set(listOutput())
        const result = spawnSync(process.execPath, [...runnerArguments, path.join(examplesDirectory, name, 'index.ts')], { cwd: root, encoding: 'utf8', timeout: 300000 })
        const created = listOutput().filter(file => !before.has(file))
        const problems = []
        if (result.status !== 0) problems.push(`exit code ${result.status}\n${result.stderr}`)
        if (created.length === 0) problems.push('no output file')
        for (const file of created) {
            if (!file.endsWith('.xlsx') || knownBadOutputs.has(file)) continue
            const rows = await countRows(path.join(outputDirectory, file))
            if (rows === 0) problems.push(`${file} has no rows`)
        }
        if (problems.length) {
            failures++
            console.error(`FAIL ${name}: ${problems.join('; ')}`)
        } else {
            console.log(`ok   ${name}: ${created.join(', ')}`)
        }
    }
    if (failures) process.exit(1)
}

main().catch(error => { console.error(error); process.exit(1) })
