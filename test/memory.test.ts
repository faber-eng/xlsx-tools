import { before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-memory-test')
const heapLimitMB = 48
const rowCount = 200000

before(() => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'bench', 'memory.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
})

for (const api of ['processor', 'writer'] as const) {
    test(`${api}: ${rowCount} styled rows complete with a ${heapLimitMB} MB heap limit`, () => {
        const output = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-memory-')), `${api}.xlsx`)
        const child = spawnSync(process.execPath, [
            `--max-old-space-size=${heapLimitMB}`,
            path.join(compiledDirectory, 'bench', 'memory.js'), String(rowCount), api, output
        ], { encoding: 'utf8', timeout: 120000 })

        assert.equal(child.status, 0, child.stderr)
        const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
        assert.equal(result.rows, rowCount)
        assert.ok(fs.statSync(output).size > 0)
    })
}
