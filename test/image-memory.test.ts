import { before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'

const repositoryRoot = path.join(__dirname, '..')
const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-image-memory-test')
const heapLimitMB = 48
const rowCount = 200000
const imageEvery = 10
const distinctImages = 5000

before(() => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'bench', 'image-memory.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
})

test(`${rowCount} rows with 20,000 pictures complete with a ${heapLimitMB} MB heap limit and no image bytes in memory`, () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-image-memory-'))
    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${heapLimitMB}`, '--expose-gc',
        path.join(compiledDirectory, 'bench', 'image-memory.js'), String(rowCount), String(imageEvery), String(distinctImages), path.join(folder, 'out.xlsx')
    ], { encoding: 'utf8', timeout: 240000, env: { ...process.env, TMPDIR: folder, TEMP: folder, TMP: folder } })
    assert.equal(child.status, 0, child.stderr)
    const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
    assert.equal(result.rows, rowCount + 1)
    assert.equal(result.images, rowCount / imageEvery)
    assert.equal(result.skippedImages, 0)
    const steady = (result.afterGcMB as number[]).slice(1)
    assert.ok(steady.length >= 4, `only ${steady.length} samples`)
    assert.ok(Math.max(...steady) - Math.min(...steady) < 4, `heap changed from ${Math.min(...steady)} to ${Math.max(...steady)} MB`)
    assert.deepEqual(fs.readdirSync(folder), ['out.xlsx'])
})
