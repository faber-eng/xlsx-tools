import './support/own-temporary-folder'
import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { execFile } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { isBun } from './support/runtime'

const MAX_BUFFER_MEGABYTES = 12
const NO_BUN = isBun && 'Bun has no --max-old-space-size'
const child = path.join(__dirname, 'support', 'encrypted-write-memory-child.ts')

async function writeInSmallHeap(mode: string): Promise<{ megabytes: number, bytes: number }> {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'encrypted-write-memory-'))
    try {
        const file = path.join(folder, 'large.xlsx')
        const output = await new Promise<string>((resolve, reject) => {
            execFile(process.execPath, ['--max-old-space-size=64', '-r', 'ts-node/register/transpile-only', child, file, mode],
                { cwd: path.join(__dirname, '..') },
                (error, stdout, stderr) => error === null ? resolve(stdout) : reject(new Error(stderr.substring(0, 2000))))
        })
        const result = JSON.parse(output) as { megabytes: number, reads: number }
        assert.ok(result.reads > 100, `${result.reads} reads of the spool`)
        return { megabytes: result.megabytes, bytes: fs.statSync(file).size }
    } finally {
        fs.rmSync(folder, { recursive: true, force: true })
    }
}

test('1,000,000 rows with a password write with a heap of 64 MB and do not hold the package', { skip: NO_BUN }, async () => {
    const result = await writeInSmallHeap('stream')
    console.log(`file ${(result.bytes / 1048576).toFixed(1)} MB, kept buffers ${result.megabytes.toFixed(1)} MB`)
    assert.ok(result.bytes > 2 * MAX_BUFFER_MEGABYTES * 1048576, String(result.bytes))
    assert.ok(result.megabytes < MAX_BUFFER_MEGABYTES, `the writer keeps ${result.megabytes.toFixed(1)} MB of buffers`)
})

test('the same measure fails for a writer that holds the package', { skip: NO_BUN }, async () => {
    const result = await writeInSmallHeap('hold-package')
    assert.ok(result.megabytes > MAX_BUFFER_MEGABYTES, `${result.megabytes.toFixed(1)} MB`)
})
