import './support/own-temporary-folder'
import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { execFile } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { createXlsxWriter } from '../index'
import { encrypted } from './support/build-encrypted'
import { isBun } from './support/runtime'

const ROWS = 1000000
const BATCH_ROWS = 10000
const MAX_BUFFER_MEGABYTES = 12
const child = path.join(__dirname, 'support', 'encrypted-memory-child.ts')

test('an encrypted file with 1,000,000 rows reads with a heap of 48 MB and does not hold the package', { skip: isBun && 'Bun has no --max-old-space-size' }, async () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'encrypted-memory-'))
    const plainPath = path.join(folder, 'plain.xlsx')
    const writer = createXlsxWriter(plainPath, { autoWidth: false })
    let seed = 1
    for (let start = 0; start < ROWS; start += BATCH_ROWS) {
        const rows = []
        for (let row = start; row < start + BATCH_ROWS; row++) {
            seed = (seed * 48271) % 2147483647
            rows.push({ cells: [{ value: row + 1 }, { value: `${seed.toString(36)}-${(seed * 31 % 2147483647).toString(36)}-${row}` }] })
        }
        await writer.writeRows(rows)
    }
    await writer.end()
    const file = path.join(folder, 'encrypted.xlsx')
    const plain = fs.readFileSync(plainPath)
    assert.ok(plain.length > 2 * MAX_BUFFER_MEGABYTES * 1048576, String(plain.length))
    fs.writeFileSync(file, encrypted(plain, 'secret', { spinCount: 1000 }))

    const output = await new Promise<string>((resolve, reject) => {
        execFile(process.execPath, ['--max-old-space-size=48', '-r', 'ts-node/register/transpile-only', child, file, 'secret'],
            { cwd: path.join(__dirname, '..') },
            (error, stdout, stderr) => error === null ? resolve(stdout) : reject(new Error(stderr.substring(0, 2000))))
    })
    const result = JSON.parse(output) as { rows: number, sum: number, megabytes: number }
    assert.equal(result.rows, ROWS)
    assert.equal(result.sum, ROWS * (ROWS + 1) / 2)
    console.log(`plain ${(plain.length / 1048576).toFixed(1)} MB, kept buffers ${result.megabytes.toFixed(1)} MB`)
    assert.ok(result.megabytes < MAX_BUFFER_MEGABYTES, `the reader keeps ${result.megabytes.toFixed(1)} MB of buffers`)
    fs.rmSync(folder, { recursive: true, force: true })
})
