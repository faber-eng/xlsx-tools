import './support/own-temporary-folder'
import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { execFile } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { createXlsxWriter } from '../index'
import { encrypted } from './support/build-encrypted'
import { buildEncryptedXls } from './support/build-encrypted-xls'
import { cell } from './support/build-xls'
import { isBun } from './support/runtime'

const ROWS = 1000000
const BATCH_ROWS = 10000
const MAX_BUFFER_MEGABYTES = 12
const XLS_ROWS = 65536
const XLS_COLUMNS = 60
const NO_BUN = isBun && 'Bun has no --max-old-space-size'
/** The child loads the built library. The TypeScript compiler of ts-node would take a large part of its heap. */
const library = path.join(__dirname, '..', 'dist', 'index.js')
const child = path.join(__dirname, 'support', 'encrypted-memory-child.js')

interface ChildResult {
    rows: number
    sum: number
    megabytes: number
}

async function readInSmallHeap(file: string): Promise<ChildResult> {
    const output = await new Promise<string>((resolve, reject) => {
        execFile(process.execPath, ['--max-old-space-size=48', '--expose-gc', child, library, file, 'secret'],
            (error, stdout, stderr) => error === null ? resolve(stdout) : reject(new Error(stderr.substring(0, 2000))))
    })
    return JSON.parse(output) as ChildResult
}

test('an encrypted .xls file with 65,536 rows reads with a heap of 48 MB and does not hold the stream', { skip: NO_BUN }, async () => {
    const records: Buffer[] = []
    for (let row = 0; row < XLS_ROWS; row++) {
        const values = []
        for (let column = 0; column < XLS_COLUMNS; column++) values.push({ rk: (row * 64 + column) * 4 + 2 })
        records.push(cell.number(row, 0, row + 1), cell.mulRk(row, 1, values))
    }
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'encrypted-memory-'))
    try {
        const file = path.join(folder, 'encrypted.xls')
        const built = buildEncryptedXls({ sheets: [{ name: 'Data', records }] }, 'secret', { kind: 'cryptoapi', keyBits: 128 }).file
        assert.ok(built.length > 2 * MAX_BUFFER_MEGABYTES * 1048576, String(built.length))
        fs.writeFileSync(file, built)
        const result = await readInSmallHeap(file)
        assert.equal(result.rows, XLS_ROWS)
        assert.equal(result.sum, XLS_ROWS * (XLS_ROWS + 1) / 2)
        console.log(`file ${(built.length / 1048576).toFixed(1)} MB, kept buffers ${result.megabytes.toFixed(1)} MB`)
        assert.ok(result.megabytes < MAX_BUFFER_MEGABYTES, `the reader keeps ${result.megabytes.toFixed(1)} MB of buffers`)
    } finally {
        fs.rmSync(folder, { recursive: true, force: true })
    }
})

test('an encrypted file with 1,000,000 rows reads with a heap of 48 MB and does not hold the package', { skip: NO_BUN }, async () => {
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

    const result = await readInSmallHeap(file)
    assert.equal(result.rows, ROWS)
    assert.equal(result.sum, ROWS * (ROWS + 1) / 2)
    console.log(`plain ${(plain.length / 1048576).toFixed(1)} MB, kept buffers ${result.megabytes.toFixed(1)} MB`)
    assert.ok(result.megabytes < MAX_BUFFER_MEGABYTES, `the reader keeps ${result.megabytes.toFixed(1)} MB of buffers`)
    fs.rmSync(folder, { recursive: true, force: true })
})
