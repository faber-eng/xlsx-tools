import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { execFile } from 'child_process'
import * as path from 'path'
import { isBun } from './support/runtime'

const child = path.join(__dirname, 'support', 'rich-text-memory-child.ts')

test('rows of 16,384 cells with two runs each fit in a small heap', { skip: isBun }, async () => {
    const output = await new Promise<string>((resolve, reject) => {
        execFile(process.execPath, ['--max-old-space-size=96', '-r', 'ts-node/register/transpile-only', child], { cwd: path.join(__dirname, '..') },
            (error, result, errors) => error === null ? resolve(result) : reject(new Error(errors.substring(0, 600))))
    })
    const { rows, held, kept } = JSON.parse(output) as { rows: number, held: number, kept: number }
    assert.equal(rows, 40)
    assert.ok(held < 24, `the width sample holds ${held.toFixed(1)} MB`)
    assert.ok(kept < 12, `after 40 rows the writer keeps ${kept.toFixed(1)} MB`)
})
