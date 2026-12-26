import './support/own-temporary-folder'
import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { execFile } from 'child_process'
import * as path from 'path'
import { isBun } from './support/runtime'

const child = path.join(__dirname, 'support', 'comments-memory-child.ts')

async function run(mode: string, heapMegabytes: number): Promise<{ comments: number, kept: number, peak?: number }> {
    const output = await new Promise<string>((resolve, reject) => {
        execFile(process.execPath, [`--max-old-space-size=${heapMegabytes}`, '-r', 'ts-node/register/transpile-only', child, mode], { cwd: path.join(__dirname, '..') },
            (error, result, errors) => error === null ? resolve(result) : reject(new Error(errors.substring(0, 600))))
    })
    return JSON.parse(output) as { comments: number, kept: number, peak?: number }
}

test('65,536 comments with long texts fit in a small heap', { skip: isBun }, async t => {
    const { comments, kept, peak } = await run('many', 48)
    t.diagnostic(`kept ${kept.toFixed(1)} MB, peak ${peak?.toFixed(0)} MB`)
    assert.equal(comments, 65536)
    assert.ok(kept < 16, `the writer keeps ${kept.toFixed(1)} MB`)
})

test('an author name does not hold the block that it came from', { skip: isBun }, async t => {
    const { kept } = await run('authors', 256)
    t.diagnostic(`kept ${kept.toFixed(1)} MB`)
    assert.ok(kept < 8, `the writer keeps ${kept.toFixed(1)} MB`)
})
