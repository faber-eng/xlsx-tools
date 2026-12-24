import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { execFile } from 'child_process'
import * as path from 'path'
import { isBun } from './support/runtime'

const child = path.join(__dirname, 'support', 'kept-text-child.ts')
const MAX_KEPT_MEGABYTES = 8

function run(args: string[]): Promise<{ failed: boolean, output: string, errors: string }> {
    return new Promise(resolve => {
        execFile(process.execPath, ['--expose-gc', '--max-old-space-size=64', '-r', 'ts-node/register/transpile-only', child, ...args],
            { cwd: path.join(__dirname, '..'), maxBuffer: 1 << 24 },
            (error, output, errors) => resolve({ failed: error !== null, output, errors }))
    })
}

test('a short text that the reader keeps does not hold its 64 KiB block in memory', { skip: isBun, concurrency: 3 }, async t => {
    const names = JSON.parse((await run([])).output) as string[]
    assert.ok(names.length > 20)
    await Promise.all(names.map(name => t.test(name, async () => {
        const result = await run([name])
        assert.ok(!result.failed, `${name}: ${result.errors.substring(0, 600)}`)
        const { megabytes } = JSON.parse(result.output) as { megabytes: number }
        assert.ok(megabytes < MAX_KEPT_MEGABYTES, `${name} keeps ${megabytes.toFixed(1)} MB`)
    })))
})
