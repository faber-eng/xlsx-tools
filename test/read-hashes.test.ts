import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as path from 'path'
import { computeReadHashes } from './support/read-hash-compute'

const hashFile = path.join(__dirname, 'support', 'read-hashes.json')

test('reader output over the read fixtures is unchanged', async () => {
    const actual = await computeReadHashes()
    if (process.env.UPDATE_READ_HASHES === '1') {
        fs.writeFileSync(hashFile, JSON.stringify(actual, null, 2) + '\n')
        return
    }
    const expected = JSON.parse(fs.readFileSync(hashFile, 'utf8')) as Record<string, string>
    const changed: string[] = []
    for (const key of Object.keys(expected)) {
        if (actual[key] !== expected[key]) changed.push(key)
    }
    for (const key of Object.keys(actual)) {
        if (!(key in expected)) changed.push(`${key} (new)`)
    }
    assert.deepEqual(changed, [])
})
