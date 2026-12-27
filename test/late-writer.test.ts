import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'node:child_process'
import * as fs from 'node:fs'
import * as os from 'node:os'
import * as path from 'node:path'

test('the writer loads the encryption code at the first password, and a failed load changes no file', () => {
    const root = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-late-'))
    try {
        const folder = path.join(root, 'out')
        const tempDir = path.join(root, 'temp')
        fs.mkdirSync(folder)
        fs.mkdirSync(tempDir)
        const child = spawnSync(process.execPath, [
            '-r', 'ts-node/register/transpile-only', path.join(__dirname, 'support', 'late-writer-child.ts'), folder, tempDir
        ], { encoding: 'utf8', cwd: path.join(__dirname, '..'), timeout: 120000 })
        assert.equal(child.status, 0, child.stderr)
        assert.deepEqual(JSON.parse(child.stdout.trim()), {
            atStart: [],
            afterPlain: [],
            message: 'the load failed',
            kept: true,
            files: [['plain.xlsx'], []],
            afterPassword: ['encrypted-sink', 'encryption-writer', 'cfb-writer', 'office-password']
        })
        assert.deepEqual(fs.readdirSync(tempDir), [])
    } finally {
        fs.rmSync(root, { recursive: true, force: true })
    }
})
