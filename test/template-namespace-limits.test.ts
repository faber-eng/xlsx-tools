import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'node:child_process'
import * as fs from 'node:fs'
import * as os from 'node:os'
import * as path from 'node:path'
import { openTemplate, XlsxReadError } from '../index'
import { buildXlsx } from './support/build-xlsx'
import { nestedNamespaceTemplate } from './support/namespace-probe'

const PART = 'xl/worksheets/sheet1.xml'
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

test('more than 1,024 namespace declarations in one element is a LIMIT error at open', async () => {
    await assert.rejects(openTemplate(nestedNamespaceTemplate(1, 1025)), (error: XlsxReadError) =>
        error.code === 'LIMIT' && error.message === `${PART} has an element with more than 1024 namespace declarations`)
    const template = await openTemplate(nestedNamespaceTemplate(1, 1023))
    await template.close()
})

test('more than 1,024 namespace declarations in scope in nested elements is a LIMIT error at open', async () => {
    await assert.rejects(openTemplate(nestedNamespaceTemplate(11, 100)), (error: XlsxReadError) =>
        error.code === 'LIMIT' && error.message === `${PART} has more than 1024 namespace declarations in scope`)
    const template = await openTemplate(nestedNamespaceTemplate(10, 102))
    await template.close()
})

test('more than 1,048,576 characters of namespace declarations in scope is a LIMIT error at open', async () => {
    const nested = (addressCharacters: number): Buffer => {
        let open = ''
        let close = ''
        for (let index = 0; index < 5; index++) {
            open += `<ext${index} xmlns:p${index}="urn:${'a'.repeat(addressCharacters)}">`
            close = `</ext${index}>${close}`
        }
        return buildXlsx(`<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{{key}}</t></is></c></row></sheetData><extLst>${open}${close}</extLst></worksheet>`)
    }
    await assert.rejects(openTemplate(nested(230000)), (error: XlsxReadError) =>
        error.code === 'LIMIT' && error.message === `${PART} has more than 1048576 characters of namespace declarations in scope`)
    const template = await openTemplate(nested(200000))
    await template.close()
})

test('an element name longer than 1,024 characters is a LIMIT error at open', async () => {
    const named = (characters: number): Buffer => {
        const name = 'n'.repeat(characters)
        return buildXlsx(`<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{{key}}</t></is></c></row></sheetData><extLst><${name}></${name}></extLst></worksheet>`)
    }
    await assert.rejects(openTemplate(named(1025)), (error: XlsxReadError) =>
        error.code === 'LIMIT' && error.message === `${PART} has an element name longer than 1024 characters`)
    const template = await openTemplate(named(1024))
    await template.close()
})

test('50 nested elements with 20,000 namespace declarations each stop fast with a 64 MB heap limit', () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'namespace-probe-'))
    try {
        const source = path.join(folder, 'probe.xlsx')
        fs.writeFileSync(source, nestedNamespaceTemplate(50, 20000))
        const library = path.join(__dirname, '..', 'dist', 'index.js')
        const child = spawnSync(process.versions.bun === undefined ? process.execPath : 'node', [
            '--max-old-space-size=64', '--expose-gc', path.join(__dirname, 'support', 'namespace-probe-child.js'), library, source
        ], { encoding: 'utf8', timeout: 60000 })
        assert.equal(child.status, 0, child.stderr)
        const result = JSON.parse(child.stdout.trim().split('\n').pop() as string)
        assert.equal(result.code, 'LIMIT', result.message)
        assert.ok(result.cpuMs < 1500, `${result.cpuMs} ms of CPU`)
        assert.ok(result.rssMB < 80, `${result.rssMB} MB of memory`)
    } finally {
        fs.rmSync(folder, { recursive: true, force: true })
    }
})
