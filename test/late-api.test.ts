import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'node:child_process'
import * as fs from 'node:fs'
import * as os from 'node:os'
import * as path from 'node:path'
import * as library from '../index'

test('a program that only writes files loads no reader, template or conversion code, and a failed load changes no file', () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-late-'))
    try {
        const child = spawnSync(process.execPath, [
            '-r', 'ts-node/register/transpile-only', path.join(__dirname, 'support', 'late-api-child.ts'), folder
        ], { encoding: 'utf8', cwd: path.join(__dirname, '..'), timeout: 120000 })
        assert.equal(child.status, 0, child.stderr)
        assert.deepEqual(JSON.parse(child.stdout.trim()), {
            atStart: [],
            afterWrite: [],
            failures: Array(5).fill('the load failed'),
            kept: true,
            rows: 1,
            afterRead: ['xlsx-reader', 'zip-reader'],
            isTemplate: true,
            afterTemplate: ['xlsx-reader', 'zip-reader', 'template-writer']
        })
    } finally {
        fs.rmSync(folder, { recursive: true, force: true })
    }
})

test('the call that the README gives to a server loads all code of the reader and the templates', () => {
    const child = spawnSync(process.execPath, ['-r', 'ts-node/register/transpile-only', path.join(__dirname, 'support', 'late-api-child.ts'), 'warm-up'],
        { encoding: 'utf8', cwd: path.join(__dirname, '..'), timeout: 120000 })
    assert.equal(child.status, 0, child.stderr)
    assert.deepEqual(JSON.parse(child.stdout.trim()), { loadsAtTheCall: true, loadsLater: 0, rows: 1 })
})

test('the package has the public names of 0.36.0', () => {
    assert.deepEqual(Object.keys(library).filter(name => name !== '__esModule').sort(), [
        'ChartError', 'ConvertError', 'EXCEL_MAX_ROWS', 'FormulaValue', 'HtmlFragment', 'ImageError', 'SheetRowLimitError', 'TableToXlsx', 'TemplateError',
        'WorkbookLimitError', 'XlsxReadError', 'XlsxTemplate', 'XlsxTools', 'comment', 'convert', 'convertStream', 'convertToBuffer', 'convertToFile',
        'createCsvWriter', 'createStreamProcessor', 'createXlsxWriter', 'csvToXlsx', 'default', 'escapeHtml', 'formula', 'html', 'image', 'jsonToXlsx', 'link',
        'openTemplate', 'openWorkbook', 'readObjects', 'readRows', 'richText', 'xlsToXlsx', 'xlsxToCsv', 'xlsxToJson'
    ])
})

test('errors from the late code have the public classes, at the same moment as before', async () => {
    const missing = path.join(os.tmpdir(), 'xlsx-tools-no-such-file.xlsx')
    await assert.rejects(library.openWorkbook(Buffer.from('PK\u0003\u0004 not a zip')), library.XlsxReadError)
    await assert.rejects(library.openWorkbook(Buffer.alloc(0), { maxUncompressedBytes: -1 }), TypeError)
    const rows = library.readRows(missing)
    await assert.rejects(rows.toArray(), { name: 'XlsxReadError', code: 'IO' })
    await assert.rejects(library.openTemplate(Buffer.from('PK\u0003\u0004 not a zip')), library.XlsxReadError)
    await assert.rejects(library.csvToXlsx(Buffer.from('"' + 'a'.repeat(40000)), path.join(os.tmpdir(), 'xlsx-tools-no-output.xlsx')), library.ConvertError)
})
