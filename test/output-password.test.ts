import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import XlsxTools, { createStreamProcessor, createXlsxWriter, csvToXlsx, jsonToXlsx, openTemplate, xlsToXlsx } from '../index'

const TABLE = '<table><tr><td>1</td></tr></table>'

test('each function that writes a workbook refuses the option password and keeps the old file', async () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'output-password-'))
    try {
        const output = path.join(folder, 'output.xlsx')
        const source = path.join(folder, 'template.xlsx')
        const writer = createXlsxWriter(source)
        await writer.writeRows([{ cells: [{ value: '{{name}}' }] }])
        await writer.end()
        fs.writeFileSync(output, 'old')
        const template = await openTemplate(source)
        const writers: [string, (options: object) => unknown][] = [
            ['createXlsxWriter', options => createXlsxWriter(output, options)],
            ['csvToXlsx', options => csvToXlsx(Buffer.from('a\n1\n'), output, options)],
            ['jsonToXlsx', options => jsonToXlsx(Buffer.from('[{"a":1}]'), output, options)],
            ['xlsToXlsx', options => xlsToXlsx(source, output, options)],
            ['convert', options => XlsxTools.convert(TABLE, output, options)],
            ['convertToFile', options => XlsxTools.convertToFile(TABLE, output, options)],
            ['convertToBuffer', options => XlsxTools.convertToBuffer(TABLE, options)],
            ['convertStream', options => XlsxTools.convertStream(TABLE, output, options)],
            ['createStreamProcessor', options => createStreamProcessor(output, options)],
            ['createWriter', options => template.createWriter(output, options)]
        ]
        for (const [name, write] of writers) {
            for (const password of ['secret', '', null]) {
                await assert.rejects(async () => write({ password }), error => {
                    assert.ok(error instanceof TypeError, name)
                    assert.match(error.message, /password/, name)
                    assert.doesNotMatch(error.message, /secret/, name)
                    return true
                }, name)
            }
            assert.equal(fs.readFileSync(output, 'utf8'), 'old', name)
        }
        await template.close()
        assert.deepEqual(fs.readdirSync(folder).sort(), ['output.xlsx', 'template.xlsx'])
        await csvToXlsx(Buffer.from('a\n1\n'), output, { password: undefined } as object)
        assert.equal(fs.readFileSync(output).toString('latin1', 0, 2), 'PK')
    } finally {
        fs.rmSync(folder, { recursive: true, force: true })
    }
})
