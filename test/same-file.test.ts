import { after, test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import realFs from 'fs'
import * as os from 'os'
import * as path from 'path'
import ExcelConverter, { createCsvWriter, createXlsxWriter, csvToXlsx, jsonToXlsx, openTemplate, xlsToXlsx, xlsxToCsv, xlsxToJson } from '../index'
import { simpleTemplate } from './support/build-template'
import { buildXls, cell } from './support/build-xls'
import { xlsxFromRows } from './support/convert-helpers'
import { isBun } from './support/runtime'
import { isSameFile } from '../src/same-file'

const folder = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-same-file-')))
const startFolder = process.cwd()

after(() => {
    process.chdir(startFolder)
    fs.rmSync(folder, { recursive: true, force: true })
})

function csvBytes(): Buffer {
    let text = 'id,name\n'
    for (let row = 0; row < 20000; row++) text += `${row},name ${row}\n`
    return Buffer.from(text)
}

function jsonBytes(): Buffer {
    const records: object[] = []
    for (let row = 0; row < 20000; row++) records.push({ id: row, name: `name ${row}` })
    return Buffer.from(JSON.stringify(records))
}

type Conversion = (source: string | fs.ReadStream, destination: string) => Promise<unknown>

const conversions: { name: string, bytes: () => Buffer | Promise<Buffer>, run: Conversion }[] = [
    { name: 'csvToXlsx', bytes: csvBytes, run: (source, destination) => csvToXlsx(source, destination) },
    { name: 'jsonToXlsx', bytes: jsonBytes, run: (source, destination) => jsonToXlsx(source, destination) },
    { name: 'xlsToXlsx', bytes: () => buildXls({ sheets: [{ name: 'One', records: [cell.number(0, 0, 1)] }] }), run: (source, destination) => xlsToXlsx(source, destination) },
    { name: 'xlsxToCsv', bytes: () => xlsxFromRows([['id'], [1]]), run: (source, destination) => xlsxToCsv(source, destination) },
    { name: 'xlsxToJson', bytes: () => xlsxFromRows([['id'], [1]]), run: (source, destination) => xlsxToJson(source, destination) }
]

function tryLink(make: () => void): boolean {
    try {
        make()
        return true
    } catch {
        return false
    }
}

function spellings(file: string): string[] {
    const list = [file, path.relative(process.cwd(), file), path.join(path.dirname(file), '.', path.basename(file))]
    if (process.platform === 'win32') list.push(file.toUpperCase())
    if (tryLink(() => fs.linkSync(file, `${file}.hard`))) list.push(`${file}.hard`)
    if (tryLink(() => fs.symlinkSync(file, `${file}.soft`))) list.push(`${file}.soft`)
    return list
}

for (const { name, bytes, run } of conversions) {
    test(`${name} refuses its input as the output and does not change it`, async () => {
        const file = path.join(folder, `${name}.input`)
        const original = await bytes()
        fs.writeFileSync(file, original)
        for (const output of spellings(file)) {
            await assert.rejects(run(file, output), (error: Error & { code?: string }) => {
                assert.equal(error.name, 'ConvertError')
                assert.equal(error.code, 'BAD_OPTION')
                assert.match(error.message, /The input and the output are the same file: .*Use another output file\./)
                return true
            }, output)
            assert.ok(fs.readFileSync(file).equals(original), output)
        }
        const stream = fs.createReadStream(file)
        await assert.rejects(run(stream, file), /are the same file/)
        stream.destroy()
        if (!isBun) {
            const buffered = fs.createReadStream(Buffer.from(file))
            await assert.rejects(run(buffered, file), /are the same file/)
            buffered.destroy()
        }
        const opened = fs.createReadStream('', { fd: fs.openSync(file, 'r') })
        await assert.rejects(run(opened, file), /are the same file/)
        opened.destroy()
        assert.ok(fs.readFileSync(file).equals(original))
    })

    test(`${name} writes to a new file and to an existing different file`, async () => {
        const file = path.join(folder, `${name}.other`)
        const original = await bytes()
        fs.writeFileSync(file, original)
        const output = path.join(folder, `${name}.output`)
        await run(file, output)
        await run(file, output)
        assert.ok(fs.statSync(output).size > 0)
        assert.ok(fs.readFileSync(file).equals(original))
    })
}

test('a template refuses its own file as the output', async () => {
    const file = path.join(folder, 'template.xlsx')
    fs.writeFileSync(file, await simpleTemplate())
    const original = fs.readFileSync(file)
    const template = await openTemplate(file)
    try {
        for (const output of spellings(file)) {
            assert.throws(() => template.createWriter(output), { name: 'XlsxReadError', code: 'IO', message: /The output is the template file/ }, output)
            assert.ok(fs.readFileSync(file).equals(original))
        }
    } finally {
        await template.close()
    }
})

test('a template refuses an output that becomes its own file before the first row', async context => {
    const file = path.join(folder, 'late.xlsx')
    fs.writeFileSync(file, await simpleTemplate())
    const original = fs.readFileSync(file)
    const output = path.join(folder, 'late-output.xlsx')
    const template = await openTemplate(file)
    try {
        const writer = template.createWriter(output)
        if (!tryLink(() => fs.linkSync(file, output))) return context.skip('no hard links here')
        await assert.rejects(async () => {
            await writer.writeObjects([{ name: 'a' }])
            await writer.end()
        }, /The output is the template file/)
        assert.ok(fs.readFileSync(file).equals(original))
    } finally {
        await template.close()
    }
})

test('isSameFile is false for a missing file, a folder and two files with the same bytes', () => {
    const first = path.join(folder, 'first')
    const second = path.join(folder, 'second')
    fs.writeFileSync(first, 'same')
    fs.writeFileSync(second, 'same')
    assert.equal(isSameFile(first, first), true)
    assert.equal(isSameFile(first, second), false)
    assert.equal(isSameFile(first, path.join(folder, 'missing')), false)
    assert.equal(isSameFile(folder, folder), false)
    if (process.platform !== 'win32') assert.equal(isSameFile('/dev/null', '/dev/null'), false)
})

test('isSameFile compares the real paths when the file system gives the inode 0', context => {
    const first = path.join(folder, 'zero-first')
    const second = path.join(folder, 'zero-second')
    fs.writeFileSync(first, 'a')
    fs.writeFileSync(second, 'b')
    const realStat = fs.statSync
    context.mock.method(realFs, 'statSync', (file: string, options: { bigint: true }) => {
        const result = realStat(file, options)
        result.ino = 0n
        return result
    })
    assert.equal(isSameFile(first, second), false)
    assert.equal(isSameFile(first, path.join(folder, '.', 'zero-first')), true)
})

test('an abort after a change of the working folder deletes only the file of the writer', async () => {
    const mine = path.join(folder, 'mine')
    const other = path.join(folder, 'other')
    fs.mkdirSync(mine)
    fs.mkdirSync(other)
    const starts: { name: string, start: () => Promise<() => Promise<void>> }[] = [
        { name: 'out.xlsx', start: async () => {
            const writer = createXlsxWriter('out.xlsx')
            await writer.writeRows([{ cells: [{ value: 1 }] }])
            return () => writer.abort()
        } },
        { name: 'out.csv', start: async () => {
            const writer = createCsvWriter('out.csv')
            await writer.addRow([1])
            return () => writer.abort()
        } },
        { name: 'stream.xlsx', start: async () => {
            const processor = ExcelConverter.createStreamProcessor('stream.xlsx')
            processor.writeHeader('<tr><th>a</th></tr>')
            return () => processor.abort()
        } }
    ]
    try {
        for (const { name, start } of starts) {
            fs.writeFileSync(path.join(other, name), 'not ours')
            process.chdir(mine)
            const abort = await start()
            process.chdir(other)
            await abort()
            assert.equal(fs.readFileSync(path.join(other, name), 'utf8'), 'not ours', name)
            assert.equal(fs.existsSync(path.join(mine, name)), false, name)
        }
    } finally {
        process.chdir(startFolder)
    }
})
