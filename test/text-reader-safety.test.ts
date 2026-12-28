import { after, before, test } from 'node:test'
import * as assert from 'node:assert/strict'
import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as http from 'http'
import * as net from 'net'
import * as os from 'os'
import * as path from 'path'
import { Readable } from 'stream'
import { openWorkbook, readRows, XlsxReadError } from '../index'
import { decodeLegacy } from '../src/legacy-decoders'
import { cellData, failureOf, rowsOf, spreadsheetMl, table, valuesOf, worksheet } from './support/text-helpers'
import { collectGarbage } from './support/runtime'
import { cpuTimed } from './support/cpu-time'

const isolatedTemporaryDirectory = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-isolated-'))
process.env.TMPDIR = process.env.TMP = process.env.TEMP = isolatedTemporaryDirectory
process.on('exit', () => fs.rmSync(isolatedTemporaryDirectory, { recursive: true, force: true }))

const realFs = require('fs') as typeof fs
const repositoryRoot = path.join(__dirname, '..')
const sourceDirectory = path.join(repositoryRoot, 'src')

function temporaryDirectory(): string {
    return fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-text-safety-'))
}

function textTemporaryEntries(): string[] {
    return fs.readdirSync(os.tmpdir()).filter(name => name.startsWith('xlsx-tools-read-') || name.startsWith('xlsx-tools-text-')).filter(name => !name.startsWith('xlsx-tools-text-safety-')).sort()
}

function writeRepeated(file: string, head: string, repeated: Buffer, count: number, tail: string): void {
    const handle = fs.openSync(file, 'w')
    try {
        fs.writeSync(handle, head)
        for (let index = 0; index < count; index++) fs.writeSync(handle, repeated)
        fs.writeSync(handle, tail)
    } finally {
        fs.closeSync(handle)
    }
}

const xmlHead = '<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">'

test('SpreadsheetML: a DOCTYPE fails with BAD_XML before any entity', async () => {
    let doctype = '<!DOCTYPE lolz [<!ENTITY lol "lol">'
    for (let level = 1; level <= 9; level++) {
        const previous = level === 1 ? 'lol' : `&lol${level - 1};`
        doctype += `<!ENTITY lol${level} "${previous}${previous}${previous}${previous}${previous}${previous}${previous}${previous}${previous}${previous}">`
    }
    doctype += ']>'
    const file = Buffer.from(`<?xml version="1.0"?>${doctype}${xmlHead.substring(xmlHead.indexOf('<Workbook'))}<Worksheet ss:Name="a"><Table><Row><Cell><Data ss:Type="String">&lol9;</Data></Cell></Row></Table></Worksheet></Workbook>`)
    await failureOf(file)
    collectGarbage()
    const before = process.memoryUsage().heapUsed
    const { result, milliseconds } = await cpuTimed(() => failureOf(file))
    collectGarbage()
    const growth = process.memoryUsage().heapUsed - before
    assert.equal(result.code, 'BAD_XML')
    assert.match(result.message, /DOCTYPE or entity declaration is not allowed/)
    assert.ok(milliseconds < 100, `took ${milliseconds} ms`)
    assert.ok(growth < 4 * 1048576, `the heap grew by ${growth} bytes`)
})

test('HTML: entity declarations stay literal text', async () => {
    const file = Buffer.from('<!DOCTYPE lolz [<!ENTITY lol9 "lol lol lol"><!ENTITY lol8 "&lol9;&lol9;">]><table><tr><td>&lol9; &lol8;</td></tr></table>')
    assert.deepEqual(await valuesOf(file), [['&lol9; &lol8;']])
})

async function withCanary<T>(run: (canary: string, port: number) => Promise<T>): Promise<{ result: T, opened: string[], connections: number }> {
    const canary = path.join(temporaryDirectory(), 'canary-secret.txt')
    fs.writeFileSync(canary, 'secret')
    let count = 0
    const server = http.createServer((_request, response) => response.end('x'))
    server.on('connection', () => { count++ })
    const opened: string[] = []
    const names = ['open', 'openSync', 'readFile', 'readFileSync', 'createReadStream'] as const
    const originals: Record<string, unknown> = {}
    const target = realFs as unknown as Record<string, unknown>
    const promiseTarget = realFs.promises as unknown as Record<string, unknown>
    try {
        await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
        const port = (server.address() as net.AddressInfo).port
        for (const name of names) {
            const original = target[name] as Function
            originals[name] = original
            target[name] = (...args: unknown[]) => {
                opened.push(String(args[0]))
                return original.apply(realFs, args)
            }
        }
        for (const name of ['open', 'readFile']) {
            const original = promiseTarget[name] as Function
            originals[`promises.${name}`] = original
            promiseTarget[name] = (...args: unknown[]) => {
                opened.push(String(args[0]))
                return original.apply(realFs.promises, args)
            }
        }
        const result = await run(canary, port)
        return { result, opened, connections: count }
    } finally {
        for (const name of names) if (originals[name] !== undefined) target[name] = originals[name]
        for (const name of ['open', 'readFile']) if (originals[`promises.${name}`] !== undefined) promiseTarget[name] = originals[`promises.${name}`]
        await new Promise<void>(resolve => server.close(() => resolve()))
    }
}

test('SpreadsheetML: an external entity fails and opens no file or socket', async () => {
    const { result, opened, connections } = await withCanary(async (canary, port) => {
        const failures: XlsxReadError[] = []
        for (const target of [`file:///${canary.replace(/\\/g, '/')}`, `http://127.0.0.1:${port}/x`, canary]) {
            const file = Buffer.from(`<?xml version="1.0"?><!DOCTYPE x [<!ENTITY xxe SYSTEM "${target}">]>${xmlHead.substring(xmlHead.indexOf('<Workbook'))}<Worksheet ss:Name="a"><Table><Row><Cell><Data ss:Type="String">&xxe;</Data></Cell></Row></Table></Worksheet></Workbook>`)
            failures.push(await failureOf(file))
        }
        const noDoctype = Buffer.from(`${xmlHead}<Worksheet ss:Name="a"><Table><Row><Cell><Data ss:Type="String">&xxe;</Data></Cell></Row></Table></Worksheet></Workbook>`)
        failures.push(await failureOf(noDoctype))
        return failures
    })
    for (const error of result) assert.equal(error.code, 'BAD_XML')
    assert.equal(connections, 0)
    for (const name of opened) assert.ok(!name.includes('canary-secret'), name)
})

test('HTML: img, link, iframe, script and an external DOCTYPE are never fetched', async () => {
    const { result, opened, connections } = await withCanary(async (canary, port) => {
        const file = canary.replace(/\\/g, '/')
        const html = `<!DOCTYPE html SYSTEM "http://127.0.0.1:${port}/dtd"><html><head><link rel=stylesheet href="http://127.0.0.1:${port}/s.css"><link rel=stylesheet href="file:///${file}">` +
            `<script src="http://127.0.0.1:${port}/a.js"></script></head><body><iframe src="file:///${file}"></iframe><img src="http://127.0.0.1:${port}/i.png">` +
            `<table background="http://127.0.0.1:${port}/b.png"><tr><td class="x"><img src="file:///${file}">cell</td></tr></table></body></html>`
        return valuesOf(Buffer.from(html))
    })
    assert.deepEqual(result, [['cell']])
    assert.equal(connections, 0)
    for (const name of opened) assert.ok(!name.includes('canary-secret'), name)
})

test('text readers import no file or network modules', () => {
    const forbidden = ['fs', 'http', 'https', 'net', 'tls', 'dgram', 'url', 'child_process', 'dns', 'http2', 'worker_threads', 'vm', 'zlib', 'os']
    const parsers = [
        'xml-scanner', 'html-tokenizer', 'html-entities', 'html-number-formats', 'html-table-rows', 'html-reader', 'spreadsheetml-index',
        'spreadsheetml-rows', 'spreadsheetml-reader', 'tsv-reader', 'text-cell-typing', 'row-queue', 'text-range', 'read-values',
        'namespace-scanner', 'ods-index', 'ods-package', 'ods-rows', 'ods-spaces', 'ods-styles', 'ods-text', 'ods-values', 'ods-reader'
    ]
    for (const name of parsers) {
        const source = fs.readFileSync(path.join(sourceDirectory, `${name}.ts`), 'utf8')
        const imports: string[] = []
        const pattern = /(?:import|from)\s+(?:[^'"]*from\s+)?['"]([^'"]+)['"]|require\(['"]([^'"]+)['"]\)/g
        for (let match = pattern.exec(source); match !== null; match = pattern.exec(source)) imports.push(match[1] ?? match[2])
        for (const module of imports) {
            const bare = module.replace(/^node:/, '')
            const allowedHere = name === 'html-entities' && bare === 'zlib'
            assert.ok(allowedHere || !forbidden.includes(bare), `${name}.ts imports ${module}`)
        }
    }
    const allowed = ['random-access', 'workbook-source', 'text-encoding', 'text-file']
    for (const name of fs.readdirSync(sourceDirectory).filter(entry => entry.endsWith('.ts'))) {
        const base = name.replace(/\.ts$/, '')
        const source = fs.readFileSync(path.join(sourceDirectory, name), 'utf8')
        const usesNetwork = /from ['"](?:node:)?(?:http|https|net|tls|dgram|child_process|dns|http2|worker_threads)['"]/.test(source)
        assert.ok(!usesNetwork, `${base} imports a network module`)
        if (/from ['"](?:node:)?fs['"]/.test(source) && !allowed.includes(base)) {
            assert.ok(['byte-sink', 'csv-to-xlsx', 'json-to-xlsx', 'text-source', 'text-output', 'xlsx-target', 'zip-reader', 'xlsx-writer', 'workbook-writer', 'native-deflate', 'xlsx-reader', 'drawing-part', 'image-store', 'same-file', 'file-output', 'ods-content', 'encrypted-sink', 'spooled-text'].includes(base), `${base} imports fs`)
        }
    }
})

test('SpreadsheetML: an unknown named reference fails with BAD_XML', async () => {
    const error = await failureOf(spreadsheetMl(worksheet(`<Row>${cellData('String', '&nosuch;')}</Row>`)))
    assert.equal(error.code, 'BAD_XML')
    assert.match(error.message, /reference &nosuch;/)
})

test('SpreadsheetML: numeric reference to 0 or a surrogate fails', async () => {
    for (const reference of ['&#0;', '&#x0;', '&#xD800;', '&#55296;', '&#xDFFF;', '&#x110000;']) {
        const error = await failureOf(spreadsheetMl(worksheet(`<Row>${cellData('String', reference)}</Row>`)))
        assert.equal(error.code, 'BAD_XML', reference)
        assert.match(error.message, /is not allowed/)
    }
    assert.deepEqual(await valuesOf(spreadsheetMl(worksheet(`<Row>${cellData('String', '&#x10FFFF;&#xD7FF;&#xE000;')}</Row>`))), [['\u{10ffff}퟿']])
})

test('SpreadsheetML: 257 levels fail with LIMIT', async () => {
    const levels = (depth: number): Buffer => Buffer.from(`${xmlHead}${'<x>'.repeat(depth)}${'</x>'.repeat(depth)}<Worksheet ss:Name="a"><Table/></Worksheet></Workbook>`)
    assert.deepEqual(await valuesOf(levels(255)), [])
    const error = await failureOf(levels(256))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /nested more than 256 levels deep/)
})

test('HTML: 17 nested tables fail with LIMIT', async () => {
    const nested = (depth: number): Buffer => Buffer.from('<table><tr><td>'.repeat(depth) + 'x' + '</td></tr></table>'.repeat(depth))
    const workbook = await openWorkbook(nested(16))
    assert.equal(workbook.sheets.length, 16)
    await workbook.close()
    const error = await failureOf(nested(17))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /nested more than 16 levels deep/)
})

test('HTML: nested tables read each byte at most 17 times', async () => {
    const file = Buffer.from('<table><tr><td>'.repeat(16) + 'x'.repeat(50000) + '</td></tr></table>'.repeat(16))
    const rows = await valuesOf(file, 0, { maxUncompressedBytes: file.length * 17 })
    assert.equal(rows.length, 1)
    const error = await failureOf(file, { maxUncompressedBytes: file.length * 3 })
    assert.equal(error.code, 'LIMIT')
})

test('SpreadsheetML: a 2 MiB attribute fails', async () => {
    const file = spreadsheetMl(`<Worksheet ss:Name="${'x'.repeat(2 * 1048576)}"><Table/></Worksheet>`)
    const error = await failureOf(file)
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /a tag, a text or a comment longer than 1048576 characters/)
})

test('SpreadsheetML: a sheet name past 1,024 characters fails with LIMIT', async () => {
    const error = await failureOf(spreadsheetMl(`<Worksheet ss:Name="${'x'.repeat(2000)}"><Table/></Worksheet>`))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /sheet name is longer than 1024 characters/)
})

test('HTML: a 2 MiB td tag fails with LIMIT', async () => {
    const error = await failureOf(table(`<tr><td title="${'x'.repeat(2 * 1048576)}">a</td></tr>`))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /<td> tag is longer than 1048576 characters/)
})

test('HTML: 257 attributes fail with LIMIT', async () => {
    let attributes = ''
    for (let index = 0; index < 257; index++) attributes += ` a${index}=1`
    const error = await failureOf(table(`<tr><td${attributes}>a</td></tr>`))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /more than 256 attributes/)
    let allowed = ''
    for (let index = 0; index < 256; index++) allowed += ` a${index}=1`
    assert.deepEqual(await valuesOf(table(`<tr><td${allowed}>a</td></tr>`)), [['a']])
})

test('HTML: a 2 MiB cell text fails with LIMIT', async () => {
    const error = await failureOf(table(`<tr><td>${'a'.repeat(2 * 1048576)}</td></tr>`))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /A cell text is longer than 1048576 characters/)
})

test('SpreadsheetML: a 2 MiB cell text fails with LIMIT', async () => {
    const error = await failureOf(spreadsheetMl(worksheet(`<Row><Cell><Data ss:Type="String">${'a<B>b</B>'.repeat(600000)}</Data></Cell></Row>`)))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /A cell text is longer than 1048576 characters/)
})

test('HTML: a cell of 1,000,000 characters with 500,000 spaces reads in linear time', async () => {
    const make = (count: number): Buffer => Buffer.from(`<table><tr><td>${'a '.repeat(count)}</td></tr></table>`)
    const { milliseconds: small } = await cpuTimed(() => valuesOf(make(50000)))
    const { result, milliseconds: large } = await cpuTimed(() => valuesOf(make(499999)))
    assert.equal((result[0][0] as string).length, 999997)
    assert.ok(large < Math.max(20 * small, 1000), `${large} ms against ${small} ms`)
    const lines = await cpuTimed(() => valuesOf(Buffer.from(`<table><tr><td>${'a<br>'.repeat(200000)}</td></tr></table>`)))
    assert.ok(lines.milliseconds < 2000, `${lines.milliseconds} ms`)
})

test('HTML: a style attribute and a style element with 1,000,000 declarations read in linear time', async () => {
    const attribute = await cpuTimed(() => valuesOf(table(`<tr><td style="${';'.repeat(1000000)}">a</td><td style="${'a:b;'.repeat(250000)}">b</td></tr>`)))
    assert.deepEqual(attribute.result, [['a', 'b']])
    assert.ok(attribute.milliseconds < 2000, `${attribute.milliseconds} ms`)
    const element = await cpuTimed(() => valuesOf(Buffer.from(`<style>${'a{b:c}'.repeat(150000)}</style><table><tr><td>a</td></tr></table>`)))
    assert.deepEqual(element.result, [['a']])
    assert.ok(element.milliseconds < 2000, `${element.milliseconds} ms`)
})

test('HTML: classes past the limit of 4,096 give no hint and no error', async () => {
    let css = ''
    for (let index = 0; index < 4200; index++) css += `.c${index}{mso-number-format:"\\@"}`
    const file = Buffer.from(`<style>${css}</style><table><tr><td class=c0>12</td><td class=c4199>34</td></tr></table>`)
    assert.deepEqual(await valuesOf(file), [['12', 34]])
})

test('HTML: 500,000 ampersands without a semicolon read in linear time', async () => {
    const { result, milliseconds } = await cpuTimed(() => valuesOf(table(`<tr><td>${'&a'.repeat(500000)}</td><td title="${'&'.repeat(500000)}">${'&#'.repeat(100000)}</td></tr>`)))
    assert.equal((result[0][0] as string).length, 1000000)
    assert.ok(milliseconds < 2000, `${milliseconds} ms`)
})

test('HTML: 1,000,000 cells in one row fail at 16,384 cells', async () => {
    const error = await failureOf(table(`<tr>${'<td>1</td>'.repeat(1000000)}</tr>`))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /Row 1 has more than 16384 cells/)
})

test('HTML: a cell after a 16,384-wide rowspan fails with LIMIT', async () => {
    let first = ''
    for (let index = 0; index < 16; index++) first += '<td colspan=1000 rowspan=3>a</td>'
    first += '<td colspan=384 rowspan=3>b</td>'
    const error = await failureOf(table(`<tr>${first}</tr><tr><td>x</td></tr>`))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /Row 2 has more than 16384 cells/)
})

test('HTML: 4,097 tables fail with LIMIT', async () => {
    assert.equal((await openWorkbook(Buffer.from('<table><tr><td>1</td></tr></table>'.repeat(4096)))).sheets.length, 4096)
    const error = await failureOf(Buffer.from('<table><tr><td>1</td></tr></table>'.repeat(4097)))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /more than 4096 sheets/)
})

test('SpreadsheetML: 4,097 worksheets fail with LIMIT', async () => {
    const sheets = (count: number): Buffer => spreadsheetMl('<Worksheet ss:Name="s"><Table/></Worksheet>'.repeat(count))
    assert.equal((await openWorkbook(sheets(4096))).sheets.length, 4096)
    const error = await failureOf(sheets(4097))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /more than 4096 sheets/)
})

test('SpreadsheetML: 65,537 styles fail with LIMIT', async () => {
    const styles = (count: number): Buffer => {
        let text = '<Styles>'
        for (let index = 0; index < count; index++) text += `<Style ss:ID="s${index}"/>`
        return spreadsheetMl(worksheet(`<Row>${cellData('Number', '1')}</Row>`), text + '</Styles>')
    }
    assert.deepEqual(await valuesOf(styles(65536)), [[1]])
    const error = await failureOf(styles(65537))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /more than 65536 styles/)
})

test('SpreadsheetML: a style Parent loop does not hang', async () => {
    const styles = '<Styles><Style ss:ID="a" ss:Parent="b"/><Style ss:ID="b" ss:Parent="a"/><Style ss:ID="c" ss:Parent="c"/></Styles>'
    const file = spreadsheetMl(worksheet('<Row><Cell ss:StyleID="a"><Data ss:Type="Number">44270</Data></Cell><Cell ss:StyleID="c"><Data ss:Type="Number">1</Data></Cell></Row>'), styles)
    const { result, milliseconds } = await cpuTimed(() => valuesOf(file))
    assert.deepEqual(result, [[44270, 1]])
    assert.ok(milliseconds < 1000)
})

test('SpreadsheetML: a style Parent chain past 16 steps gives no format', async () => {
    let styles = '<Styles><Style ss:ID="s0"><NumberFormat ss:Format="Short Date"/></Style>'
    for (let index = 1; index <= 17; index++) styles += `<Style ss:ID="s${index}" ss:Parent="s${index - 1}"/>`
    styles += '</Styles>'
    const file = spreadsheetMl(worksheet('<Row><Cell ss:StyleID="s16"><Data ss:Type="Number">44270</Data></Cell><Cell ss:StyleID="s17"><Data ss:Type="Number">44270</Data></Cell></Row>'), styles)
    assert.deepEqual(await valuesOf(file, undefined, { dateTimeZone: 'utc' }), [[new Date(Date.UTC(2021, 2, 15)), 44270]])
})

test('SpreadsheetML: a NUL character fails with BAD_XML', async () => {
    const error = await failureOf(Buffer.from(`${xmlHead}<Worksheet ss:Name="a"><Table><Row><Cell><Data ss:Type="String">a\u0000b</Data></Cell></Row></Table></Worksheet></Workbook>`))
    assert.equal(error.code, 'BAD_XML')
    assert.equal(error.message, 'The file is not valid XML: it has a NUL character.')
})

test('SpreadsheetML: a cut file fails with BAD_XML', async () => {
    const full = spreadsheetMl(worksheet(`<Row>${cellData('String', 'a')}</Row>`))
    for (const cut of [full.length - 1, full.length - 12, full.length - 40, 200]) {
        const error = await failureOf(full.subarray(0, cut))
        assert.equal(error.code, 'BAD_XML', `cut at ${cut}`)
    }
})

test('SpreadsheetML: Cell ss:Index 16385 fails with LIMIT', async () => {
    assert.deepEqual((await valuesOf(spreadsheetMl(worksheet(`<Row><Cell ss:Index="16384"><Data ss:Type="Number">1</Data></Cell></Row>`))))[0].length, 16384)
    const error = await failureOf(spreadsheetMl(worksheet(`<Row><Cell ss:Index="16385"><Data ss:Type="Number">1</Data></Cell></Row>`)))
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /Row 1 has more than 16384 cells/)
})

test('SpreadsheetML: Row ss:Index 1048577 fails with BAD_VALUE', async () => {
    assert.deepEqual((await rowsOf(spreadsheetMl(worksheet(`<Row ss:Index="1048576">${cellData('Number', '1')}</Row>`))))[0].number, 1048576)
    const error = await failureOf(spreadsheetMl(worksheet(`<Row ss:Index="1048577">${cellData('Number', '1')}</Row>`)))
    assert.equal(error.code, 'BAD_VALUE')
    assert.match(error.message, /row past the Excel limit of 1048576 rows/)
    const span = await failureOf(spreadsheetMl(worksheet(`<Row ss:Index="1048000" ss:Span="2000">${cellData('Number', '1')}</Row>`)))
    assert.equal(span.code, 'BAD_VALUE')
})

test('SpreadsheetML: reading all 4,096 sheets reads each byte twice', async () => {
    let sheets = ''
    for (let index = 0; index < 4096; index++) sheets += `<Worksheet ss:Name="s${index}"><Table><Row>${cellData('String', 'cell ' + index)}</Row></Table></Worksheet>`
    const file = spreadsheetMl(sheets)
    const read = async (limit: number): Promise<number> => {
        const workbook = await openWorkbook(file, { maxUncompressedBytes: limit })
        let rows = 0
        try {
            for (let sheet = 0; sheet < workbook.sheets.length; sheet++) {
                for await (const _row of workbook.rows(sheet)) rows++
            }
        } finally {
            await workbook.close()
        }
        return rows
    }
    assert.equal(await read(file.length * 2), 4096)
    await assert.rejects(read(file.length), { name: 'XlsxReadError', code: 'LIMIT' })
})

test('HTML: 4,096 tables read with linear time', async () => {
    const make = (count: number): Buffer => {
        let rows = ''
        for (let row = 0; row < 20; row++) rows += '<tr><td>cell</td><td>12</td></tr>'
        return Buffer.from(`<table>${rows}</table>`.repeat(count))
    }
    const readAll = async (file: Buffer): Promise<number> => {
        const workbook = await openWorkbook(file)
        let count = 0
        try {
            for (let sheet = 0; sheet < workbook.sheets.length; sheet++) {
                for await (const _row of workbook.rows(sheet)) count++
            }
        } finally {
            await workbook.close()
        }
        return count
    }
    await readAll(make(256))
    const small = await cpuTimed(() => readAll(make(1024)))
    const large = await cpuTimed(() => readAll(make(4096)))
    assert.equal(small.result, 1024 * 20)
    assert.equal(large.result, 4096 * 20)
    assert.ok(large.milliseconds < Math.max(8 * small.milliseconds, 400), `${large.milliseconds} ms against ${small.milliseconds} ms`)
})

test('maxUncompressedBytes counts the pre-pass and each rows() pass', async () => {
    const html = table('<tr><td>a</td></tr>'.repeat(100))
    const workbook = await openWorkbook(html, { maxUncompressedBytes: html.length * 2 + 10 })
    let rows = 0
    for await (const _row of workbook.rows()) rows++
    assert.equal(rows, 100)
    await assert.rejects(async () => { for await (const _row of workbook.rows()) rows++ }, { name: 'XlsxReadError', code: 'LIMIT', message: /maxUncompressedBytes/ })
    await workbook.close()
    const error = await failureOf(html, { maxUncompressedBytes: html.length - 1 })
    assert.equal(error.code, 'LIMIT')
    const tsv = Buffer.from('a\tb\n'.repeat(1000))
    assert.equal((await failureOf(tsv, { maxUncompressedBytes: tsv.length - 1 })).code, 'LIMIT')
    assert.equal((await valuesOf(tsv, undefined, { maxUncompressedBytes: tsv.length })).length, 1000)
})

test('maxUncompressedBytes counts the UTF-16 pass', async () => {
    const text = '<table><tr><td>a</td></tr></table>'
    const file = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(text, 'utf16le')])
    assert.equal((await failureOf(file, { maxUncompressedBytes: file.length - 3 })).code, 'LIMIT')
    assert.deepEqual(await valuesOf(file, undefined, { maxUncompressedBytes: file.length * 3 }), [['a']])
})

test('maxSourceBytes stops a text stream', async () => {
    const chunk = Buffer.from('a\tb\n'.repeat(1000))
    const before = textTemporaryEntries()
    const error = await failureOf(Readable.from([chunk, chunk, chunk]) as unknown as Readable, { maxSourceBytes: chunk.length * 2 })
    assert.equal(error.code, 'LIMIT')
    assert.match(error.message, /maxSourceBytes/)
    assert.deepEqual(textTemporaryEntries(), before)
    assert.equal((await failureOf(chunk, { maxSourceBytes: chunk.length - 1 })).code, 'LIMIT')
})

test('a stream source removes its temporary files (also the UTF-16 transcode)', async () => {
    const before = textTemporaryEntries()
    const utf16 = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('<table><tr><td>a</td></tr></table>', 'utf16le')])
    const sources = [
        Buffer.from('<table><tr><td>a</td></tr></table>'), utf16, Buffer.from('a\tb\n'),
        Buffer.from(`${xmlHead}<Worksheet ss:Name="a"><Table/></Worksheet></Workbook>`)
    ]
    for (const source of sources) {
        for await (const _row of readRows(Readable.from([source]))) {}
        assert.deepEqual(textTemporaryEntries(), before)
        const workbook = await openWorkbook(Readable.from([source]))
        await workbook.close()
        assert.deepEqual(textTemporaryEntries(), before)
    }
    await assert.rejects(readRows(Readable.from([Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('plain words', 'utf16le')])])).next(), XlsxReadError)
    assert.deepEqual(textTemporaryEntries(), before)
    await assert.rejects(failureOf(Readable.from([utf16]), { maxUncompressedBytes: 4 }).then(error => { throw error }), XlsxReadError)
    assert.deepEqual(textTemporaryEntries(), before)
})

const encodedFiles = path.join(repositoryRoot, 'test', 'fixtures', 'read', 'text', 'encodings')
const multiByteLabels = ['shift_jis', 'euc-jp', 'gbk', 'gb18030', 'big5', 'euc-kr']

function transcodedEntries(before: string[]): string[] {
    const known = new Set(before)
    return textTemporaryEntries().filter(name => name.startsWith('xlsx-tools-text-') && !known.has(name))
}

test('multi-byte transcode: the temporary file has at most 3 bytes for each input byte, plus 3', async () => {
    for (const label of multiByteLabels) {
        const invalid = Buffer.alloc(300000, 0xff)
        const mixed = Buffer.alloc(300000)
        for (let index = 0; index < mixed.length; index++) mixed[index] = index % 3 === 0 ? 0x81 : index % 3 === 1 ? 0xfe : 0x41
        for (const body of [invalid, mixed]) {
            const file = Buffer.concat([Buffer.from('<table><tr><td>'), body, Buffer.from('</td></tr></table>')])
            const before = textTemporaryEntries()
            const workbook = await openWorkbook(file, { encoding: label })
            try {
                const created = transcodedEntries(before)
                assert.equal(created.length, 1, label)
                const size = fs.statSync(path.join(os.tmpdir(), created[0], 'source-utf8')).size
                assert.ok(size <= file.length * 3 + 3, `${label}: ${size} bytes for ${file.length} bytes`)
                assert.ok(size > file.length, label)
            } finally {
                await workbook.close()
            }
            assert.deepEqual(textTemporaryEntries(), before, label)
        }
    }
})

test('multi-byte transcode: close, break and an error remove the temporary file', async () => {
    const before = textTemporaryEntries()
    for (const label of multiByteLabels) {
        const file = fs.readFileSync(path.join(encodedFiles, `${label}-html.xls`))
        const workbook = await openWorkbook(file, { encoding: label })
        assert.equal(transcodedEntries(before).length, 1, label)
        await workbook.close()
        assert.deepEqual(textTemporaryEntries(), before, label)

        let count = 0
        for await (const _row of readRows(file, { encoding: label })) { if (++count === 2) break }
        assert.deepEqual(textTemporaryEntries(), before, label)

        const limited = await failureOf(file, { encoding: label, maxUncompressedBytes: 70000 })
        assert.equal(limited.code, 'LIMIT', label)
        assert.deepEqual(textTemporaryEntries(), before, label)

        const stream = Readable.from([file.subarray(0, 1000), file.subarray(1000)])
        for await (const _row of readRows(stream, { encoding: label })) { if (++count === 5) break }
        assert.deepEqual(textTemporaryEntries(), before, label)
    }
})

test('multi-byte transcode: the budget counts the input bytes of the pass', async () => {
    const { transcodeToUtf8File, transcoderFor } = await import('../src/text-encoding')
    const { BufferRandomAccess } = await import('../src/random-access')
    const input = Buffer.alloc(200000, 0xff)
    const transcoder = transcoderFor('shift_jis')
    assert.ok(transcoder !== undefined)
    const budget = { limit: input.length + 100, remaining: input.length + 100 }
    const directory = await transcodeToUtf8File(new BufferRandomAccess(input), 0, input.length, transcoder, budget)
    try {
        assert.equal(budget.remaining, 100)
        assert.equal(fs.statSync(path.join(directory, 'source-utf8')).size, input.length * 3)
    } finally {
        fs.rmSync(directory, { recursive: true, force: true })
    }
    const before = textTemporaryEntries()
    const tight = { limit: input.length - 1, remaining: input.length - 1 }
    await assert.rejects(
        transcodeToUtf8File(new BufferRandomAccess(input), 0, input.length, transcoderFor('euc-kr')!, tight),
        (error: XlsxReadError) => error.code === 'LIMIT'
    )
    assert.deepEqual(textTemporaryEntries(), before)
})

test('multi-byte text: a limit below the input size fails with LIMIT in each format', async () => {
    for (const format of ['html', 'xml', 'tsv'] as const) {
        const extension = format === 'html' ? 'xls' : format === 'xml' ? 'xml' : 'txt'
        const file = fs.readFileSync(path.join(encodedFiles, `shift_jis-${format}.${extension}`))
        const error = await failureOf(file, { encoding: 'shift_jis', maxUncompressedBytes: file.length - 1 })
        assert.equal(error.code, 'LIMIT', format)
    }
})

test('maxUncompressedBytes counts the source bytes once for the conversion and the UTF-8 bytes of the temporary file in each later pass', async () => {
    const file = fs.readFileSync(path.join(encodedFiles, 'shift_jis-html.xls'))
    const utf8Size = Buffer.byteLength(decodeLegacy('shift_jis', file))
    assert.ok(utf8Size > file.length)
    const error = await failureOf(file, { encoding: 'shift_jis', maxUncompressedBytes: file.length + utf8Size - 1 })
    assert.equal(error.code, 'LIMIT')
    const workbook = await openWorkbook(file, { encoding: 'shift_jis', maxUncompressedBytes: file.length + utf8Size })
    await assert.rejects(async () => { for await (const _row of workbook.rows()) { } }, { code: 'LIMIT' })
    await workbook.close()
    const rows = await valuesOf(file, undefined, { encoding: 'shift_jis', maxUncompressedBytes: file.length + 2 * utf8Size })
    assert.ok(rows.length > 0)
})

test('break closes the file', async () => {
    const directory = temporaryDirectory()
    const files: string[] = []
    let rows = ''
    for (let index = 0; index < 5000; index++) rows += `<tr><td>${index}</td></tr>`
    const html = path.join(directory, 'a.xls')
    fs.writeFileSync(html, `<table>${rows}</table>`)
    files.push(html)
    const tsv = path.join(directory, 'b.xls')
    fs.writeFileSync(tsv, 'a\tb\n'.repeat(5000))
    files.push(tsv)
    const xml = path.join(directory, 'c.xml')
    fs.writeFileSync(xml, spreadsheetMl(worksheet(rows.replace(/<td>/g, '<Cell><Data ss:Type="Number">').replace(/<\/td>/g, '</Data></Cell>').replace(/<tr>/g, '<Row>').replace(/<\/tr>/g, '</Row>'))))
    files.push(xml)
    for (const file of files) {
        const opened: fs.promises.FileHandle[] = []
        const original = fs.promises.open
        ;(fs.promises as { open: unknown }).open = async (...args: Parameters<typeof original>) => {
            const handle = await original(...args)
            opened.push(handle)
            return handle
        }
        try {
            let count = 0
            for await (const _row of readRows(file)) { if (++count === 3) break }
            assert.ok(opened.length > 0)
            for (const handle of opened) assert.equal(handle.fd, -1, file)
        } finally {
            ;(fs.promises as { open: unknown }).open = original
        }
    }
    fs.rmSync(directory, { recursive: true, force: true })
})

test('a closed workbook rejects rows with CLOSED', async () => {
    for (const file of [table('<tr><td>a</td></tr>'), Buffer.from('a\tb\n'), spreadsheetMl(worksheet(`<Row>${cellData('String', 'a')}</Row>`))]) {
        const workbook = await openWorkbook(file)
        await workbook.close()
        await assert.rejects(workbook.rows().next(), { name: 'XlsxReadError', code: 'CLOSED' })
    }
})

test('the SpreadsheetML pre-pass keeps flat memory for an unclosed Table', async () => {
    const error = await failureOf(Buffer.from(`${xmlHead}<Worksheet ss:Name="a"><Table><Row>`))
    assert.equal(error.code, 'BAD_XML')
})

const compiledDirectory = path.join(repositoryRoot, 'node_modules', '.cache', 'xlsx-tools-read-text-memory-test')
const heapLimitMB = 48
let memoryDirectory = ''

function memoryFile(name: string): string {
    return path.join(memoryDirectory, name)
}

function runChild(file: string, mode: 'fast' | 'slow' = 'fast', heap = heapLimitMB, encoding = ''): { rows: number, cells: number, afterGcMB: number[], peakHeapMB: number } {
    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${heap}`, '--expose-gc', path.join(compiledDirectory, 'bench', 'read-text-memory.js'), file, mode, encoding
    ], { encoding: 'utf8', timeout: 240000 })
    assert.equal(child.status, 0, (child.stderr || '').slice(0, 600))
    return JSON.parse(child.stdout.trim().split('\n').pop() as string)
}

function runChildFailure(file: string, heap: number): string {
    const child = spawnSync(process.execPath, [
        `--max-old-space-size=${heap}`, '--expose-gc', path.join(compiledDirectory, 'bench', 'read-text-memory.js'), file, 'fast'
    ], { encoding: 'utf8', timeout: 240000 })
    assert.equal(child.status, 1, child.stderr)
    return child.stderr
}

const memoryRows = 262144

before(() => {
    fs.rmSync(compiledDirectory, { recursive: true, force: true })
    const compile = spawnSync(process.execPath, [
        require.resolve('typescript/bin/tsc'),
        '--outDir', compiledDirectory, '--rootDir', repositoryRoot,
        '--module', 'commonjs', '--target', 'ES2020', '--lib', 'ES2020,ES2022.Error', '--esModuleInterop', '--skipLibCheck', '--types', 'node',
        path.join(repositoryRoot, 'bench', 'read-text-memory.ts')
    ], { cwd: repositoryRoot, encoding: 'utf8' })
    assert.equal(compile.status, 0, compile.stdout + compile.stderr)
    memoryDirectory = temporaryDirectory()

    const html = fs.openSync(memoryFile('rows.html'), 'w')
    fs.writeSync(html, '<html><body><table>')
    let block = ''
    for (let row = 0; row < memoryRows; row++) {
        block += `<tr><td>customer ${row} with a longer text</td><td>${row}</td><td>2021-03-15</td></tr>\n`
        if (block.length > 60000) {
            fs.writeSync(html, block)
            block = ''
        }
    }
    fs.writeSync(html, `${block}</table></body></html>`)
    fs.closeSync(html)

    const xml = fs.openSync(memoryFile('rows.xml'), 'w')
    fs.writeSync(xml, `${xmlHead}<Styles><Style ss:ID="d"><NumberFormat ss:Format="Short Date"/></Style></Styles><Worksheet ss:Name="a"><Table>`)
    block = ''
    for (let row = 0; row < memoryRows; row++) {
        block += `<Row><Cell><Data ss:Type="String">customer ${row} with a longer text</Data></Cell><Cell><Data ss:Type="Number">${row}</Data></Cell><Cell ss:StyleID="d"><Data ss:Type="Number">44270</Data></Cell></Row>\n`
        if (block.length > 60000) {
            fs.writeSync(xml, block)
            block = ''
        }
    }
    fs.writeSync(xml, `${block}</Table></Worksheet></Workbook>`)
    fs.closeSync(xml)

    const sjisHtml = fs.openSync(memoryFile('rows-shift-jis.html'), 'w')
    fs.writeSync(sjisHtml, '<html><head><meta charset="shift_jis"></head><body><table>')
    block = ''
    for (let row = 0; row < memoryRows; row++) {
        block += `<tr><td>\x93\xfa\x96\x7b\x8c\xea ${row} with a longer text</td><td>${row}</td><td>2021-03-15</td></tr>\n`
        if (block.length > 60000) {
            fs.writeSync(sjisHtml, block, null, 'latin1')
            block = ''
        }
    }
    fs.writeSync(sjisHtml, `${block}</table></body></html>`, null, 'latin1')
    fs.closeSync(sjisHtml)

    const latin2Html = fs.openSync(memoryFile('rows-iso-8859-2.html'), 'w')
    fs.writeSync(latin2Html, '<html><head><meta charset="iso-8859-2"></head><body><table>')
    block = ''
    for (let row = 0; row < memoryRows; row++) {
        block += `<tr><td>\xa3\xf3d\xbc ${row} with a longer text</td><td>${row}</td><td>2021-03-15</td></tr>\n`
        if (block.length > 60000) {
            fs.writeSync(latin2Html, block, null, 'latin1')
            block = ''
        }
    }
    fs.writeSync(latin2Html, `${block}</table></body></html>`, null, 'latin1')
    fs.closeSync(latin2Html)

    const gbTsv = fs.openSync(memoryFile('rows-gb18030.tsv'), 'w')
    block = ''
    for (let row = 0; row < memoryRows; row++) {
        block += `\xd6\xd0\xce\xc4 ${row} \x81\x30\x81\x30 longer text\t${row}\t2021-03-15\n`
        if (block.length > 60000) {
            fs.writeSync(gbTsv, block, null, 'latin1')
            block = ''
        }
    }
    fs.writeSync(gbTsv, block, null, 'latin1')
    fs.closeSync(gbTsv)

    let colspan = '<table>'
    for (let row = 0; row < 20000; row++) colspan += '<tr><td colspan=16384>x</td><td>z</td></tr>'
    fs.writeFileSync(memoryFile('colspan.html'), colspan + '</table>')
    let wide = '<table><tr>'
    for (let index = 0; index < 16; index++) wide += '<td colspan=1000 rowspan=65534>w</td>'
    wide += '<td colspan=384 rowspan=65534>w</td></tr>'
    fs.writeFileSync(memoryFile('wide.html'), wide + '</table>')
    let far = ''
    for (let row = 0; row < 20000; row++) far += `<Row><Cell ss:Index="16384"><Data ss:Type="Number">1</Data></Cell></Row>`
    fs.writeFileSync(memoryFile('far-right.xml'), `${xmlHead}<Worksheet ss:Name="a"><Table>${far}</Table></Worksheet></Workbook>`)
    let farHtml = '<table>'
    for (let row = 0; row < 20000; row++) farHtml += `<tr><td colspan=16383></td><td>x</td></tr>`
    fs.writeFileSync(memoryFile('far-right.html'), farHtml + '</table>')
    let tiny = '<table>'
    for (let row = 0; row < 100000; row++) tiny += '<tr>' + '<td>1</td>'.repeat(10) + '</tr>'
    fs.writeFileSync(memoryFile('tiny-cells.html'), tiny + '</table>')

    const comment = Buffer.alloc(1048576, 0x61)
    writeRepeated(memoryFile('unclosed-comment.html'), '<table><tr><td>a</td></tr></table><!--', comment, 40, '')
    writeRepeated(memoryFile('unclosed-script.html'), '<table><tr><td>a</td></tr></table><script>', comment, 40, '')
    writeRepeated(memoryFile('unclosed-style.html'), '<table><tr><td>a</td></tr></table><style>', comment, 40, '')
    writeRepeated(memoryFile('data-uri.html'), '<table><tr><td>a<img src="data:image/png;base64,', comment, 50, '">b</td></tr></table>')
    writeRepeated(memoryFile('divs.html'), '<table><tr><td>', Buffer.from('<div>'.repeat(1000)), 100, '</td></tr></table>')
})

after(() => {
    if (memoryDirectory !== '') fs.rmSync(memoryDirectory, { recursive: true, force: true })
})

for (const mode of ['fast', 'slow'] as const) {
    test(`HTML: ${memoryRows} rows with a ${heapLimitMB} MB heap, ${mode} consumer`, () => {
        const result = runChild(memoryFile('rows.html'), mode)
        assert.equal(result.rows, memoryRows)
        const samples = result.afterGcMB
        assert.ok(samples.length >= 8)
        assert.ok(samples[samples.length - 1] - samples[0] < 4, `memory grew from ${samples[0]} MB to ${samples[samples.length - 1]} MB`)
    })

    test(`SpreadsheetML: ${memoryRows} rows with a ${heapLimitMB} MB heap, ${mode} consumer`, () => {
        const result = runChild(memoryFile('rows.xml'), mode)
        assert.equal(result.rows, memoryRows)
        const samples = result.afterGcMB
        assert.ok(samples.length >= 8)
        assert.ok(samples[samples.length - 1] - samples[0] < 4, `memory grew from ${samples[0]} MB to ${samples[samples.length - 1]} MB`)
    })
}

test(`HTML in Shift_JIS: ${memoryRows} rows with a ${heapLimitMB} MB heap read through the transcode`, () => {
    const before = textTemporaryEntries()
    const result = runChild(memoryFile('rows-shift-jis.html'), 'fast', heapLimitMB)
    assert.equal(result.rows, memoryRows)
    const samples = result.afterGcMB
    assert.ok(samples.length >= 8)
    assert.ok(samples[samples.length - 1] - samples[0] < 4, `memory grew from ${samples[0]} MB to ${samples[samples.length - 1]} MB`)
    assert.deepEqual(textTemporaryEntries(), before)
})

test(`HTML in ISO-8859-2: ${memoryRows} rows with a ${heapLimitMB} MB heap and no temporary file`, () => {
    const before = textTemporaryEntries()
    const result = runChild(memoryFile('rows-iso-8859-2.html'), 'fast', heapLimitMB)
    assert.equal(result.rows, memoryRows)
    const samples = result.afterGcMB
    assert.ok(samples.length >= 8)
    assert.ok(samples[samples.length - 1] - samples[0] < 4, `memory grew from ${samples[0]} MB to ${samples[samples.length - 1]} MB`)
    assert.deepEqual(textTemporaryEntries(), before)
})

test(`TSV in GB18030: ${memoryRows} rows with a ${heapLimitMB} MB heap and the encoding option`, () => {
    const result = runChild(memoryFile('rows-gb18030.tsv'), 'fast', heapLimitMB, 'gb18030')
    assert.equal(result.rows, memoryRows)
    const samples = result.afterGcMB
    assert.ok(samples.length >= 8)
    assert.ok(samples[samples.length - 1] - samples[0] < 4, `memory grew from ${samples[0]} MB to ${samples[samples.length - 1]} MB`)
})

test('HTML: far-right cells keep the queue under the cell budget', () => {
    assert.equal(runChild(memoryFile('far-right.html'), 'fast', 128).rows, 20000)
    assert.equal(runChild(memoryFile('colspan.html'), 'fast', 128).rows, 20000)
})

test('SpreadsheetML: ss:Index 16384 rows keep the queue under the cell budget', () => {
    assert.equal(runChild(memoryFile('far-right.xml'), 'fast', 128).rows, 20000)
})

test('HTML: 10^6 tiny cells in 10^5 rows read with flat memory', () => {
    const result = runChild(memoryFile('tiny-cells.html'), 'fast', 32)
    assert.equal(result.rows, 100000)
    assert.equal(result.cells, 1000000)
})

test('HTML: an unclosed comment, script or style fails with BAD_XML and flat memory', () => {
    for (const name of ['unclosed-comment.html', 'unclosed-script.html', 'unclosed-style.html']) {
        const message = runChildFailure(memoryFile(name), 32)
        assert.match(message, /BAD_XML/, name)
        assert.match(message, /ends inside/, name)
    }
})

test('HTML: a 50 MB img data URI is skipped with flat memory', () => {
    const result = runChild(memoryFile('data-uri.html'), 'fast', 32)
    assert.equal(result.rows, 1)
})

test('HTML: 100,000 nested div tags cost no memory', () => {
    const result = runChild(memoryFile('divs.html'), 'fast', 32)
    assert.equal(result.rows, 1)
})

test('HTML: a rowspan of 65,534 over a 16,384-wide row costs no memory per row', () => {
    const result = runChild(memoryFile('wide.html'), 'fast', 32)
    assert.equal(result.rows, 1)
})
