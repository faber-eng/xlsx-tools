import * as fs from 'fs'
import * as path from 'path'
import { Writable } from 'stream'

const LATE = ['xlsx-reader', 'zip-reader', 'template-writer', 'xlsx-to-text', 'csv-to-xlsx', 'json-to-xlsx', 'xls-to-xlsx', 'encrypted-sink']
const loaded = (): string[] => LATE.filter(name => Object.keys(require.cache).some(file => path.basename(file).replace(/\.[jt]s$/, '') === name))

/** The module gives an error at the first use of its export, as a file that is missing on the disk does. */
function breakLoad(name: string, exported: string): () => void {
    const file = require.resolve(`../../src/${name}`)
    const failing = Object.defineProperty({}, exported, { get() { throw new Error('the load failed') } })
    require.cache[file] = { id: file, filename: file, loaded: true, exports: failing } as unknown as NodeModule
    return () => { delete require.cache[file] }
}

/** The README gives this call to a server, so that its first request loads nothing. */
async function warmUp(): Promise<void> {
    const library = require('../../index') as typeof import('../../index')
    const files = (): number => Object.keys(require.cache).filter(file => /[\\/]src[\\/]/.test(file)).length
    const start = files()
    await library.openTemplate(Buffer.alloc(0)).catch(() => undefined)
    const warm = files()
    const chunks: Buffer[] = []
    const writer = library.createXlsxWriter(new Writable({ write(chunk, _encoding, done) { chunks.push(chunk); done() } }))
    await writer.writeRows([{ cells: [{ value: '{{sku}}' }] }])
    await writer.end()
    const file = Buffer.concat(chunks)
    await (await library.openWorkbook(file)).close()
    const rows = await library.readRows(file).toArray()
    await (await library.openTemplate(file)).close()
    console.log(JSON.stringify({ loadsAtTheCall: warm > start, loadsLater: files() - warm, rows: rows.length }))
}

async function main(): Promise<void> {
    const folder = process.argv[2]
    const inFolder = (name: string): string => path.join(folder, name)
    const library = require('../../index') as typeof import('../../index')
    const atStart = loaded()
    const writer = library.createXlsxWriter(inFolder('orders.xlsx'))
    await writer.writeRows([{ cells: [{ value: '{{sku}}' }] }])
    await writer.end()
    await library.convert('<table><tr><td>a</td></tr></table>', inFolder('html.xlsx'))
    const csv = library.createCsvWriter(inFolder('orders.csv'))
    await csv.addRows([['sku']])
    await csv.end()
    const afterWrite = loaded()

    fs.writeFileSync(inFolder('old.xlsx'), 'old')
    const before = fs.readdirSync(folder).sort()
    const conversions = [
        ['csv-to-xlsx', 'csvToXlsx', 'orders.csv'], ['json-to-xlsx', 'jsonToXlsx', 'orders.csv'], ['xls-to-xlsx', 'xlsToXlsx', 'orders.xlsx'],
        ['xlsx-to-text', 'xlsxToCsv', 'orders.xlsx'], ['xlsx-to-text', 'xlsxToJson', 'orders.xlsx']
    ] as const
    const failures: string[] = []
    for (const [file, name, source] of conversions) {
        const repair = breakLoad(file, name)
        await library[name](inFolder(source), inFolder('old.xlsx')).then(() => failures.push('no error'), error => failures.push(error.message))
        repair()
    }
    const kept = fs.readFileSync(inFolder('old.xlsx'), 'utf8') === 'old' && fs.readdirSync(folder).sort().join() === before.join()

    const rows = await library.readRows(inFolder('orders.xlsx')).toArray()
    const afterRead = loaded()
    const template = await library.openTemplate(inFolder('orders.xlsx'))
    const isTemplate = template instanceof library.XlsxTemplate && template.constructor.name === 'XlsxTemplate'
    await template.close()
    console.log(JSON.stringify({ atStart, afterWrite, failures, kept, rows: rows.length, afterRead, isTemplate, afterTemplate: loaded() }))
}

void (process.argv[2] === 'warm-up' ? warmUp() : main())
