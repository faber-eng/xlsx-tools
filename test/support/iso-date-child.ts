import { Writable } from 'stream'
import { createXlsxWriter, csvToXlsx, jsonToXlsx, readRows } from '../../index'

class Collector extends Writable {
    readonly chunks: Buffer[] = []

    _write(chunk: Buffer, _encoding: BufferEncoding, callback: (error?: Error | null) => void): void {
        this.chunks.push(chunk)
        callback()
    }
}

const values = [
    '2024-03-10T06:59:59Z',
    '2024-03-10T07:00:00Z',
    '2024-03-10T12:00:00.250Z',
    '2024-11-03T05:30:00Z',
    '2024-11-03T06:30:00Z',
    '2024-03-10 12:00:00+05:30',
    '2024-03-10T12:00-0800',
    '2024-03-10T12:00:00'
]

async function dates(bytes: Buffer, timeZone: 'utc' | 'local'): Promise<string[]> {
    const result: string[] = []
    for await (const row of readRows(bytes, { dateTimeZone: timeZone })) {
        const value = row.values[0]
        if (row.number === 1) continue
        result.push(value instanceof Date ? value.toISOString() : String(value))
    }
    return result
}

async function main(): Promise<void> {
    const csvSink = new Collector()
    let csv = 'when\n'
    for (const value of values) csv += value + '\n'
    await csvToXlsx(Buffer.from(csv), csvSink)

    const jsonSink = new Collector()
    const objects = []
    for (const value of values) objects.push({ when: value })
    await jsonToXlsx(Buffer.from(JSON.stringify(objects)), jsonSink, { types: true })

    const htmlSink = new Collector()
    const writer = createXlsxWriter(htmlSink)
    await writer.writeHeader('<tr><th data-type="datetime">When</th></tr>')
    let body = ''
    for (const value of values) body += `<tr><td>${value}</td></tr>`
    await writer.writeChunk(body)
    await writer.end()

    let table = '<table><tr><td>When</td></tr>'
    for (const value of values) table += `<tr><td>${value}</td></tr>`
    table += '</table>'
    const htmlRows: string[] = []
    for await (const row of readRows(Buffer.from(table), { dateTimeZone: 'utc' })) {
        if (row.number === 1) continue
        const value = row.values[0]
        htmlRows.push(value instanceof Date ? value.toISOString() : String(value))
    }

    console.log(JSON.stringify({
        timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
        csv: await dates(Buffer.concat(csvSink.chunks), 'utc'),
        json: await dates(Buffer.concat(jsonSink.chunks), 'utc'),
        html: await dates(Buffer.concat(htmlSink.chunks), 'utc'),
        htmlRead: htmlRows
    }))
}

main().catch(error => { console.error(error); process.exit(1) })
