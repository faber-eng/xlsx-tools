import * as http from 'http'
import { AddressInfo } from 'net'
import { createStreamProcessor, createXlsxWriter, html, XlsxWriter } from '../../index'
import { keysetPages, loadTable, Transaction } from '../shared/fake-db'
import { outputPath } from '../shared/output-path'

const header = html`<tr style="font-weight:bold"><th>ID</th><th>Description</th><th>Amount</th></tr>`

function rowsHtml(page: Transaction[]): string {
    let output = ''
    for (const transaction of page) {
        output += html`<tr><td>${transaction.id}</td><td>${transaction.description}</td><td>${transaction.amount}</td></tr>`
    }
    return output
}

async function writeTransactions(writer: XlsxWriter): Promise<number> {
    try {
        await writer.writeHeader(header)
        for await (const page of keysetPages(loadTable<Transaction>('transactions'), 10)) {
            await writer.writeChunk(rowsHtml(page))
        }
        const result = await writer.end()
        return result.rows
    } catch (error) {
        await writer.abort(error as Error)
        throw error
    }
}

async function toFile(): Promise<void> {
    const file = outputPath('05-outputs-file.xlsx')
    const rows = await writeTransactions(createXlsxWriter(file))
    console.log(`File: ${rows} rows in ${file}`)
}

async function toHttpResponse(): Promise<void> {
    const server = http.createServer(async (request, response) => {
        response.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        response.setHeader('Content-Disposition', 'attachment; filename="transactions.xlsx"')
        try {
            await writeTransactions(createXlsxWriter(response))
        } catch (error) {
            console.error('The export failed after the server sent the headers', error)
        }
    })
    await new Promise<void>(resolve => server.listen(0, resolve))
    const port = (server.address() as AddressInfo).port

    const download = await new Promise<Buffer>((resolve, reject) => {
        http.get(`http://localhost:${port}/export`, response => {
            const parts: Buffer[] = []
            response.on('data', (part: Buffer) => parts.push(part))
            response.on('end', () => resolve(Buffer.concat(parts)))
            response.on('error', reject)
        }).on('error', reject)
    })
    server.close()
    console.log(`HTTP: downloaded ${download.length} bytes from the server`)
}

async function toBuffer(): Promise<void> {
    const processor = createStreamProcessor()
    processor.writeHeader(header)
    processor.writeChunk(rowsHtml(loadTable<Transaction>('transactions')))
    const buffer = await processor.finalize() as Buffer
    console.log(`Buffer: ${buffer.length} bytes in memory`)
}

async function main(): Promise<void> {
    await toFile()
    await toHttpResponse()
    await toBuffer()
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
