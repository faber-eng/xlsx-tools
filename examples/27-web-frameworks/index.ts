import * as fs from 'fs'
import * as http from 'http'
import { Writable } from 'stream'
import { createXlsxWriter } from '../../index'
import { outputPath } from '../shared/output-path'

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
const PAGE_SIZE = 10
const ORDER_COUNT = 35

const columns = [
    { key: 'id', header: 'ID', type: 'number' as const },
    { key: 'customer', header: 'Customer' },
    { key: 'amount', header: 'Amount', type: 'number' as const, format: '#,##0.00' }
]

async function* queryOrders(): AsyncGenerator<Record<string, unknown>> {
    for (let id = 1; id <= ORDER_COUNT; id++) {
        yield { id, customer: `Customer ${id % 5}`, amount: ((id * 735) % 100000) / 100 }
    }
}

async function sendOrders(output: Writable): Promise<void> {
    const writer = createXlsxWriter(output, { sheetName: 'Orders', freezeRows: 1 })
    let clientLeft = false
    output.on('close', () => {
        if (!output.writableFinished) {
            clientLeft = true
            writer.abort(new Error('The client closed the connection')).catch(() => {})
        }
    })
    try {
        let page: Record<string, unknown>[] = []
        for await (const row of queryOrders()) {
            if (clientLeft) return
            page.push(row)
            if (page.length === PAGE_SIZE) {
                await writer.writeObjects(page, columns)
                page = []
            }
        }
        if (page.length > 0) await writer.writeObjects(page, columns)
        await writer.end()
    } catch (error) {
        if (clientLeft) return
        await writer.abort(error as Error)
        throw error
    }
}

function download(port: number, url: string, file: string): Promise<{ status: number, type: string | undefined, disposition: string | undefined }> {
    return new Promise((resolve, reject) => {
        http.get({ host: '127.0.0.1', port, path: url, agent: false }, response => {
            const output = fs.createWriteStream(file)
            response.pipe(output)
            output.on('finish', () => resolve({
                status: response.statusCode ?? 0,
                type: response.headers['content-type'],
                disposition: response.headers['content-disposition']
            }))
            output.on('error', reject)
            response.on('error', reject)
        }).on('error', reject)
    })
}

async function main(): Promise<void> {
    const server = http.createServer((request, response) => {
        if (request.url !== '/orders.xlsx') {
            response.statusCode = 404
            response.end('Not found')
            return
        }
        response.setHeader('Content-Type', XLSX_TYPE)
        response.setHeader('Content-Disposition', 'attachment; filename="orders.xlsx"')
        sendOrders(response).catch(error => console.error(error))
    })

    await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
    try {
        const port = (server.address() as { port: number }).port
        const file = outputPath('27-orders.xlsx')
        const answer = await download(port, '/orders.xlsx', file)
        console.log(`GET /orders.xlsx: status ${answer.status}, ${answer.type}`)
        console.log(`Saved ${fs.statSync(file).size} bytes to ${file}`)
    } finally {
        server.close()
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
